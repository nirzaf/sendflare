import { apiError } from '@mailysend/contracts'
import { base64url, hmacHex, timingSafeEqual } from '@mailysend/core'
import { dashboardReturnPath } from '../../lib/auth-navigation.ts'
import { bearerToken, dashboardSession } from '../auth.ts'
import { isClaimed } from '../bootstrap.ts'
import { tenancyFor } from '../context.ts'
import { getEnv } from '../env.ts'
import {
  endDemoCookie,
  issueSession,
  normalizeEmail,
  SESSION_TTL_MS,
  sessionCookie,
} from '../session.ts'
import { consumeChallenge, storeChallenge } from '../webauthn.ts'
import {
  activeLinkSession,
  bindMicrosoftIdentity,
  createMicrosoftOwner,
  linkedMicrosoftMember,
  microsoftLinkStatus,
} from './auth-microsoft.ts'
import { createRouter, enforceRateLimitFor } from './base.ts'

/**
 * OpenID Connect, as one more door rather than as a replacement for the others.
 *
 * The shape follows Cloudflare Access exactly, and for the same reason: the
 * identity is proven somewhere the operator already trusts, and what reaches us
 * is a token we must verify properly rather than a claim we may read. Every
 * check below exists because skipping it is a known way in — an unverified
 * signature lets anyone with a text editor sign in as anyone, a missing `nonce`
 * check lets a token be replayed, a missing `aud` check lets a token minted for
 * a different application at the same issuer be presented here, and a missing
 * `email_verified` check lets somebody register an address they do not own at a
 * provider that permits it.
 *
 * The button on the sign-in page renders only when this is configured, which is
 * the same rule that removed the fake Cloudflare Access button.
 */

const oidc = createRouter()

/** Ten minutes is longer than any human takes and shorter than any useful replay. */
export const FLOW_TTL_MS = 10 * 60_000
const STATE_COOKIE = 'ms_oidc'
const DISCOVERY_TTL_SECONDS = 3600
const MICROSOFT_ORIGIN = 'https://login.microsoftonline.com'
const CONSUMER_TENANT = '9188040d-6c67-4c5b-b112-36a304b66dad'
const UUID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i
const MICROSOFT_AUTHORITIES =
  /(?:^|\.)(?:microsoftonline\.com|microsoftonline\.us|microsoftonline\.de|microsoftonline\.cn|login\.microsoft\.com|(?:login|sts)\.windows\.net|login\.chinacloudapi\.cn|microsoftonline-p\.com|b2clogin\.com|ciamlogin\.com)\.?$/i

function isMicrosoftAuthority(issuer: string) {
  try {
    return MICROSOFT_AUTHORITIES.test(new URL(issuer).hostname)
  } catch {
    return /(?:microsoftonline|login\.microsoft|login\.windows|sts\.windows|chinacloudapi)/i.test(
      issuer,
    )
  }
}

function microsoftEndpoint(endpoint: string) {
  const url = new URL(endpoint)
  if (url.origin !== MICROSOFT_ORIGIN || url.username || url.password || url.hash || url.search) {
    throw apiError('not_signed_in')
  }
  return url.toString()
}

const microsoftFetch = (endpoint: string, init?: RequestInit) =>
  fetch(microsoftEndpoint(endpoint), {
    ...init,
    // Inspect the response without following redirects. Callers reject non-2xx responses.
    redirect: 'manual',
    signal: AbortSignal.timeout(10_000),
  })

export interface OidcConfig {
  issuer: string
  clientId: string
  clientSecret: string | { get(): Promise<string> }
  allowedDomains: string[]
  autoProvision: boolean
  label: string
  tenantId?: string
}

/** Null when the instance has not configured it, which is what hides the button. */
export function oidcConfig(): OidcConfig | null {
  const env = getEnv()
  const clientSecret = env.MS_OIDC_CLIENT_SECRET_STORE ?? env.MS_OIDC_CLIENT_SECRET
  if (!env.MS_OIDC_ISSUER || !env.MS_OIDC_CLIENT_ID || !clientSecret) return null
  const issuer = env.MS_OIDC_ISSUER.trim().replace(/\/$/, '')
  const microsoft = isMicrosoftAuthority(issuer)
  const tenantId = microsoft
    ? /^https:\/\/login\.microsoftonline\.com\/([^/]+)\/v2\.0$/.exec(issuer)?.[1]?.toLowerCase()
    : undefined
  if (
    microsoft &&
    (!tenantId ||
      !UUID.test(tenantId) ||
      tenantId === CONSUMER_TENANT ||
      !UUID.test(env.MS_OIDC_CLIENT_ID.trim()) ||
      (typeof clientSecret === 'string' && !clientSecret.trim()))
  )
    return null
  return {
    issuer: tenantId ? `${MICROSOFT_ORIGIN}/${tenantId}/v2.0` : issuer,
    clientId: tenantId ? env.MS_OIDC_CLIENT_ID.trim().toLowerCase() : env.MS_OIDC_CLIENT_ID,
    clientSecret,
    allowedDomains: (env.MS_OIDC_ALLOWED_DOMAINS ?? '')
      .split(',')
      .map((value) => value.trim().toLowerCase())
      .filter(Boolean),
    autoProvision: !microsoft && env.MS_OIDC_AUTO_PROVISION === 'true',
    label: tenantId ? 'Microsoft' : (env.MS_OIDC_LABEL ?? 'single sign-on'),
    ...(tenantId ? { tenantId } : {}),
  }
}

export async function readClientSecret(config: Pick<OidcConfig, 'clientSecret'>): Promise<string> {
  try {
    const source = config.clientSecret
    const secret = typeof source === 'string' ? source : await source.get()
    if (secret?.trim()) return secret
  } catch {
    // Authentication errors should not expose Secrets Store details.
  }
  throw apiError('not_implemented', { message: 'The single sign-on credential is unavailable.' })
}

interface Discovery {
  authorization_endpoint: string
  token_endpoint: string
  jwks_uri: string
  issuer: string
}

/**
 * Discovery, cached in KV.
 *
 * The document changes about as often as the provider is reconfigured, and
 * fetching it on every sign-in adds a round trip to a hot path plus a hard
 * dependency on the provider being up at exactly the moment somebody clicks.
 */
export async function discover(issuer: string, microsoft = false): Promise<Discovery> {
  const env = getEnv()
  const key = `oidc:${microsoft ? 'microsoft:' : ''}discovery:${issuer}`
  const cached = await env.CACHE.get(key, 'json')
  const validateEndpoints = (document: Discovery) => {
    if (microsoft) {
      if (document.issuer !== issuer) throw apiError('not_signed_in')
      microsoftEndpoint(document.authorization_endpoint)
      microsoftEndpoint(document.token_endpoint)
      microsoftEndpoint(document.jwks_uri)
    }
    return document
  }
  if (cached) return validateEndpoints(cached as unknown as Discovery)

  const response = await (microsoft ? microsoftFetch : fetch)(
    `${issuer}/.well-known/openid-configuration`,
  )
  if (!response.ok) {
    throw apiError('not_implemented', {
      message: `The identity provider at ${issuer} did not return a discovery document (HTTP ${response.status}).`,
    })
  }
  const document = validateEndpoints((await response.json()) as Discovery)
  if (document.issuer.replace(/\/$/, '') !== issuer) {
    // A discovery document that names a different issuer is either a
    // misconfiguration or somebody else's document.
    throw apiError('not_implemented', {
      message: `That discovery document belongs to ${document.issuer}, not ${issuer}.`,
    })
  }
  await env.CACHE.put(key, JSON.stringify(document), { expirationTtl: DISCOVERY_TTL_SECONDS })
  return document
}

// ---------------------------------------------------------------------------
// The signed flow cookie
// ---------------------------------------------------------------------------

export interface FlowState {
  state: string
  nonce: string
  verifier: string
  at: number
}

type MicrosoftFlow = FlowState & {
  tenantId: string
  purpose: 'login' | 'link'
  next?: string
  sessionId?: string
  userId?: string
}

/**
 * `state`, `nonce` and the PKCE verifier travel in a signed cookie rather than
 * in a server-side table.
 *
 * There is nothing here worth a row: the whole value is meaningless ten minutes
 * later, and signing it means a tampered cookie is rejected without a lookup.
 */
export async function sealFlow(flow: FlowState, secret: string): Promise<string> {
  const payload = base64url.encode(JSON.stringify(flow))
  return `${payload}.${await hmacHex(secret, payload)}`
}

export async function openFlow<T extends FlowState = FlowState>(
  value: string | undefined,
  secret: string,
): Promise<T | null> {
  if (!value) return null
  const [payload, signature, trailing] = value.split('.')
  if (!payload || !signature || trailing !== undefined) return null
  if (!timingSafeEqual(signature, await hmacHex(secret, payload))) return null
  try {
    const flow = JSON.parse(base64url.decodeText(payload)) as T
    const age = Date.now() - flow.at
    return age >= 0 && age <= FLOW_TTL_MS ? flow : null
  } catch {
    return null
  }
}

const flowCookie = (value: string, publicUrl: string, maxAge: number): string =>
  [
    `${STATE_COOKIE}=${value}`,
    'Path=/',
    'HttpOnly',
    // `Lax` and not `Strict`: the whole flow ends in a top-level redirect back
    // from the provider, which a Strict cookie would not accompany.
    'SameSite=Lax',
    publicUrl.startsWith('http://') ? '' : 'Secure',
    `Max-Age=${maxAge}`,
  ]
    .filter(Boolean)
    .join('; ')

export const randomToken = (): string =>
  base64url.encode(crypto.getRandomValues(new Uint8Array(32)))

/** PKCE S256, per RFC 7636. Plain is not offered: it protects nothing. */
export async function challengeFor(verifier: string): Promise<string> {
  const digest = await crypto.subtle.digest(
    'SHA-256',
    new TextEncoder().encode(verifier) as unknown as ArrayBuffer,
  )
  return base64url.encode(new Uint8Array(digest))
}

// ---------------------------------------------------------------------------
// Routes
// ---------------------------------------------------------------------------

function microsoftResult(publicUrl: string, location: string, token?: string) {
  const headers = new Headers({
    location,
    'cache-control': 'no-store',
    'referrer-policy': 'no-referrer',
    'set-cookie': flowCookie('', publicUrl, 0),
  })
  if (token) {
    headers.append('set-cookie', sessionCookie(token, publicUrl, SESSION_TTL_MS / 1000))
    headers.append('set-cookie', endDemoCookie)
  }
  return new Response(null, { status: 303, headers })
}

async function authorizationUrl(
  document: Discovery,
  config: OidcConfig,
  flow: FlowState,
  publicUrl: string,
) {
  const url = new URL(document.authorization_endpoint)
  url.searchParams.set('response_type', 'code')
  url.searchParams.set('client_id', config.clientId)
  url.searchParams.set('redirect_uri', `${publicUrl}/v1/auth/oidc/callback`)
  url.searchParams.set('scope', 'openid email profile')
  url.searchParams.set('state', flow.state)
  url.searchParams.set('nonce', flow.nonce)
  url.searchParams.set('code_challenge', await challengeFor(flow.verifier))
  url.searchParams.set('code_challenge_method', 'S256')
  return url
}

function newFlow(): FlowState {
  return { state: randomToken(), nonce: randomToken(), verifier: randomToken(), at: Date.now() }
}

/** `GET /v1/auth/oidc/start` hands the browser to the configured provider. */
oidc.get('/start', async (c) => {
  const env = getEnv()
  const config = oidcConfig()
  if (!config) {
    throw apiError('not_implemented', {
      message:
        'Single sign-on is not configured on this instance. Set MS_OIDC_ISSUER, MS_OIDC_CLIENT_ID and MS_OIDC_CLIENT_SECRET, or sign in with a passkey.',
    })
  }

  let document: Discovery
  let flow: FlowState | MicrosoftFlow = newFlow()
  if (config.tenantId) {
    const sql = tenancyFor(env).db('')
    if (!(await isClaimed(sql)) && !env.MS_MICROSOFT_OWNER_OBJECT_ID)
      return microsoftResult(env.MS_PUBLIC_URL, '/setup')
    let step = 'rate limiting'
    try {
      const ip = c.req.header('cf-connecting-ip') ?? 'local'
      await enforceRateLimitFor(env.CACHE, `oidc:${ip}`, 'microsoft:login')
      step = 'provider discovery'
      document = await discover(config.issuer, true)
      flow = {
        ...flow,
        tenantId: config.tenantId,
        purpose: 'login',
        next: dashboardReturnPath(c.req.query('next')),
      } satisfies MicrosoftFlow
      step = 'challenge storage'
      await storeChallenge(
        sql,
        flow.state,
        'microsoft_oidc',
        config.tenantId,
        undefined,
        FLOW_TTL_MS,
      )
    } catch (error) {
      console.error(`Microsoft sign-in could not start during ${step}.`, error)
      return microsoftResult(env.MS_PUBLIC_URL, '/sign-in?microsoft=unavailable')
    }
  } else {
    document = await discover(config.issuer)
  }
  const url = await authorizationUrl(document, config, flow, env.MS_PUBLIC_URL)

  return new Response(null, {
    status: 302,
    headers: {
      location: url.toString(),
      'cache-control': 'no-store',
      'referrer-policy': 'no-referrer',
      'set-cookie': flowCookie(
        await sealFlow(flow, env.MS_SECRET),
        env.MS_PUBLIC_URL,
        FLOW_TTL_MS / 1000,
      ),
    },
  })
})

oidc.get('/link', async (c) => {
  const env = getEnv()
  const sql = tenancyFor(env).db('')
  if (bearerToken(c.req.raw)) throw apiError('not_signed_in')
  const session = await dashboardSession(c.req.raw, sql)
  if (!session || !(await isClaimed(sql))) throw apiError('not_signed_in')
  return c.json(
    {
      configured: Boolean(oidcConfig()?.tenantId),
      ...(await microsoftLinkStatus(sql, session.user_id)),
    },
    200,
    {
      'cache-control': 'no-store',
    },
  )
})

oidc.post('/link', async (c) => {
  const env = getEnv()
  const sql = tenancyFor(env).db('')
  if (bearerToken(c.req.raw)) throw apiError('not_signed_in')
  if (c.req.header('origin') !== new URL(env.MS_PUBLIC_URL).origin) throw apiError('invalid_origin')
  const session = await activeLinkSession(c.req.raw, sql)
  if (!(await isClaimed(sql))) throw apiError('not_signed_in')
  const config = oidcConfig()
  if (!config?.tenantId)
    throw apiError('not_implemented', { message: 'Microsoft sign-in is not configured.' })
  await enforceRateLimitFor(env.CACHE, session.user_id, 'microsoft:link')
  const document = await discover(config.issuer, true)
  const flow: MicrosoftFlow = {
    ...newFlow(),
    purpose: 'link',
    tenantId: config.tenantId,
    sessionId: session.id,
    userId: session.user_id,
  }
  const url = await authorizationUrl(document, config, flow, env.MS_PUBLIC_URL)
  url.searchParams.set('prompt', 'select_account')
  await storeChallenge(
    sql,
    flow.state,
    'microsoft_oidc',
    flow.tenantId,
    session.user_id,
    FLOW_TTL_MS,
  )
  return c.json({ authorization_url: url.toString() }, 200, {
    'cache-control': 'no-store',
    'referrer-policy': 'no-referrer',
    'set-cookie': flowCookie(
      await sealFlow(flow, env.MS_SECRET),
      env.MS_PUBLIC_URL,
      FLOW_TTL_MS / 1000,
    ),
  })
})

async function finishMicrosoft(request: Request, config: OidcConfig & { tenantId: string }) {
  const env = getEnv()
  const publicUrl = env.MS_PUBLIC_URL
  const settings = '/app/settings?section=security'
  const sql = tenancyFor(env).db('')
  const url = new URL(request.url)
  let linking = false
  const failure = (notice: 'denied' | 'expired' | 'unavailable' | 'unlinked' | 'conflict') =>
    microsoftResult(
      publicUrl,
      linking ? `${settings}&microsoft=${notice}` : `/sign-in?microsoft=${notice}`,
    )
  try {
    const claimed = await isClaimed(sql)
    if (!claimed && !env.MS_MICROSOFT_OWNER_OBJECT_ID) return microsoftResult(publicUrl, '/setup')
    const cookie = /(?:^|;\s*)ms_oidc=([^;]+)/.exec(request.headers.get('cookie') ?? '')?.[1]
    const flow = await openFlow<MicrosoftFlow>(cookie, env.MS_SECRET)
    if (
      !flow ||
      flow.tenantId !== config.tenantId ||
      !['login', 'link'].includes(flow.purpose) ||
      !timingSafeEqual(url.searchParams.get('state') ?? '', flow.state)
    )
      return failure('expired')
    linking = flow.purpose === 'link'
    const session = linking ? await activeLinkSession(request, sql) : null
    if (linking && (!session || session.id !== flow.sessionId || session.user_id !== flow.userId)) {
      return failure('expired')
    }
    const spent = await consumeChallenge(sql, flow.state, 'microsoft_oidc')
    if (!spent || spent.rpId !== flow.tenantId || spent.userId !== (session?.user_id ?? null)) {
      return failure('expired')
    }
    if (url.searchParams.has('error')) return failure('denied')
    const code = url.searchParams.get('code')
    if (!code) return failure('expired')

    const document = await discover(config.issuer, true)
    const response = await microsoftFetch(document.token_endpoint, {
      method: 'POST',
      headers: { 'content-type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        grant_type: 'authorization_code',
        code,
        code_verifier: flow.verifier,
        redirect_uri: `${publicUrl}/v1/auth/oidc/callback`,
        client_id: config.clientId,
        client_secret: await readClientSecret(config),
      }),
    })
    if (!response.ok) return failure('unavailable')
    const { id_token: idToken } = (await response.json()) as { id_token?: unknown }
    if (typeof idToken !== 'string') return failure('unavailable')
    const claims = await verifyIdToken(
      idToken,
      config,
      document.jwks_uri,
      (issuer) =>
        issuer === undefined || issuer.replace('{tenantid}', config.tenantId) === config.issuer,
      true,
    )
    const objectId = typeof claims.oid === 'string' ? claims.oid.toLowerCase() : ''
    const ownIssuer = `https://sts.windows.net/${config.tenantId}/`
    if (
      typeof claims.tid !== 'string' ||
      claims.tid.toLowerCase() !== config.tenantId ||
      !UUID.test(objectId) ||
      typeof claims.nonce !== 'string' ||
      !timingSafeEqual(claims.nonce, flow.nonce) ||
      (claims.idp !== undefined && claims.idp !== config.issuer && claims.idp !== ownIssuer) ||
      (claims.acct !== undefined && claims.acct !== 0 && claims.acct !== '0')
    )
      return failure('unavailable')

    if (session) {
      return (await bindMicrosoftIdentity(sql, session, config.tenantId, objectId))
        ? microsoftResult(publicUrl, `${settings}&microsoft=linked`)
        : failure('conflict')
    }
    if (!claimed) {
      const roles = (claims as IdTokenClaims & { wids?: unknown }).wids
      if (
        objectId !== env.MS_MICROSOFT_OWNER_OBJECT_ID?.toLowerCase() ||
        !env.MS_OWNER_EMAIL ||
        !Array.isArray(roles) ||
        !roles.includes('62e90394-69f5-4237-9190-012177145e10')
      )
        return failure('unlinked')
      await createMicrosoftOwner(sql, config.tenantId, objectId, normalizeEmail(env.MS_OWNER_EMAIL))
    }
    const user = await linkedMicrosoftMember(sql, config.tenantId, objectId)
    if (!user) return failure('unlinked')
    const token = await issueSession(sql, user.id, user.workspace_id, request)
    return microsoftResult(publicUrl, dashboardReturnPath(flow.next) ?? '/app', token)
  } catch {
    return failure('unavailable')
  }
}

/** `GET /v1/auth/oidc/callback` — verify everything, then mint a session. */
oidc.get('/callback', async (c) => {
  const env = getEnv()
  const config = oidcConfig()
  if (config?.tenantId) return finishMicrosoft(c.req.raw, { ...config, tenantId: config.tenantId })
  if (isMicrosoftAuthority(env.MS_OIDC_ISSUER ?? '')) {
    return microsoftResult(env.MS_PUBLIC_URL, '/sign-in?microsoft=unavailable')
  }
  if (!config) throw apiError('not_implemented', { message: 'Single sign-on is not configured.' })

  const url = new URL(c.req.url)
  const error = url.searchParams.get('error')
  if (error) {
    throw apiError('not_signed_in', {
      message: `The identity provider refused: ${url.searchParams.get('error_description') ?? error}.`,
    })
  }

  const code = url.searchParams.get('code')
  const state = url.searchParams.get('state')
  if (!code || !state) throw apiError('not_signed_in', { message: 'Incomplete callback.' })

  const cookie = /(?:^|;\s*)ms_oidc=([^;]+)/.exec(c.req.raw.headers.get('cookie') ?? '')?.[1]
  const flow = await openFlow(cookie ? decodeURIComponent(cookie) : undefined, env.MS_SECRET)
  if (!flow) {
    throw apiError('not_signed_in', {
      message: 'That sign-in attempt has expired or did not start here. Try again.',
    })
  }
  if ('purpose' in flow) return microsoftResult(env.MS_PUBLIC_URL, '/sign-in?microsoft=expired')
  // The state check is what stops a third party from feeding us a code they
  // obtained; without it, a link is enough to sign somebody into an account
  // that is not theirs.
  if (!timingSafeEqual(state, flow.state)) {
    throw apiError('not_signed_in', { message: 'The sign-in state did not match. Try again.' })
  }

  const document = await discover(config.issuer)
  const body = new URLSearchParams({
    grant_type: 'authorization_code',
    code,
    redirect_uri: `${env.MS_PUBLIC_URL}/v1/auth/oidc/callback`,
    client_id: config.clientId,
    client_secret: await readClientSecret(config),
    code_verifier: flow.verifier,
  })
  const tokenResponse = await fetch(document.token_endpoint, {
    method: 'POST',
    headers: { 'content-type': 'application/x-www-form-urlencoded' },
    body: body.toString(),
  })
  if (!tokenResponse.ok) {
    throw apiError('not_signed_in', {
      message: `The identity provider would not exchange the code (HTTP ${tokenResponse.status}).`,
    })
  }
  const tokens = (await tokenResponse.json()) as { id_token?: string }
  if (!tokens.id_token) {
    throw apiError('not_signed_in', { message: 'No ID token came back from the provider.' })
  }

  const claims = await verifyIdToken(tokens.id_token, config, document.jwks_uri)
  if (!timingSafeEqual(String(claims.nonce ?? ''), flow.nonce)) {
    throw apiError('not_signed_in', { message: 'The ID token was minted for a different attempt.' })
  }
  if (!claims.email) {
    throw apiError('not_signed_in', {
      message: 'The ID token carries no email address, so there is nobody to sign in.',
    })
  }
  // A provider that says an address is unverified is telling us the holder may
  // not own it. Treat the absence of the claim as unverified too.
  if (claims.email_verified !== true) {
    throw apiError('not_signed_in', {
      message: 'The identity provider has not verified that address.',
    })
  }

  const email = normalizeEmail(claims.email)
  const domain = email.split('@')[1] ?? ''
  if (config.allowedDomains.length > 0 && !config.allowedDomains.includes(domain)) {
    throw apiError('not_signed_in', {
      message: 'That address is not in a domain this instance admits.',
    })
  }

  const sql = tenancyFor(env).db('')
  const claimed = await isClaimed(sql)

  // On an unclaimed instance the first person through any door is the owner —
  // the same rule the passkey and Access paths follow — but `MS_OWNER_EMAIL`
  // still restricts *who*, because that is the whole point of setting it.
  if (!claimed && env.MS_OWNER_EMAIL && normalizeEmail(env.MS_OWNER_EMAIL) !== email) {
    throw apiError('not_signed_in', {
      message: 'This instance is reserved for a different address (MS_OWNER_EMAIL).',
    })
  }

  // Imported here rather than at the top because `auth.ts` mounts this router:
  // a static import would close the cycle and leave one of the two modules
  // half-initialised at the moment the other reads it.
  const { resolveUser } = await import('./auth.ts')
  const user = await resolveUser(sql, email, env.MS_MODE, {
    // Auto-provision is off by default: a claimed instance invites people, it
    // does not enrol whoever can authenticate at the identity provider. With a
    // domain allowlist, enrolling them is the operator's stated intention.
    create: !claimed || (config.autoProvision && config.allowedDomains.length > 0),
  })
  if (!user) {
    throw apiError('not_signed_in', {
      message:
        'That address is not a member of this instance. Ask an owner for an invite, or turn on MS_OIDC_AUTO_PROVISION with a domain allowlist.',
    })
  }

  const token = await issueSession(sql, user.id, user.workspaceId, c.req.raw)
  return new Response(null, {
    status: 302,
    headers: [
      ['location', '/app'],
      ['set-cookie', sessionCookie(token, env.MS_PUBLIC_URL, SESSION_TTL_MS / 1000)],
      // The flow cookie has done its job; leaving it set is a replayable
      // verifier sitting in the browser.
      ['set-cookie', flowCookie('', env.MS_PUBLIC_URL, 0)],
      // And a session ends the demo tour — see `endDemoCookie`.
      ['set-cookie', endDemoCookie],
    ],
  })
})

export { oidc }

// ---------------------------------------------------------------------------
// ID token verification
// ---------------------------------------------------------------------------

export interface IdTokenClaims {
  iss?: string
  aud?: string | string[]
  exp?: number
  iat?: number
  nbf?: number
  nonce?: string
  email?: string
  email_verified?: boolean
  name?: string
  tid?: string
  oid?: string
  idp?: string
  acct?: number | string
  wids?: string[]
  roles?: string[]
}

interface Jwk extends JsonWebKey {
  kid?: string
  alg?: string
  issuer?: string
}

/** JWKS changes when the provider rotates; an hour is the usual advice. */
async function jwks(uri: string, microsoft = false, refresh = false): Promise<Jwk[]> {
  const env = getEnv()
  const key = `oidc:${microsoft ? 'microsoft:' : ''}jwks:${uri}`
  const cached = refresh ? null : await env.CACHE.get(key, 'json')
  if (cached) return (cached as unknown as { keys: Jwk[] }).keys

  const response = await (microsoft ? microsoftFetch : fetch)(uri)
  if (!response.ok) {
    throw apiError('not_signed_in', { message: 'The provider’s signing keys are unreachable.' })
  }
  const document = (await response.json()) as { keys: Jwk[] }
  await env.CACHE.put(key, JSON.stringify(document), { expirationTtl: DISCOVERY_TTL_SECONDS })
  return document.keys
}

const ALGORITHMS: Record<
  string,
  { import: EcKeyImportParams | RsaHashedImportParams; verify: AlgorithmIdentifier | EcdsaParams }
> = {
  RS256: {
    import: { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' },
    verify: { name: 'RSASSA-PKCS1-v1_5' },
  },
  ES256: {
    import: { name: 'ECDSA', namedCurve: 'P-256' },
    verify: { name: 'ECDSA', hash: 'SHA-256' },
  },
}

/**
 * Verifies the ID token: signature first, then every claim that governs whether
 * this token was meant for us.
 *
 * The order matters. Reading claims out of an unverified token and checking
 * them afterwards is the same bug as not checking them at all, because by then
 * the decision has been made on attacker-controlled input.
 */
export async function verifyIdToken(
  token: string,
  config: Pick<OidcConfig, 'issuer' | 'clientId'>,
  jwksUri: string,
  keyIssuer?: (issuer: string | undefined) => boolean,
  microsoft = false,
): Promise<IdTokenClaims> {
  const [headerPart, payloadPart, signaturePart, trailing] = token.split('.')
  if (!headerPart || !payloadPart || !signaturePart || trailing !== undefined) {
    throw apiError('not_signed_in', { message: 'That is not a well-formed ID token.' })
  }

  let header: { alg?: string; kid?: string }
  let claims: IdTokenClaims
  try {
    header = JSON.parse(base64url.decodeText(headerPart))
    claims = JSON.parse(base64url.decodeText(payloadPart))
  } catch {
    throw apiError('not_signed_in', { message: 'That ID token could not be read.' })
  }

  const algorithm =
    header && typeof header.alg === 'string' && Object.hasOwn(ALGORITHMS, header.alg)
      ? ALGORITHMS[header.alg]
      : undefined
  if (!algorithm || (microsoft && (header.alg !== 'RS256' || !header.kid))) {
    // `none` lives here too: an unsigned token is the oldest JWT attack there is.
    throw apiError('not_signed_in', {
      message: 'Unsupported ID token signing algorithm or key identifier.',
    })
  }

  let keyset = await jwks(jwksUri, microsoft)
  if (microsoft && !keyset.some((key) => key.kid === header.kid)) {
    keyset = await jwks(jwksUri, true, true)
  }
  const keys = keyset.filter(
    (key) =>
      (!keyIssuer || keyIssuer(key.issuer)) && (!microsoft || !key.alg || key.alg === header.alg),
  )
  const candidates = header.kid ? keys.filter((key) => key.kid === header.kid) : keys
  const signature = base64url.decode(signaturePart)
  const signed = new TextEncoder().encode(`${headerPart}.${payloadPart}`)

  let valid = false
  for (const jwk of candidates.length > 0 || keyIssuer ? candidates : keys) {
    try {
      const key = await crypto.subtle.importKey('jwk', jwk, algorithm.import, false, ['verify'])
      if (
        await crypto.subtle.verify(
          algorithm.verify,
          key,
          signature as unknown as ArrayBuffer,
          signed as unknown as ArrayBuffer,
        )
      ) {
        valid = true
        break
      }
    } catch {
      // A key of the wrong type for this algorithm is not an error; it is one
      // of several keys in the set and the next one may be the right one.
    }
  }
  if (!valid)
    throw apiError('not_signed_in', { message: 'The ID token signature does not verify.' })

  if (
    !claims ||
    typeof claims.iss !== 'string' ||
    (microsoft ? claims.iss : claims.iss.replace(/\/$/, '')) !== config.issuer
  ) {
    throw apiError('not_signed_in', { message: 'The ID token was issued by somebody else.' })
  }
  const audiences = Array.isArray(claims.aud) ? claims.aud : [claims.aud ?? '']
  if (!(microsoft ? claims.aud === config.clientId : audiences.includes(config.clientId))) {
    throw apiError('not_signed_in', { message: 'The ID token was minted for a different client.' })
  }
  // 60 seconds of leeway for clock skew, and no more: an expired token is
  // expired.
  const now = Date.now() / 1000
  if (
    typeof claims.exp !== 'number' ||
    !Number.isFinite(claims.exp) ||
    claims.exp <= now - (microsoft ? 0 : 60)
  ) {
    throw apiError('not_signed_in', { message: 'The ID token has expired.' })
  }

  if (
    microsoft &&
    (typeof claims.iat !== 'number' ||
      !Number.isFinite(claims.iat) ||
      claims.iat > now + 60 ||
      claims.iat >= claims.exp ||
      (claims.nbf !== undefined &&
        (typeof claims.nbf !== 'number' || !Number.isFinite(claims.nbf) || claims.nbf > now)))
  )
    throw apiError('not_signed_in', { message: 'The ID token is not valid at this time.' })

  return claims
}
