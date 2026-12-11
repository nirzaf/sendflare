import { base64url } from '@mailysend/core'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { verifyIdToken } from '../src/server/api/auth-oidc.ts'
import { runWithEnv } from '../src/server/env.ts'
import { claimFor, type Harness, harness, sessionFor } from './harness.ts'

/**
 * OpenID Connect.
 *
 * Every case here is a way in that a plausible implementation leaves open: an
 * unverified signature, a token minted for a different application at the same
 * issuer, a replayed `nonce`, a `state` that did not come from this browser, an
 * address the provider will not vouch for. They are written as attacks rather
 * than as features because a sign-in door that fails open is not a smaller bug
 * than one that fails closed.
 */

const ISSUER = 'https://issuer.example'
const CLIENT_ID = 'ms-test-client'

let h: Harness
let keys: CryptoKeyPair
let jwk: JsonWebKey

const OIDC_ENV = {
  MS_OIDC_ISSUER: ISSUER,
  MS_OIDC_CLIENT_ID: CLIENT_ID,
  MS_OIDC_CLIENT_SECRET: 'secret',
  MS_OIDC_LABEL: 'Example SSO',
}

beforeEach(async () => {
  keys = (await crypto.subtle.generateKey(
    {
      name: 'RSASSA-PKCS1-v1_5',
      modulusLength: 2048,
      publicExponent: new Uint8Array([1, 0, 1]),
      hash: 'SHA-256',
    },
    true,
    ['sign', 'verify'],
  )) as CryptoKeyPair
  jwk = await crypto.subtle.exportKey('jwk', keys.publicKey)
  jwk.kid = 'test-key'
  h = await harness(OIDC_ENV as never)
})

afterEach(() => {
  vi.unstubAllGlobals()
})

/** Mints an ID token the way a real provider would, so a test can then break it. */
async function idToken(
  claims: Record<string, unknown> = {},
  opts: { key?: CryptoKey; alg?: string } = {},
): Promise<string> {
  const header = base64url.encode(JSON.stringify({ alg: opts.alg ?? 'RS256', kid: 'test-key' }))
  const payload = base64url.encode(
    JSON.stringify({
      iss: ISSUER,
      aud: CLIENT_ID,
      exp: Math.floor(Date.now() / 1000) + 300,
      iat: Math.floor(Date.now() / 1000),
      email: 'owner@acme.dev',
      email_verified: true,
      nonce: 'n1',
      ...claims,
    }),
  )
  const signature = await crypto.subtle.sign(
    'RSASSA-PKCS1-v1_5',
    opts.key ?? keys.privateKey,
    new TextEncoder().encode(`${header}.${payload}`) as unknown as ArrayBuffer,
  )
  return `${header}.${payload}.${base64url.encode(new Uint8Array(signature))}`
}

/** Stands in for the provider: discovery, JWKS and the token endpoint. */
function stubProvider(overrides: { token?: () => Promise<Response> } = {}) {
  vi.stubGlobal('fetch', async (input: RequestInfo | URL) => {
    const url = String(input instanceof Request ? input.url : input)
    if (url.endsWith('/.well-known/openid-configuration')) {
      return Response.json({
        issuer: ISSUER,
        authorization_endpoint: `${ISSUER}/authorize`,
        token_endpoint: `${ISSUER}/token`,
        jwks_uri: `${ISSUER}/jwks`,
      })
    }
    if (url === `${ISSUER}/jwks`) return Response.json({ keys: [jwk] })
    if (url === `${ISSUER}/token` && overrides.token) return overrides.token()
    return new Response('unexpected', { status: 500 })
  })
}

const verify = (token: string, jwksUri = `${ISSUER}/jwks`) =>
  runWithEnv(h.env, { waitUntil: () => {} }, () =>
    verifyIdToken(token, { issuer: ISSUER, clientId: CLIENT_ID }, jwksUri),
  )

describe('the ID token', () => {
  beforeEach(() => stubProvider())

  it('accepts a token this provider actually signed', async () => {
    await expect(verify(await idToken())).resolves.toMatchObject({ email: 'owner@acme.dev' })
  })

  it('rejects a token whose payload was edited after signing', async () => {
    const token = await idToken()
    const [header, , signature] = token.split('.')
    const tampered = base64url.encode(
      JSON.stringify({
        iss: ISSUER,
        aud: CLIENT_ID,
        exp: Math.floor(Date.now() / 1000) + 300,
        email: 'attacker@acme.dev',
        email_verified: true,
      }),
    )
    await expect(verify(`${header}.${tampered}.${signature}`)).rejects.toThrow(/signature/i)
  })

  it('rejects a token signed by somebody else’s key', async () => {
    const other = (await crypto.subtle.generateKey(
      {
        name: 'RSASSA-PKCS1-v1_5',
        modulusLength: 2048,
        publicExponent: new Uint8Array([1, 0, 1]),
        hash: 'SHA-256',
      },
      true,
      ['sign', 'verify'],
    )) as CryptoKeyPair
    await expect(verify(await idToken({}, { key: other.privateKey }))).rejects.toThrow(/signature/i)
  })

  it('refuses alg: none rather than treating it as unsigned-but-fine', async () => {
    const header = base64url.encode(JSON.stringify({ alg: 'none' }))
    const payload = base64url.encode(
      JSON.stringify({ iss: ISSUER, aud: CLIENT_ID, email: 'x@y.z' }),
    )
    await expect(verify(`${header}.${payload}.`)).rejects.toThrow(/well-formed|Unsupported/i)
  })

  it('rejects a token minted for a different client at the same issuer', async () => {
    await expect(verify(await idToken({ aud: 'someone-elses-app' }))).rejects.toThrow(
      /different client/i,
    )
  })

  it('rejects a token from a different issuer', async () => {
    await expect(verify(await idToken({ iss: 'https://evil.example' }))).rejects.toThrow(
      /issued by somebody else/i,
    )
  })

  it('rejects an expired token', async () => {
    await expect(
      verify(await idToken({ exp: Math.floor(Date.now() / 1000) - 3600 })),
    ).rejects.toThrow(/expired/i)
  })
})

describe('the flow', () => {
  const start = () => h.fetch('/v1/auth/oidc/start')

  it('redirects to the provider with PKCE S256 and a state', async () => {
    stubProvider()
    const res = await start()
    expect(res.status).toBe(302)
    const location = new URL(res.headers.get('location') ?? '')
    expect(location.origin + location.pathname).toBe(`${ISSUER}/authorize`)
    expect(location.searchParams.get('code_challenge_method')).toBe('S256')
    expect(location.searchParams.get('code_challenge')).toBeTruthy()
    // The verifier itself must never travel to the provider at this step.
    expect(location.searchParams.get('code_verifier')).toBeNull()
    expect(location.searchParams.get('state')).toBeTruthy()
    expect(location.searchParams.get('nonce')).toBeTruthy()
    expect(res.headers.get('set-cookie')).toContain('ms_oidc=')
  })

  const beginFlow = async () => {
    stubProvider()
    const started = await start()
    const location = new URL(started.headers.get('location') ?? '')
    const cookie = started.headers.get('set-cookie')?.split(';')[0] ?? ''
    return {
      cookie,
      state: location.searchParams.get('state') ?? '',
      nonce: location.searchParams.get('nonce') ?? '',
    }
  }

  it('signs in and claims an unclaimed instance', async () => {
    const flow = await beginFlow()
    stubProvider({
      token: async () => Response.json({ id_token: await idToken({ nonce: flow.nonce }) }),
    })
    const res = await h.fetch(`/v1/auth/oidc/callback?code=abc&state=${flow.state}`, {
      cookie: flow.cookie,
    })
    expect(res.status).toBe(302)
    expect(res.headers.get('location')).toBe('/app')
    expect(res.headers.get('set-cookie')).toContain('ms_session=')

    const user = await h.sql
      .prepare('SELECT id FROM users WHERE email = ?')
      .bind('owner@acme.dev')
      .first<{ id: string }>()
    expect(user).toBeTruthy()
  })

  it('rejects a state that did not come from this browser', async () => {
    const flow = await beginFlow()
    stubProvider({
      token: async () => Response.json({ id_token: await idToken({ nonce: flow.nonce }) }),
    })
    const res = await h.fetch('/v1/auth/oidc/callback?code=abc&state=not-the-one', {
      cookie: flow.cookie,
    })
    expect(res.status).toBeGreaterThanOrEqual(400)
    expect(await res.text()).toMatch(/state did not match/i)
  })

  it('rejects a callback with no flow cookie at all', async () => {
    stubProvider()
    const res = await h.fetch('/v1/auth/oidc/callback?code=abc&state=whatever')
    expect(await res.text()).toMatch(/expired or did not start here/i)
  })

  it('rejects a token minted for a different attempt (nonce replay)', async () => {
    const flow = await beginFlow()
    // A token from an earlier, legitimate flow: correct signature, correct
    // audience, wrong nonce. Without the nonce check it would be accepted.
    stubProvider({
      token: async () => Response.json({ id_token: await idToken({ nonce: 'an-older-flow' }) }),
    })
    const res = await h.fetch(`/v1/auth/oidc/callback?code=abc&state=${flow.state}`, {
      cookie: flow.cookie,
    })
    expect(await res.text()).toMatch(/different attempt/i)
  })

  it('refuses an address the provider has not verified', async () => {
    const flow = await beginFlow()
    stubProvider({
      token: async () =>
        Response.json({ id_token: await idToken({ nonce: flow.nonce, email_verified: false }) }),
    })
    const res = await h.fetch(`/v1/auth/oidc/callback?code=abc&state=${flow.state}`, {
      cookie: flow.cookie,
    })
    expect(await res.text()).toMatch(/has not verified/i)
  })
})

describe('who is admitted', () => {
  it('admits an allowlisted domain and refuses one outside it', async () => {
    h = await harness({ ...OIDC_ENV, MS_OIDC_ALLOWED_DOMAINS: 'acme.dev' } as never)
    stubProvider()
    const started = await h.fetch('/v1/auth/oidc/start')
    const location = new URL(started.headers.get('location') ?? '')
    const cookie = started.headers.get('set-cookie')?.split(';')[0] ?? ''
    const state = location.searchParams.get('state') ?? ''
    const nonce = location.searchParams.get('nonce') ?? ''

    stubProvider({
      token: async () =>
        Response.json({ id_token: await idToken({ nonce, email: 'someone@evil.example' }) }),
    })
    const refused = await h.fetch(`/v1/auth/oidc/callback?code=abc&state=${state}`, { cookie })
    expect(await refused.text()).toMatch(/not in a domain this instance admits/i)

    // The same flow, with an address inside the allowlist, goes through.
    stubProvider({
      token: async () =>
        Response.json({ id_token: await idToken({ nonce, email: 'someone@acme.dev' }) }),
    })
    const admitted = await h.fetch(`/v1/auth/oidc/callback?code=abc&state=${state}`, { cookie })
    expect(admitted.status).toBe(302)
    expect(admitted.headers.get('set-cookie')).toContain('ms_session=')
  })

  it('refuses a non-member once the instance is claimed and auto-provision is off', async () => {
    await claimFor(h)
    stubProvider()
    const started = await h.fetch('/v1/auth/oidc/start')
    const location = new URL(started.headers.get('location') ?? '')
    const cookie = started.headers.get('set-cookie')?.split(';')[0] ?? ''
    const state = location.searchParams.get('state') ?? ''
    const nonce = location.searchParams.get('nonce') ?? ''

    stubProvider({
      token: async () =>
        Response.json({ id_token: await idToken({ nonce, email: 'stranger@acme.dev' }) }),
    })
    const res = await h.fetch(`/v1/auth/oidc/callback?code=abc&state=${state}`, { cookie })
    expect(await res.text()).toMatch(/not a member of this instance/i)
  })

  it('respects MS_OWNER_EMAIL while the instance is unclaimed', async () => {
    h = await harness({ ...OIDC_ENV, MS_OWNER_EMAIL: 'boss@acme.dev' } as never)
    stubProvider()
    const started = await h.fetch('/v1/auth/oidc/start')
    const location = new URL(started.headers.get('location') ?? '')
    const cookie = started.headers.get('set-cookie')?.split(';')[0] ?? ''
    const state = location.searchParams.get('state') ?? ''
    const nonce = location.searchParams.get('nonce') ?? ''

    stubProvider({
      token: async () => Response.json({ id_token: await idToken({ nonce }) }),
    })
    const res = await h.fetch(`/v1/auth/oidc/callback?code=abc&state=${state}`, { cookie })
    expect(await res.text()).toMatch(/reserved for a different address/i)
  })
})

describe('/v1/instance', () => {
  it('advertises the button only when the configuration is complete', async () => {
    const on = (await (await h.fetch('/v1/instance')).json()) as {
      auth: { oidc: boolean; oidc_label: string | null }
    }
    expect(on.auth.oidc).toBe(true)
    expect(on.auth.oidc_label).toBe('Example SSO')

    // A half-configured instance is not a configured one: an issuer with no
    // client secret would render a button that cannot complete.
    const partial = await harness({ MS_OIDC_ISSUER: ISSUER } as never)
    const off = (await (await partial.fetch('/v1/instance')).json()) as {
      auth: { oidc: boolean }
    }
    expect(off.auth.oidc).toBe(false)
  })
})

describe('Microsoft dashboard identity', () => {
  const tenant = 'e24e2faa-6de9-4fc9-91bc-2ddd8d89c719'
  const client = '55ccebf1-ef8e-42d7-8d88-fdf933b2fe05'
  const objectId = '3cc6ada0-07d2-4def-a00e-85fa16926f51'
  const microsoft = 'https://login.microsoftonline.com'
  const issuer = `${microsoft}/${tenant}/v2.0`
  const origin = 'https://mail.acme.dev'
  let userId: string
  let sessionCookie: string
  let token: string
  let keyReads: number
  let rotate: boolean

  beforeEach(async () => {
    h.env.MS_OIDC_ISSUER = issuer
    h.env.MS_OIDC_CLIENT_ID = client
    h.env.MS_OIDC_AUTO_PROVISION = 'true'
    userId = await claimFor(h)
    sessionCookie = await sessionFor(h, userId)
    keyReads = 0
    rotate = false
    vi.stubGlobal(
      'fetch',
      vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
        const url = String(input)
        if (url.endsWith('/.well-known/openid-configuration')) {
          expect(init?.redirect).toBe('manual')
          return Response.json({
            issuer,
            authorization_endpoint: `${microsoft}/${tenant}/oauth2/v2.0/authorize`,
            token_endpoint: `${microsoft}/${tenant}/oauth2/v2.0/token`,
            jwks_uri: `${microsoft}/common/discovery/v2.0/keys`,
          })
        }
        if (url.endsWith('/keys')) {
          keyReads++
          return Response.json({
            keys: [
              {
                ...jwk,
                kid: rotate && keyReads === 1 ? 'retired-key' : 'test-key',
                issuer: `${microsoft}/{tenantid}/v2.0`,
              },
            ],
          })
        }
        if (url.endsWith('/token')) {
          expect(init?.redirect).toBe('manual')
          return Response.json({ id_token: token, access_token: 'discard-this' })
        }
        throw new Error('Unexpected provider request: ' + url)
      }),
    )
  })

  const start = (next = '/app/emails/em_1?source=logs') =>
    h.fetch('/v1/auth/oidc/start?' + new URLSearchParams({ next }))

  const startLink = (cookie = sessionCookie) =>
    h.fetch('/v1/auth/oidc/link', { method: 'POST', cookie, headers: { origin } })

  async function callback(started: Response, local?: string, claims: Record<string, unknown> = {}) {
    const location =
      started.status === 200
        ? ((await started.json()) as { authorization_url: string }).authorization_url
        : started.headers.get('location')
    const url = new URL(location ?? '')
    token = await idToken({
      iss: issuer,
      aud: client,
      tid: tenant,
      oid: objectId,
      nonce: url.searchParams.get('nonce'),
      email: 'different@example.com',
      email_verified: undefined,
      ...claims,
    })
    const flow = h.cookieFrom(started)
    const path =
      '/v1/auth/oidc/callback?' +
      new URLSearchParams({ code: 'mock-code', state: url.searchParams.get('state') ?? '' })
    const cookie = [flow, local].filter(Boolean).join('; ')
    return { url, response: await h.fetch(path, { cookie }), path, cookie }
  }

  it('links explicitly and signs the existing user in even when email changes', async () => {
    const linked = await callback(await startLink(), sessionCookie)
    expect(linked.url.searchParams.get('prompt')).toBe('select_account')
    expect(linked.response.headers.get('location')).toBe(
      '/app/settings?section=security&microsoft=linked',
    )
    expect(
      (await (await h.fetch('/v1/auth/oidc/link', { cookie: sessionCookie })).json()).linked,
    ).toBe(true)
    const login = await callback(await start())
    expect(login.url.searchParams.get('scope')?.split(' ').sort()).toEqual([
      'email',
      'openid',
      'profile',
    ])
    expect(login.response.headers.get('location')).toBe('/app/emails/em_1?source=logs')
    const session =
      login.response.headers.getSetCookie().find((cookie) => cookie.startsWith('ms_session=')) ?? ''
    expect(session).toContain('HttpOnly')
    expect(session).toContain('Secure')
    const me = await h.fetch('/v1/me', { cookie: session.split(';')[0] })
    expect(await me.json()).toMatchObject({
      id: userId,
      email: 'owner@acme.dev',
      workspaces: [{ role: 'owner' }],
    })

    const repeated = await h.fetch(login.path, { cookie: login.cookie })
    expect(repeated.headers.get('location')).toBe('/sign-in?microsoft=expired')
    expect(repeated.headers.get('set-cookie')).not.toContain('ms_session=')
    expect(repeated.headers.get('set-cookie')).toContain('Max-Age=0')
  })

  it('does not enroll an unlinked identity even when its email matches', async () => {
    const before = await h.sql.prepare('SELECT COUNT(*) AS n FROM users').first<{ n: number }>()
    const { response } = await callback(await start('https://example.net/'), undefined, {
      email: 'owner@acme.dev',
      email_verified: true,
    })
    expect(response.headers.get('location')).toBe('/sign-in?microsoft=unlinked')
    expect(response.headers.get('set-cookie')).not.toContain('ms_session=')
    expect(await h.sql.prepare('SELECT COUNT(*) AS n FROM users').first()).toEqual(before)
  })

  it('bootstraps only the designated Microsoft Global Administrator', async () => {
    await h.sql.prepare('DELETE FROM memberships').run()
    await h.sql.prepare("DELETE FROM settings WHERE key = 'instance_claimed_at'").run()
    h.env.MS_MICROSOFT_OWNER_OBJECT_ID = objectId
    h.env.MS_OWNER_EMAIL = 'admin@example.com'
    const wids = ['62e90394-69f5-4237-9190-012177145e10']
    expect((await callback(await start())).response.headers.get('location')).toContain('unlinked')
    const wrongAccount = await callback(await start(), undefined, {
      oid: 'f746862e-dbcf-4456-bbba-c86fc84d0a28',
      wids,
    })
    expect(wrongAccount.response.headers.get('location')).toContain('unlinked')
    expect((await callback(await start(), undefined, { wids })).response.status).toBe(303)
    expect(
      await h.sql.prepare("SELECT count(*) AS n FROM memberships WHERE role = 'owner'").first(),
    ).toEqual({ n: 1 })
    expect((await callback(await start())).response.headers.get('location')).toBe(
      '/app/emails/em_1?source=logs',
    )
  })

  it('turns off the Microsoft button and does not claim an unclaimed instance', async () => {
    await h.sql.prepare('DELETE FROM memberships').run()
    await h.sql.prepare("DELETE FROM settings WHERE key = 'instance_claimed_at'").run()
    expect((await (await h.fetch('/v1/instance')).json()).auth.microsoft).toBe(false)
    expect((await start()).headers.get('location')).toBe('/setup')
    h.env.MS_OIDC_ISSUER = microsoft + '/common/v2.0'
    expect((await (await h.fetch('/v1/instance')).json()).auth.oidc).toBe(false)
  })

  it('restricts linking to a recent same-origin session and rejects a swapped session', async () => {
    expect(
      (await h.fetch('/v1/auth/oidc/link', { method: 'POST', cookie: sessionCookie })).status,
    ).toBeGreaterThanOrEqual(400)
    const swapped = await callback(await startLink(), await sessionFor(h, userId))
    expect(swapped.response.headers.get('location')).toBe(
      '/app/settings?section=security&microsoft=expired',
    )
    await h.sql.prepare("UPDATE sessions SET created_at = '2000-01-01T00:00:00.000Z'").run()
    expect((await startLink()).status).toBe(401)
  })

  it('rejects a different tenant or a token whose validity has not begun', async () => {
    for (const claims of [{ tid: 'wrong' }, { nbf: Math.floor(Date.now() / 1000) + 600 }]) {
      const { response } = await callback(await start(), undefined, claims)
      expect(response.headers.get('location')).toBe('/sign-in?microsoft=unavailable')
      expect(response.headers.get('set-cookie')).not.toContain('ms_session=')
    }
  })

  it('refreshes signing keys once and ignores a hostile return path', async () => {
    rotate = true
    expect(
      (await callback(await startLink(), sessionCookie)).response.headers.get('location'),
    ).toBe('/app/settings?section=security&microsoft=linked')
    expect(keyReads).toBe(2)
    const { response } = await callback(await start('/app/%2f%2fevil.example'))
    expect(response.headers.get('location')).toBe('/app')
  })

  it('keeps one link and audit event when two members try to bind the same identity', async () => {
    const other = 'usr_microsoft_other'
    const now = new Date().toISOString()
    await h.sql.batch([
      h.sql
        .prepare('INSERT INTO users (id, email, created_at) VALUES (?, ?, ?)')
        .bind(other, 'other@acme.dev', now),
      h.sql
        .prepare(
          "INSERT INTO memberships (workspace_id, user_id, role, created_at) VALUES ('ws_default', ?, 'developer', ?)",
        )
        .bind(other, now),
    ])
    const otherSession = await sessionFor(h, other)
    const otherLink = await startLink(otherSession)
    const ownerLink = await startLink()
    expect((await callback(ownerLink, sessionCookie)).response.headers.get('location')).toContain(
      'microsoft=linked',
    )
    expect((await callback(otherLink, otherSession)).response.headers.get('location')).toContain(
      'microsoft=conflict',
    )
    expect(await h.sql.prepare('SELECT COUNT(*) AS n FROM external_identities').first()).toEqual({
      n: 1,
    })
    expect(
      await h.sql
        .prepare("SELECT COUNT(*) AS n FROM audit_log WHERE action = 'identity.microsoft.linked'")
        .first(),
    ).toEqual({ n: 1 })
    await h.sql.prepare('DELETE FROM memberships WHERE user_id = ?').bind(userId).run()
    expect((await h.fetch('/v1/me', { cookie: sessionCookie })).status).toBe(401)
    expect((await callback(await start())).response.headers.get('location')).toBe(
      '/sign-in?microsoft=unlinked',
    )
    await h.sql.prepare('DELETE FROM users WHERE id = ?').bind(userId).run()
    expect(await h.sql.prepare('SELECT COUNT(*) AS n FROM external_identities').first()).toEqual({
      n: 0,
    })
  })
})
