import { base64url } from '@mailysend/core'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import { claimFor, type Harness, harness, sessionFor } from './harness.ts'

const base = '/v1/microsoft-365'
const origin = 'https://mail.acme.dev'
const tenant = 'e24e2faa-6de9-4fc9-91bc-2ddd8d89c719'
const client = '55ccebf1-ef8e-42d7-8d88-fdf933b2fe05'
const providerObject = '3cc6ada0-07d2-4def-a00e-85fa16926f51'
const issuer = `https://login.microsoftonline.com/${tenant}/v2.0`
const jwks = `https://login.microsoftonline.com/${tenant}/discovery/v2.0/keys`
const globalAdmin = '62e90394-69f5-4237-9190-012177145e10'
const accessToken = 'test-graph-access-token'
let h: Harness
let owner: string
let cookie: string
let signing: CryptoKeyPair
let jwk: JsonWebKey

beforeAll(async () => {
  signing = await crypto.subtle.generateKey(
    {
      name: 'RSASSA-PKCS1-v1_5',
      modulusLength: 2048,
      publicExponent: new Uint8Array([1, 0, 1]),
      hash: 'SHA-256',
    },
    true,
    ['sign', 'verify'],
  )
  jwk = await crypto.subtle.exportKey('jwk', signing.publicKey)
})

beforeEach(async () => {
  h = await harness({
    MS_M365_CONNECT_TENANT_ID: tenant,
    MS_M365_CONNECT_CLIENT_ID: client,
    MS_M365_CONNECT_CLIENT_SECRET: 'test-microsoft-web-app-secret',
  })
  owner = await claimFor(h)
  cookie = await sessionFor(h, owner)
})

afterEach(() => vi.unstubAllGlobals())

async function begin(session = cookie) {
  const started = await h.fetch(`${base}/connect`, {
    method: 'POST',
    cookie: session,
    headers: { origin },
  })
  expect(started.status).toBe(200)
  const url = new URL(((await started.json()) as { authorization_url: string }).authorization_url)
  return { url, flowCookie: h.cookieFrom(started) }
}

async function sign(claims: Record<string, unknown>) {
  const header = base64url.encode(JSON.stringify({ alg: 'RS256', kid: 'key-for-m365-test' }))
  const payload = base64url.encode(JSON.stringify(claims))
  const signed = `${header}.${payload}`
  const signature = await crypto.subtle.sign(
    'RSASSA-PKCS1-v1_5',
    signing.privateKey,
    new TextEncoder().encode(signed),
  )
  return `${signed}.${base64url.encode(new Uint8Array(signature))}`
}

async function microsoft(url: URL, overrides: Record<string, unknown> = {}, keyIssuer = issuer) {
  const token = await sign({
    iss: issuer,
    aud: client,
    exp: Math.floor(Date.now() / 1000) + 300,
    nonce: url.searchParams.get('nonce'),
    tid: tenant,
    oid: providerObject,
    wids: [globalAdmin],
    roles: ['Portal.Test'],
    ...overrides,
  })
  const fetchMock = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const href = String(input)
    if (href.endsWith('/oauth2/v2.0/token')) {
      if (!(init?.body instanceof URLSearchParams)) throw new Error('Expected OAuth form data')
      const verifier = init.body.get('code_verifier')!
      const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier))
      expect(base64url.encode(new Uint8Array(digest))).toBe(url.searchParams.get('code_challenge'))
      return Response.json({
        id_token: token,
        access_token: accessToken,
        scope: 'User.Read profile openid',
      })
    }
    if (href.includes('/.well-known/openid-configuration')) {
      return Response.json({ issuer, jwks_uri: jwks })
    }
    if (href === jwks)
      return Response.json({ keys: [{ ...jwk, kid: 'key-for-m365-test', issuer: keyIssuer }] })
    if (href.startsWith('https://graph.microsoft.com/v1.0/me?')) {
      expect(new Headers(init?.headers).get('authorization')).toBe(`Bearer ${accessToken}`)
      return Response.json({
        id: providerObject,
        displayName: 'Taylor Admin',
        userPrincipalName: 'taylor@acme.test',
      })
    }
    throw new Error('Unexpected Microsoft request')
  })
  vi.stubGlobal('fetch', fetchMock)
  return { fetchMock, token }
}

const finish = (
  url: URL,
  flowCookie: string,
  session = cookie,
  state = url.searchParams.get('state')!,
) =>
  h.fetch(`${base}/callback?code=test-code&state=${encodeURIComponent(state)}`, {
    cookie: `${session}; ${flowCookie}`,
  })

describe('Microsoft 365 workspace connection', () => {
  it('uses the single-tenant dashboard app and Secrets Store for the opted-in fallback', async () => {
    const getSecret = vi.fn(async () => 'fallback-secret')
    delete h.env.MS_M365_CONNECT_TENANT_ID
    delete h.env.MS_M365_CONNECT_CLIENT_ID
    delete h.env.MS_M365_CONNECT_CLIENT_SECRET
    h.env.MS_OIDC_ISSUER = issuer
    h.env.MS_OIDC_CLIENT_ID = client
    h.env.MS_OIDC_CLIENT_SECRET_STORE = { get: getSecret }

    expect(await (await h.fetch(base, { cookie })).json()).toMatchObject({ configured: false })
    h.env.MS_M365_CONNECT_USE_OIDC = '1'
    const { url, flowCookie } = await begin()
    expect(url.searchParams.get('client_id')).toBe(client)
    expect(url.searchParams.get('redirect_uri')).toBe(`${origin}${base}/callback`)
    expect(getSecret).not.toHaveBeenCalled()
    const { fetchMock } = await microsoft(url)
    expect((await finish(url, flowCookie)).headers.get('location')).toContain(
      'connection=connected',
    )
    expect(getSecret).toHaveBeenCalledOnce()
    const tokenBody = fetchMock.mock.calls[0]?.[1]?.body
    expect((tokenBody as URLSearchParams).get('client_secret')).toBe('fallback-secret')
  })

  it('refuses fallback if a dedicated app was partially configured', async () => {
    h.env.MS_M365_CONNECT_USE_OIDC = '1'
    h.env.MS_OIDC_ISSUER = issuer
    h.env.MS_OIDC_CLIENT_ID = client
    h.env.MS_OIDC_CLIENT_SECRET = 'fallback-secret'
    delete h.env.MS_M365_CONNECT_CLIENT_SECRET
    expect(await (await h.fetch(base, { cookie })).json()).toMatchObject({ configured: false })
  })

  it('requires an owner session and rejects a cross-origin start', async () => {
    expect((await h.fetch(base)).status).toBe(401)
    const wrongOrigin = await h.fetch(`${base}/connect`, {
      method: 'POST',
      cookie,
      headers: { origin: 'https://elsewhere.test' },
    })
    expect(wrongOrigin.status).toBe(403)
    await h.sql
      .prepare("UPDATE memberships SET role = 'developer' WHERE user_id = ?")
      .bind(owner)
      .run()
    expect((await h.fetch(base, { cookie })).status).toBe(403)
  })

  it('verifies a tenant admin, stores only claims and scopes, and disconnects', async () => {
    const { url, flowCookie } = await begin()
    expect(url.origin).toBe('https://login.microsoftonline.com')
    expect(url.searchParams.get('scope')).toBe(
      'openid profile https://graph.microsoft.com/User.Read',
    )
    const { token } = await microsoft(url)
    const saved = await finish(url, flowCookie)
    expect(saved.headers.get('location')).toBe('/app/microsoft-365?connection=connected')
    const view = await h.fetch(base, { cookie })
    const text = await view.text()
    expect(JSON.parse(text)).toMatchObject({
      configured: true,
      connection: {
        tenant_id: tenant,
        object_id: providerObject,
        directory_roles: [{ id: globalAdmin, name: 'Global Administrator' }],
        application_roles: ['Portal.Test'],
        granted_scopes: ['User.Read', 'profile', 'openid'],
      },
    })
    expect(text).not.toContain(accessToken)
    expect(text).not.toContain(token)
    const stored = await h.sql
      .prepare("SELECT value FROM settings WHERE key = 'microsoft_365_connection'")
      .first<{ value: string }>()
    expect(stored?.value).not.toContain(accessToken)
    expect(stored?.value).not.toContain(token)
    expect((await finish(url, flowCookie)).headers.get('location')).toContain('connection=expired')
    const disconnected = await h.fetch(base, { method: 'DELETE', cookie, headers: { origin } })
    expect(await disconnected.json()).toEqual({ deleted: true })
    expect(await (await h.fetch(base, { cookie })).json()).toMatchObject({ connection: null })
  })

  it('rejects callbacks with the wrong state, a different session, or a superseded start', async () => {
    const { url, flowCookie } = await begin()
    const { fetchMock } = await microsoft(url)
    const newSession = await sessionFor(h, owner)
    expect(
      (await finish(url, flowCookie, cookie, 'different-state')).headers.get('location'),
    ).toContain('connection=expired')
    expect((await finish(url, flowCookie, newSession)).headers.get('location')).toContain(
      'connection=expired',
    )
    await begin()
    expect((await finish(url, flowCookie)).headers.get('location')).toContain('connection=expired')
    expect(fetchMock).not.toHaveBeenCalled()
  })

  it.each([
    { claims: { wids: [] }, status: 'admin_required' },
    { claims: { tid: client }, status: 'verification_failed' },
    { claims: { nonce: 'different-attempt' }, status: 'verification_failed' },
  ])(
    'fails closed on Microsoft claims that do not establish the connection',
    async ({ claims, status }) => {
      const { url, flowCookie } = await begin()
      const { fetchMock } = await microsoft(url, claims)
      expect((await finish(url, flowCookie)).headers.get('location')).toContain(
        `connection=${status}`,
      )
      expect(await (await h.fetch(base, { cookie })).json()).toMatchObject({ connection: null })
      expect(
        fetchMock.mock.calls.some(([target]) =>
          String(target).startsWith('https://graph.microsoft.com/'),
        ),
      ).toBe(false)
    },
  )
})
