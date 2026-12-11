import { apiError, Microsoft365Connection } from '@mailysend/contracts'
import { hashApiKey, timingSafeEqual } from '@mailysend/core'
import { getCookie } from 'hono/cookie'
import { z } from 'zod'
import type { Ctx } from '../context.ts'
import {
  challengeFor,
  discover,
  FLOW_TTL_MS,
  type FlowState,
  oidcConfig,
  openFlow,
  randomToken,
  readClientSecret,
  sealFlow,
  verifyIdToken,
} from './auth-oidc.ts'
import { contextFromRequest, createRouter, enforceRateLimit, withContext } from './base.ts'

const MICROSOFT = 'https://login.microsoftonline.com'
const GRAPH = 'https://graph.microsoft.com'
const SCOPES = 'openid profile https://graph.microsoft.com/User.Read'
const CALLBACK = '/v1/microsoft-365/callback'
const LANDING = '/app/microsoft-365'
const COOKIE = 'ms_m365_connect'
const CONNECTION = 'microsoft_365_connection'
const PENDING = 'microsoft_365_pending'
const uuid = z.uuid()
const roleIds = z.array(uuid)
const appRoles = z.array(z.string().max(256)).max(100)
const ADMIN_ROLES = new Map([
  ['62e90394-69f5-4237-9190-012177145e10', 'Global Administrator'],
  ['29232cdf-9323-42fd-ade2-1d097af3e4de', 'Exchange Administrator'],
  ['9b895d92-2cd3-44c7-9d02-a6ac2d5ea5c3', 'Application Administrator'],
  ['158c047a-c907-4556-b7ef-446551a6b5f7', 'Cloud Application Administrator'],
  ['e8611ab8-c189-46e8-94e1-60213ab1f814', 'Privileged Role Administrator'],
])

interface ConnectFlow extends FlowState {
  purpose: 'm365-connect'
  workspace: string
  session: string
  tenant: string
  client: string
}

function configFor(ctx: Ctx) {
  const {
    MS_M365_CONNECT_TENANT_ID: dedicatedTenant,
    MS_M365_CONNECT_CLIENT_ID: dedicatedClient,
    MS_M365_CONNECT_CLIENT_SECRET: clientSecret,
    MS_M365_CONNECT_USE_OIDC,
  } = ctx.env
  if ([dedicatedTenant, dedicatedClient, clientSecret].every((value) => value === undefined)) {
    const oidc = MS_M365_CONNECT_USE_OIDC === '1' ? oidcConfig() : null
    if (!oidc?.tenantId) return null
    return { ...oidc, tenantId: oidc.tenantId, authority: `${MICROSOFT}/${oidc.tenantId}` }
  }
  const tenantId = uuid.safeParse(dedicatedTenant?.trim().toLowerCase())
  const clientId = uuid.safeParse(dedicatedClient?.trim().toLowerCase())
  if (!tenantId.success || !clientId.success || !clientSecret?.trim()) return null
  const authority = `${MICROSOFT}/${tenantId.data}`
  return {
    tenantId: tenantId.data,
    clientId: clientId.data,
    clientSecret,
    authority,
    issuer: `${authority}/v2.0`,
  }
}

function cookies(value: string, publicUrl: string, age: number) {
  return [
    `${COOKIE}=${value}`,
    `Path=${CALLBACK}`,
    'HttpOnly',
    'SameSite=Lax',
    ...(publicUrl.startsWith('https://') ? ['Secure'] : []),
    `Max-Age=${age}`,
  ].join('; ')
}

async function requireOwner(ctx: Ctx): Promise<void> {
  const { actor, workspace, sql } = ctx
  if (!actor.userId || actor.role !== 'owner') {
    throw apiError('workspace_owner_required')
  }
  // Some older sessions resolve a fallback workspace when membership is missing.
  const owner = await sql
    .prepare(
      "SELECT 1 AS owner FROM memberships WHERE workspace_id = ? AND user_id = ? AND role = 'owner'",
    )
    .bind(workspace.id, actor.userId)
    .first()
  if (!owner) throw apiError('workspace_owner_required')
}

function requireSameOrigin(ctx: Ctx, request: Request) {
  if (request.headers.get('origin') !== new URL(ctx.publicUrl).origin) {
    throw apiError('invalid_origin')
  }
}

const privateHeaders = { 'cache-control': 'no-store', 'referrer-policy': 'no-referrer' }
const result = (status: string, publicUrl: string) =>
  new Response(null, {
    status: 303,
    headers: {
      ...privateHeaders,
      location: `${LANDING}?connection=${status}`,
      'set-cookie': cookies('', publicUrl, 0),
    },
  })

export const microsoft365 = createRouter()

microsoft365.get('/', withContext(), async (c) => {
  const ctx = c.get('ctx')
  await requireOwner(ctx)
  const row = await ctx.sql
    .prepare('SELECT value FROM settings WHERE workspace_id = ? AND key = ?')
    .bind(ctx.workspace.id, CONNECTION)
    .first<{ value: string }>()
  return Response.json(
    {
      configured: configFor(ctx) !== null,
      redirect_uri: ctx.publicUrl + CALLBACK,
      connection: row ? Microsoft365Connection.parse(JSON.parse(row.value)) : null,
    },
    { headers: privateHeaders },
  )
})

microsoft365.post('/connect', withContext(), async (c) => {
  const ctx = c.get('ctx')
  await requireOwner(ctx)
  requireSameOrigin(ctx, c.req.raw)
  const config = configFor(ctx)
  if (!config)
    throw apiError('not_implemented', {
      message: 'Configure the Microsoft Entra sign-in application first.',
    })
  const session = getCookie(c, 'ms_session')
  if (!session) throw apiError('not_signed_in')

  const flow: ConnectFlow = {
    purpose: 'm365-connect',
    state: randomToken(),
    nonce: randomToken(),
    verifier: randomToken(),
    at: Date.now(),
    workspace: ctx.workspace.id,
    session: await hashApiKey(session),
    tenant: config.tenantId,
    client: config.clientId,
  }
  const url = new URL(`${config.authority}/oauth2/v2.0/authorize`)
  url.search = new URLSearchParams({
    client_id: config.clientId,
    redirect_uri: ctx.publicUrl + CALLBACK,
    scope: SCOPES,
    response_type: 'code',
    response_mode: 'query',
    state: flow.state,
    nonce: flow.nonce,
    code_challenge_method: 'S256',
    code_challenge: await challengeFor(flow.verifier),
    prompt: 'select_account',
  }).toString()

  await ctx.sql
    .prepare(
      `INSERT INTO settings (workspace_id, key, value, updated_at) VALUES (?, ?, ?, ?)
     ON CONFLICT (workspace_id, key) DO UPDATE SET value = excluded.value, updated_at = excluded.updated_at`,
    )
    .bind(ctx.workspace.id, PENDING, flow.state, new Date(flow.at).toISOString())
    .run()

  return Response.json(
    { authorization_url: url.href },
    {
      headers: {
        ...privateHeaders,
        'set-cookie': cookies(
          await sealFlow(flow, ctx.env.MS_SECRET),
          ctx.publicUrl,
          FLOW_TTL_MS / 1000,
        ),
      },
    },
  )
})

microsoft365.get('/callback', async (c) => {
  let ctx: Ctx
  try {
    ctx = await contextFromRequest(c.req.raw)
    await requireOwner(ctx)
    await enforceRateLimit(ctx)
  } catch {
    return new Response(null, {
      status: 303,
      headers: { ...privateHeaders, location: LANDING, 'set-cookie': cookies('', c.req.url, 0) },
    })
  }
  const config = configFor(ctx)
  if (!config) return result('unavailable', ctx.publicUrl)
  const flow = await openFlow<ConnectFlow>(getCookie(c, COOKIE), ctx.env.MS_SECRET)
  const session = getCookie(c, 'ms_session')
  const state = c.req.query('state')
  if (
    flow?.purpose !== 'm365-connect' ||
    !session ||
    !state ||
    !timingSafeEqual(flow.state, state) ||
    !timingSafeEqual(flow.session, await hashApiKey(session)) ||
    flow.workspace !== ctx.workspace.id ||
    flow.tenant !== config.tenantId ||
    flow.client !== config.clientId
  ) {
    return result('expired', ctx.publicUrl)
  }
  const pending = await ctx.sql
    .prepare('SELECT value FROM settings WHERE workspace_id = ? AND key = ?')
    .bind(flow.workspace, PENDING)
    .first<{ value: string }>()
  if (pending?.value !== state) return result('expired', ctx.publicUrl)
  if (c.req.query('error')) return result('cancelled', ctx.publicUrl)
  const code = c.req.query('code')
  if (!code) return result('expired', ctx.publicUrl)

  const connection = await verifyConnection(config, ctx.publicUrl, flow, code).catch(() => null)
  if (!connection) return result('verification_failed', ctx.publicUrl)
  if (connection === 'admin_required') return result(connection, ctx.publicUrl)
  const [saved] = await ctx.sql.batch([
    ctx.sql
      .prepare(
        `INSERT INTO settings (workspace_id, key, value, updated_at)
       SELECT ?, ?, ?, ? WHERE EXISTS (SELECT 1 FROM settings WHERE workspace_id = ? AND key = ? AND value = ?)
         AND EXISTS (SELECT 1 FROM memberships WHERE workspace_id = ? AND user_id = ? AND role = 'owner')
       ON CONFLICT (workspace_id, key) DO UPDATE SET value = excluded.value, updated_at = excluded.updated_at
       RETURNING key`,
      )
      .bind(
        flow.workspace,
        CONNECTION,
        JSON.stringify(connection),
        connection.verified_at,
        flow.workspace,
        PENDING,
        state,
        flow.workspace,
        ctx.actor.userId,
      ),
    ctx.sql
      .prepare('DELETE FROM settings WHERE workspace_id = ? AND key = ? AND value = ?')
      .bind(flow.workspace, PENDING, state),
  ])
  return result(saved?.results.length ? 'connected' : 'expired', ctx.publicUrl)
})

async function verifyConnection(
  config: NonNullable<ReturnType<typeof configFor>>,
  publicUrl: string,
  flow: ConnectFlow,
  code: string,
) {
  const response = await fetch(`${config.authority}/oauth2/v2.0/token`, {
    method: 'POST',
    redirect: 'manual',
    body: new URLSearchParams({
      client_id: config.clientId,
      client_secret: await readClientSecret(config),
      code,
      code_verifier: flow.verifier,
      grant_type: 'authorization_code',
      redirect_uri: publicUrl + CALLBACK,
      scope: SCOPES,
    }),
    signal: AbortSignal.timeout(10_000),
  })
  if (!response.ok) return null
  const tokens = z
    .object({ id_token: z.string(), access_token: z.string(), scope: z.string() })
    .parse(await response.json())
  const { jwks_uri: jwks } = await discover(config.issuer)
  if (new URL(jwks).origin !== MICROSOFT) return null
  const claims = await verifyIdToken(
    tokens.id_token,
    config,
    jwks,
    (issuer) =>
      issuer === undefined || issuer.replace('{tenantid}', config.tenantId) === config.issuer,
  )
  const oid = uuid.safeParse(claims.oid)
  if (
    !oid.success ||
    claims.tid?.toLowerCase() !== config.tenantId ||
    claims.aud !== config.clientId ||
    typeof claims.nonce !== 'string' ||
    !timingSafeEqual(claims.nonce, flow.nonce)
  )
    return null
  const roles = [
    ...new Set(roleIds.safeParse(claims.wids).data?.map((role) => role.toLowerCase()) ?? []),
  ]
  if (!roles.some((role) => ADMIN_ROLES.has(role))) return 'admin_required' as const
  // Use Microsoft's scope response and Graph itself as evidence of the delegated
  // grant. Access tokens for Graph are opaque to this application.
  const granted = [
    ...new Set(
      tokens.scope
        .split(/\s+/)
        .filter(Boolean)
        .map((scope) => scope.replace(`${GRAPH}/`, '')),
    ),
  ]
  if (!granted.some((scope) => scope.toLowerCase() === 'user.read')) return null
  const me = await fetch(`${GRAPH}/v1.0/me?$select=id,displayName,userPrincipalName`, {
    headers: { authorization: `Bearer ${tokens.access_token}` },
    redirect: 'manual',
    signal: AbortSignal.timeout(10_000),
  })
  if (!me.ok) return null
  const profile = z
    .object({
      id: uuid,
      displayName: z.string().nullish(),
      userPrincipalName: z.string().nullish(),
    })
    .parse(await me.json())
  if (profile.id.toLowerCase() !== oid.data.toLowerCase()) return null

  return Microsoft365Connection.parse({
    tenant_id: config.tenantId,
    application_id: config.clientId,
    object_id: oid.data,
    account: profile.userPrincipalName ?? null,
    display_name: profile.displayName ?? null,
    issuer: config.issuer,
    directory_roles: roles.map((id) => ({ id, name: ADMIN_ROLES.get(id) ?? null })),
    application_roles: appRoles.safeParse(claims.roles).data ?? [],
    granted_scopes: granted,
    verified_at: new Date().toISOString(),
  })
}

microsoft365.delete('/', withContext(), async (c) => {
  const ctx = c.get('ctx')
  await requireOwner(ctx)
  requireSameOrigin(ctx, c.req.raw)
  await ctx.sql
    .prepare('DELETE FROM settings WHERE workspace_id = ? AND key IN (?, ?)')
    .bind(ctx.workspace.id, CONNECTION, PENDING)
    .run()
  return Response.json({ deleted: true }, { headers: privateHeaders })
})
