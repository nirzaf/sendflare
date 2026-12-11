import { doName } from '@mailysend/core'
import type { QueueBatch } from '@mailysend/platform'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { consumeSend, reclaimStuckSends } from '../src/server/send/consumer.ts'
import type { SendJob } from '../src/server/send/envelope.ts'
import { buildRouter, decryptCredentials } from '../src/server/services/providers.ts'
import { claimFor, type Harness, harness, sessionFor } from './harness.ts'

let h: Harness
let cookie: string

beforeEach(async () => {
  h = await harness()
  cookie = await sessionFor(h, await claimFor(h))
})

afterEach(() => {
  vi.unstubAllGlobals()
})

const saveGraph = (config: Record<string, unknown> = {}) =>
  h.fetch('/v1/providers/microsoft_graph', {
    method: 'PUT',
    cookie,
    body: JSON.stringify({
      enabled: true,
      credentials: {
        tenant_id: 'e24e2faa-6de9-4fc9-91bc-2ddd8d89c719',
        client_id: '55ccebf1-ef8e-42d7-8d88-fdf933b2fe05',
        client_secret: 'client-secret-test',
      },
      config: { authorized_senders: 'sender@acme.test', ...config },
    }),
  })

async function graphDomainAndQueue() {
  h.env.MS_DATA_KEY = 'dedicated-test-data-key-32-bytes-long'
  expect((await saveGraph()).status).toBe(200)
  const created = await h.fetch('/v1/domains', {
    method: 'POST',
    cookie,
    body: JSON.stringify({ name: 'acme.test', provider: 'microsoft_graph' }),
  })
  expect(created.status).toBe(201)
  const domain = (await created.json()) as { id: string }
  const jobs: SendJob[] = []
  h.env.SEND_QUEUE = {
    send: async (job: SendJob) => jobs.push(job),
    sendBatch: async () => {},
  } as never
  return { domainId: domain.id, jobs }
}

async function enqueueGraphSend() {
  const accepted = await h.fetch('/v1/mail/send', {
    method: 'POST',
    cookie,
    body: JSON.stringify({
      from: 'sender@acme.test',
      to: ['recipient@example.test'],
      subject: 'Graph queue test',
      text: 'Queue lifecycle check.',
      immediate: false,
    }),
  })
  expect(accepted.status).toBe(200)
}

function sendBatch(job: SendJob, attempts = 1) {
  const ack = vi.fn()
  const retry = vi.fn()
  const batch = {
    queue: 'ms-send',
    messages: [
      { id: `message-${job.email_id}`, timestamp: new Date(), attempts, body: job, ack, retry },
    ],
    ackAll: vi.fn(),
    retryAll: vi.fn(),
  } as unknown as QueueBatch<SendJob>
  return { batch, ack, retry }
}

describe('Microsoft Graph configuration and authorization', () => {
  it('lists every page of Microsoft domains only for a matching tenant identity', async () => {
    const tenant = 'e24e2faa-6de9-4fc9-91bc-2ddd8d89c719'
    h.env.MS_DEFAULT_PROVIDER = 'microsoft_graph'
    h.env.MS_GRAPH_TENANT_ID = tenant
    h.env.MS_GRAPH_CLIENT_ID = '55ccebf1-ef8e-42d7-8d88-fdf933b2fe05'
    h.env.MS_GRAPH_CLIENT_SECRET = 'domain-list-secret'
    h.env.MS_GRAPH_TENANT_MAILBOXES = '1'
    const list = () => h.fetch('/v1/domains/microsoft-tenant', { cookie })
    const upstream = vi.fn(async (input: RequestInfo | URL) => {
      const url = new URL(String(input))
      if (url.pathname.endsWith('/token')) return Response.json({ access_token: 'domain-token' })
      if (url.searchParams.has('$skiptoken')) {
        return Response.json({ value: [{ id: 'pending.example', isVerified: false }] })
      }
      return Response.json({
        value: [{ id: 'example.com', isVerified: true, isDefault: true }],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/domains?$skiptoken=page2',
      })
    })
    vi.stubGlobal('fetch', upstream)
    expect(await (await list()).json()).toEqual({
      status: 'microsoft_account_required',
      domains: [],
    })
    expect(upstream).not.toHaveBeenCalled()

    await h.sql
      .prepare(
        `INSERT INTO external_identities (id, provider, tenant_id, object_id, user_id, created_at)
         SELECT 'identity-test', 'microsoft', ?, 'object-test', user_id, created_at FROM sessions LIMIT 1`,
      )
      .bind(tenant)
      .run()
    expect(await (await list()).json()).toEqual({
      status: 'ready',
      domains: [
        { name: 'example.com', verified: true, default: true, initial: false },
        { name: 'pending.example', verified: false, default: false, initial: false },
      ],
    })
    expect(await (await h.fetch('/v1/domains', { cookie })).json()).toMatchObject({ data: [] })
    expect(upstream.mock.calls.map(([url]) => String(url))).toContain(
      'https://graph.microsoft.com/v1.0/domains',
    )
  })

  it('uses the tenant mailbox policy for unregistered local domains and explicit live test senders', async () => {
    h.env.MS_DEFAULT_PROVIDER = 'microsoft_graph'
    h.env.MS_GRAPH_TENANT_ID = 'e24e2faa-6de9-4fc9-91bc-2ddd8d89c719'
    h.env.MS_GRAPH_CLIENT_ID = '55ccebf1-ef8e-42d7-8d88-fdf933b2fe05'
    h.env.MS_GRAPH_CLIENT_SECRET = 'graph-test-secret'
    h.env.MS_GRAPH_SENDER_MAILBOXES = 'sender@acme.test'
    h.env.MS_GRAPH_TENANT_MAILBOXES = '1'
    const submitted: string[] = []
    vi.stubGlobal(
      'fetch',
      vi.fn(async (input: RequestInfo | URL) => {
        const url = String(input)
        if (url.endsWith('/token')) return Response.json({ access_token: 'mock-graph-token' })
        submitted.push(new URL(url).pathname)
        return new Response(null, { status: 202 })
      }),
    )
    const sender = 'operator@another-tenant-domain.test'
    const sent = await h.fetch('/v1/providers/microsoft_graph/test-send', {
      method: 'POST',
      cookie,
      headers: { origin: h.env.MS_PUBLIC_URL },
      body: JSON.stringify({ sender, recipient: 'recipient@example.test' }),
    })
    expect(await sent.json()).toMatchObject({ status: 'accepted' })
    expect(submitted).toEqual([`/v1.0/users/${encodeURIComponent(sender)}/sendMail`])

    h.env.SEND_QUEUE = { send: async () => {}, sendBatch: async () => {} } as never
    const queued = await h.fetch('/v1/mail/send', {
      method: 'POST',
      cookie,
      body: JSON.stringify({
        from: sender,
        to: ['recipient@example.test'],
        subject: 'Tenant mailbox',
        text: 'Test',
        immediate: false,
      }),
    })
    expect(queued.status).toBe(200)
    expect(
      await h.sql
        .prepare('SELECT domain_id FROM messages WHERE from_address = ?')
        .bind(sender)
        .first(),
    ).toEqual({ domain_id: null })
  })

  it('recognizes the deployment Secrets Store binding without exposing its value', async () => {
    h.env.MS_DEFAULT_PROVIDER = 'microsoft_graph'
    h.env.MS_GRAPH_TENANT_ID = 'e24e2faa-6de9-4fc9-91bc-2ddd8d89c719'
    h.env.MS_GRAPH_CLIENT_ID = '55ccebf1-ef8e-42d7-8d88-fdf933b2fe05'
    h.env.MS_GRAPH_SENDER_MAILBOXES = 'sender@acme.test'
    const get = vi.fn(async () => 'bound-graph-test-secret')
    h.env.MS_GRAPH_CLIENT_SECRET_STORE = { get }

    const response = await h.fetch('/v1/providers', { cookie })
    const result = await response.json()
    expect(result).toMatchObject({
      default_provider: 'microsoft_graph',
      environment_fallback: ['microsoft_graph'],
      graph_test_sender: 'sender@acme.test',
    })
    expect(get).toHaveBeenCalled()
    expect(JSON.stringify(result)).not.toContain('bound-graph-test-secret')
  })

  it('requires a dedicated data key and never returns the stored client secret', async () => {
    const missingKey = await saveGraph()
    expect(missingKey.status).toBe(422)
    expect(await missingKey.text()).toContain('MS_DATA_KEY')

    h.env.MS_DATA_KEY = 'dedicated-test-data-key-32-bytes-long'
    const saved = await saveGraph()
    expect(saved.status).toBe(200)
    const response = await saved.json()
    expect(JSON.stringify(response)).not.toContain('client-secret-test')
    expect(response).toMatchObject({
      provider: 'microsoft_graph',
      credentials_set: ['tenant_id', 'client_id', 'client_secret'],
    })

    const stored = await h.sql
      .prepare("SELECT credentials FROM provider_configs WHERE provider = 'microsoft_graph'")
      .first<{ credentials: string }>()
    expect(stored?.credentials).toBeTruthy()
    expect(stored?.credentials).not.toContain('client-secret-test')
    await expect(decryptCredentials(stored!.credentials, h.env)).resolves.toEqual({
      tenant_id: 'e24e2faa-6de9-4fc9-91bc-2ddd8d89c719',
      client_id: '55ccebf1-ef8e-42d7-8d88-fdf933b2fe05',
      client_secret: 'client-secret-test',
    })

    const listed = await h.fetch('/v1/providers', { cookie })
    const listText = await listed.text()
    expect(listText).toContain('microsoft_graph')
    expect(listText).not.toContain('client-secret-test')
  })

  it('runs Graph alone without other provider credentials and separates auth from test send', async () => {
    h.env.MS_DATA_KEY = 'dedicated-test-data-key-32-bytes-long'
    expect((await saveGraph()).status).toBe(200)

    const router = await buildRouter(h.sql, 'ws_default', h.env)
    expect(router.providers.map((provider) => provider.name)).toEqual(['microsoft_graph'])

    let graphSends = 0
    const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
      const url = String(input)
      if (url.includes('/oauth2/v2.0/token')) {
        return Response.json({ access_token: 'mock-access-token', expires_in: 3600 })
      }
      graphSends++
      return new Response(null, { status: 202 })
    })
    vi.stubGlobal('fetch', fetchMock)

    const authentication = await h.fetch('/v1/providers/microsoft_graph/test', {
      method: 'POST',
      cookie,
    })
    expect(authentication.status).toBe(200)
    const authResult = (await authentication.json()) as { status: string; detail: string }
    expect(authResult.status).toBe('ok')
    expect(authResult.detail).toContain('does not confirm Exchange mailbox send authorization')
    expect(graphSends).toBe(0)

    const testSend = await h.fetch('/v1/providers/microsoft_graph/test-send', {
      method: 'POST',
      cookie,
      headers: { origin: 'https://mail.acme.dev' },
      body: JSON.stringify({ recipient: 'owner@example.test' }),
    })
    expect(testSend.status).toBe(200)
    expect(await testSend.json()).toMatchObject({ provider: 'microsoft_graph', status: 'accepted' })
    expect(graphSends).toBe(1)
    const testMode = await h.fetch('/v1/providers/microsoft_graph/test-send', {
      method: 'POST',
      cookie,
      headers: { origin: 'https://mail.acme.dev', 'ms-environment': 'test' },
      body: JSON.stringify({ recipient: 'owner@example.test' }),
    })
    expect(testMode.status).toBe(422)
    expect(graphSends).toBe(1)
  })

  it('rejects an unauthorized sender before queueing and binds Graph domains without fake DNS', async () => {
    h.env.MS_DATA_KEY = 'dedicated-test-data-key-32-bytes-long'
    expect((await saveGraph()).status).toBe(200)

    const created = await h.fetch('/v1/domains', {
      method: 'POST',
      cookie,
      body: JSON.stringify({ name: 'acme.test', provider: 'microsoft_graph' }),
    })
    expect(created.status).toBe(201)
    const domain = (await created.json()) as { id: string; status: string; records: unknown[] }
    expect(domain.status).toBe('external')
    expect(domain.records).toEqual([])
    const keys = await h.sql
      .prepare('SELECT dkim_private_key, dkim_public_key FROM domains WHERE id = ?')
      .bind(domain.id)
      .first<{ dkim_private_key: string | null; dkim_public_key: string | null }>()
    expect(keys).toEqual({ dkim_private_key: null, dkim_public_key: null })

    const jobs: unknown[] = []
    h.env.SEND_QUEUE = {
      send: async (job: unknown) => jobs.push(job),
      sendBatch: async () => {},
    } as never
    const unauthenticated = await h.fetch('/v1/mail/send', {
      method: 'POST',
      cookie,
      body: JSON.stringify({
        from: 'other@acme.test',
        to: ['recipient@example.test'],
        subject: 'Should be rejected',
        text: 'Not sent',
        immediate: false,
      }),
    })
    expect((await unauthenticated.text()).toLowerCase()).toContain('authorized sender')
    expect(unauthenticated.status).toBe(403)
    expect(jobs).toHaveLength(0)

    const verificationFetch = vi.fn()
    vi.stubGlobal('fetch', verificationFetch)
    const verification = await h.fetch(`/v1/domains/${domain.id}/verify`, {
      method: 'POST',
      cookie,
    })
    expect(verification.status).toBe(200)
    expect(verificationFetch).not.toHaveBeenCalled()
  })

  it('enforces tenant-level Graph limits across mailbox addresses', async () => {
    const limits = {
      maxMessagesPerMinute: 10,
      maxRecipientsPerMessage: 10,
      maxRecipientsPerDay: 2,
      maxConcurrentRequests: 1,
    }
    const actor = h.env.SENDING_DOMAIN.get(
      doName('SendingDomain', 'ws_default', 'microsoft-graph:e24e2faa-6de9-4fc9-91bc-2ddd8d89c719'),
    )
    const first = await actor.reserveGraph({
      reservationId: 'graph-one',
      mailbox: 'first@acme.test',
      recipients: 1,
      limits,
    })
    expect(first.granted).toBe(true)

    const concurrentMailbox = await actor.reserveGraph({
      reservationId: 'graph-two',
      mailbox: 'second@acme.test',
      recipients: 1,
      limits,
    })
    expect(concurrentMailbox).toMatchObject({ granted: false, reason: 'concurrency' })

    await actor.completeGraph('graph-one', 'accepted')
    const dailyLimit = await actor.reserveGraph({
      reservationId: 'graph-three',
      mailbox: 'second@acme.test',
      recipients: 1,
      limits: { ...limits, maxRecipientsPerDay: 1 },
    })
    expect(dailyLimit).toMatchObject({ granted: false, reason: 'recipients_per_day' })
  })

  it('marks ambiguous sends unknown and does not retry or reclaim them for another POST', async () => {
    const { jobs } = await graphDomainAndQueue()
    await enqueueGraphSend()
    const job = jobs[0]!
    let graphPosts = 0
    vi.stubGlobal(
      'fetch',
      vi.fn(async (input: RequestInfo | URL) => {
        if (String(input).includes('/oauth2/v2.0/token')) {
          return Response.json({ access_token: 'mock-access-token', expires_in: 3600 })
        }
        graphPosts++
        return new Response('service unavailable', { status: 503 })
      }),
    )
    const delivered = sendBatch(job)
    await consumeSend(delivered.batch, h.env)

    expect(graphPosts).toBe(1)
    expect(delivered.ack).toHaveBeenCalledOnce()
    expect(delivered.retry).not.toHaveBeenCalled()
    const unknown = await h.sql
      .prepare('SELECT status, provider, submission_started_at FROM messages WHERE id = ?')
      .bind(job.email_id)
      .first<{ status: string; provider: string; submission_started_at: string | null }>()
    expect(unknown).toMatchObject({ status: 'unknown', provider: 'microsoft_graph' })
    expect(unknown?.submission_started_at).toBeTruthy()

    await enqueueGraphSend()
    const interrupted = jobs[1]!
    await h.sql
      .prepare(
        `UPDATE messages SET status = 'sending', state_rank = 20, provider = 'microsoft_graph',
           submission_started_at = ?, lease_until = ? WHERE id = ?`,
      )
      .bind(new Date().toISOString(), Date.now() - 300_000, interrupted.email_id)
      .run()
    expect(await reclaimStuckSends(h.env, 'ws_default')).toBe(1)
    const recovered = await h.sql
      .prepare('SELECT status, submission_started_at FROM messages WHERE id = ?')
      .bind(interrupted.email_id)
      .first<{ status: string; submission_started_at: string | null }>()
    expect(recovered?.status).toBe('unknown')
    expect(graphPosts).toBe(1)
  })

  it('keeps a 202 accepted send final when the event queue fails and the job is redelivered', async () => {
    const { jobs } = await graphDomainAndQueue()
    await enqueueGraphSend()
    const job = jobs[0]!
    let graphPosts = 0
    vi.stubGlobal(
      'fetch',
      vi.fn(async (input: RequestInfo | URL) => {
        if (String(input).includes('/oauth2/v2.0/token')) {
          return Response.json({ access_token: 'mock-access-token', expires_in: 3600 })
        }
        graphPosts++
        return new Response(null, { status: 202 })
      }),
    )
    h.env.EVENTS_QUEUE = {
      send: async () => {
        throw new Error('event queue unavailable')
      },
    } as never

    const first = sendBatch(job)
    await consumeSend(first.batch, h.env)
    const redelivery = sendBatch(job, 2)
    await consumeSend(redelivery.batch, h.env)

    expect(graphPosts).toBe(1)
    expect(first.ack).toHaveBeenCalledOnce()
    expect(redelivery.ack).toHaveBeenCalledOnce()
    const sent = await h.sql
      .prepare(
        'SELECT status, provider, provider_message_id, submission_started_at FROM messages WHERE id = ?',
      )
      .bind(job.email_id)
      .first<{
        status: string
        provider: string
        provider_message_id: string | null
        submission_started_at: string | null
      }>()
    expect(sent).toMatchObject({
      status: 'sent',
      provider: 'microsoft_graph',
      provider_message_id: null,
    })
    expect(sent?.submission_started_at).toBeNull()
  })

  it('submits only once when the queue delivers the same Graph job concurrently', async () => {
    const { jobs } = await graphDomainAndQueue()
    await enqueueGraphSend()
    const job = jobs[0]!
    let graphPosts = 0
    let signalGraphStarted!: () => void
    let resolveGraphResponse!: (response: Response) => void
    const graphStarted = new Promise<void>((resolve) => {
      signalGraphStarted = resolve
    })
    const graphResponse = new Promise<Response>((resolve) => {
      resolveGraphResponse = resolve
    })
    vi.stubGlobal(
      'fetch',
      vi.fn(async (input: RequestInfo | URL) => {
        if (String(input).includes('/oauth2/v2.0/token')) {
          return Response.json({ access_token: 'mock-access-token', expires_in: 3600 })
        }
        graphPosts++
        signalGraphStarted()
        return await graphResponse
      }),
    )

    const first = sendBatch(job)
    const firstAttempt = consumeSend(first.batch, h.env)
    await graphStarted

    const concurrent = sendBatch(job)
    await consumeSend(concurrent.batch, h.env)
    expect(graphPosts).toBe(1)

    resolveGraphResponse(new Response(null, { status: 202 }))
    await firstAttempt

    expect(first.ack).toHaveBeenCalledOnce()
    expect(concurrent.ack).toHaveBeenCalledOnce()
    expect(first.retry).not.toHaveBeenCalled()
    expect(concurrent.retry).not.toHaveBeenCalled()
    const sent = await h.sql
      .prepare('SELECT status, provider FROM messages WHERE id = ?')
      .bind(job.email_id)
      .first<{ status: string; provider: string }>()
    expect(sent).toEqual({ status: 'sent', provider: 'microsoft_graph' })
  })
})
