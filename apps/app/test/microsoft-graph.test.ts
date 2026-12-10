import {
  MicrosoftGraphProvider,
  type OutboundMessage,
  type Provider,
  ProviderRouter,
  SendError,
} from '@mailysend/providers'
import { afterEach, describe, expect, it, vi } from 'vitest'

let sequence = 0

function setup(overrides: Partial<ConstructorParameters<typeof MicrosoftGraphProvider>[0]> = {}) {
  const workspaceId = `ws_graph_test_${++sequence}`
  const config = {
    workspaceId,
    tenantId: 'tenant-test',
    clientId: 'client-test',
    clientSecret: 'secret-test',
    authorizedSenders: ['Sender@acme.test'],
    authorityBaseUrl: 'https://login.test',
    graphBaseUrl: 'https://graph.test/v1.0',
    ...overrides,
  }
  const message = (more: Partial<OutboundMessage> = {}): OutboundMessage => ({
    emailId: `email_graph_test_${++sequence}`,
    workspaceId,
    from: { address: 'sender@acme.test', name: 'Studytomy', domain: 'acme.test' },
    to: [{ address: 'recipient@example.test', domain: 'example.test' }],
    subject: 'A Graph test',
    text: 'Hello from Studytomy Portal.',
    ...more,
  })
  return { config, message, provider: new MicrosoftGraphProvider(config) }
}

function graphFetch(
  graph: (url: string, init?: RequestInit) => Response | Promise<Response> = () =>
    new Response(null, { status: 202 }),
) {
  const fetchMock = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const url = String(input)
    if (url.startsWith('https://login.test/')) {
      return new Response(JSON.stringify({ access_token: 'test-access-token', expires_in: 3600 }), {
        status: 200,
        headers: { 'content-type': 'application/json' },
      })
    }
    return graph(url, init)
  })
  vi.stubGlobal('fetch', fetchMock)
  return fetchMock
}

afterEach(() => {
  vi.unstubAllGlobals()
  vi.useRealTimers()
})

describe('Microsoft Graph transport', () => {
  it('uses tenant client credentials and /users/{mailbox}/sendMail; 202 has no provider id', async () => {
    const { provider, message } = setup()
    const fetchMock = graphFetch()

    const result = await provider.send(message())

    const calls = fetchMock.mock.calls
    const tokenCall = calls.find(([url]) => String(url).startsWith('https://login.test/'))
    const sendCall = calls.find(([url]) => String(url).startsWith('https://graph.test/'))
    expect(String(tokenCall?.[0])).toBe('https://login.test/tenant-test/oauth2/v2.0/token')
    const tokenForm = new URLSearchParams(String(tokenCall?.[1]?.body))
    expect(tokenForm.get('grant_type')).toBe('client_credentials')
    expect(tokenForm.get('scope')).toBe('https://graph.microsoft.com/.default')
    expect(String(sendCall?.[0])).toBe('https://graph.test/v1.0/users/sender%40acme.test/sendMail')
    expect(new Headers(sendCall?.[1]?.headers).get('authorization')).toBe(
      'Bearer test-access-token',
    )
    const payload = JSON.parse(String(sendCall?.[1]?.body)) as {
      message: { toRecipients: { emailAddress: { address: string } }[] }
      saveToSentItems: boolean
    }
    expect(payload.message.toRecipients[0]?.emailAddress.address).toBe('recipient@example.test')
    expect(payload.saveToSentItems).toBe(true)
    expect(result).toMatchObject({ provider: 'microsoft_graph', providerMessageId: null })
    expect(result.acceptedAt).toBeTruthy()
    expect(provider.reportsEvents).toBe(false)
  })

  it('submits CC, BCC, Reply-To, Unicode content, inline and file attachments, and X headers', async () => {
    const { provider, message } = setup()
    let body = ''
    graphFetch((_url, init) => {
      body = String(init?.body)
      return new Response(null, { status: 202 })
    })

    await provider.send(
      message({
        subject: '請求書のご案内',
        cc: [{ address: 'copy@example.test', domain: 'example.test' }],
        bcc: [{ address: 'audit@example.test', domain: 'example.test' }],
        replyTo: [{ address: 'support@acme.test', domain: 'acme.test' }],
        headers: { 'X-Receipt-Id': 'receipt-17' },
        attachments: [
          {
            filename: 'logo.png',
            contentType: 'image/png',
            content: new Uint8Array([1, 2, 3]),
            contentId: 'logo',
          },
          {
            filename: 'receipt.txt',
            contentType: 'text/plain',
            content: new Uint8Array([4, 5]),
          },
        ],
      }),
    )

    const payload = JSON.parse(body) as {
      message: {
        subject: string
        ccRecipients: unknown[]
        bccRecipients: unknown[]
        replyTo: unknown[]
        internetMessageHeaders: { name: string; value: string }[]
        attachments: {
          name: string
          contentBytes: string
          isInline?: boolean
          contentId?: string
        }[]
      }
    }
    expect(payload.message.subject).toBe('請求書のご案内')
    expect(payload.message.ccRecipients).toHaveLength(1)
    expect(payload.message.bccRecipients).toHaveLength(1)
    expect(payload.message.replyTo).toHaveLength(1)
    expect(payload.message.internetMessageHeaders).toContainEqual({
      name: 'X-Receipt-Id',
      value: 'receipt-17',
    })
    expect(payload.message.internetMessageHeaders).toContainEqual({
      name: 'X-Studytomy-Id',
      value: expect.any(String),
    })
    expect(payload.message.attachments).toEqual([
      expect.objectContaining({
        name: 'logo.png',
        contentBytes: 'AQID',
        isInline: true,
        contentId: 'logo',
      }),
      expect.objectContaining({ name: 'receipt.txt', contentBytes: 'BAU=' }),
    ])
  })

  it('uses MIME for multipart bodies and does not add its own DKIM or return-path headers', async () => {
    const { provider, message } = setup()
    let raw = ''
    graphFetch((_url, init) => {
      const encoded = String(init?.body)
      raw = new TextDecoder().decode(Uint8Array.from(atob(encoded), (char) => char.charCodeAt(0)))
      return new Response(null, { status: 202 })
    })

    await provider.send(
      message({
        html: '<p>HTML body</p>',
        text: 'Plain body',
        bcc: [{ address: 'audit@example.test', domain: 'example.test' }],
        dkim: { domain: 'acme.test', selector: 'ms1', privateKey: 'not-used' },
        returnPath: 'bounce.acme.test',
      }),
    )

    expect(raw).toContain('Bcc: audit@example.test')
    expect(raw).toContain('HTML body')
    expect(raw).toContain('Plain body')
    expect(raw).not.toMatch(/^DKIM-Signature:/im)
    expect(raw).not.toMatch(/^Return-Path:/im)
    expect(raw).toContain('X-Studytomy-Id:')
  })

  it('rejects unlisted mailboxes and expired or oversized messages before calling Graph', async () => {
    const { provider, message } = setup()
    const fetchMock = graphFetch()
    const unauthorized = await provider
      .send(message({ from: { address: 'other@acme.test', domain: 'acme.test' } }))
      .catch((error: unknown) => error)
    const expired = await provider
      .send(message({ expiresAt: new Date(Date.now() - 1).toISOString() }))
      .catch((error: unknown) => error)
    const oversized = await provider
      .send(
        message({
          attachments: [
            {
              filename: 'large.bin',
              contentType: 'application/octet-stream',
              content: new Uint8Array(3 * 1024 * 1024),
            },
          ],
        }),
      )
      .catch((error: unknown) => error)

    expect(unauthorized).toBeInstanceOf(SendError)
    expect((unauthorized as SendError).kind).toBe('permanent')
    expect(expired).toBeInstanceOf(SendError)
    expect((expired as SendError).message).toContain('expired')
    expect(oversized).toBeInstanceOf(SendError)
    expect((oversized as SendError).message).toContain('smaller than 3 MiB')
    expect(fetchMock).not.toHaveBeenCalled()
  })

  it('clears a confirmed 401 and retries authentication at most once', async () => {
    const outcomes: string[] = []
    let sends = 0
    const { config, message } = setup({
      onConfirmedRejection: async () => outcomes.push('cleared'),
      onRequestOutcome: async (_id, _workspace, outcome) => outcomes.push(outcome),
    })
    const provider = new MicrosoftGraphProvider(config)
    const fetchMock = graphFetch(() => {
      sends++
      return sends === 1
        ? new Response(JSON.stringify({ error: { code: 'InvalidAuthenticationToken' } }), {
            status: 401,
          })
        : new Response(null, { status: 202 })
    })

    const result = await provider.send(message())

    expect(result.providerMessageId).toBeNull()
    expect(sends).toBe(2)
    expect(
      fetchMock.mock.calls.filter(([url]) => String(url).startsWith('https://login.test/')),
    ).toHaveLength(2)
    expect(outcomes).toEqual(['rejected', 'cleared', 'accepted'])
  })

  it('honors Retry-After on 429 and leaves 5xx outcomes unknown without failover', async () => {
    const throttled = setup()
    graphFetch(
      () =>
        new Response(JSON.stringify({ error: { code: 'TooManyRequests' } }), {
          status: 429,
          headers: { 'retry-after': '23' },
        }),
    )
    const throttleError = await throttled.provider
      .send(throttled.message())
      .catch((error: unknown) => error)
    expect(throttleError).toBeInstanceOf(SendError)
    expect((throttleError as SendError).kind).toBe('throttled')
    expect((throttleError as SendError).retryAfterSeconds).toBe(23)

    const ambiguous = setup()
    let graphSends = 0
    const fetchMock = graphFetch(() => {
      graphSends++
      return new Response('server error', { status: 503 })
    })
    const failoverSend = vi.fn(async () => ({
      provider: 'resend' as const,
      providerMessageId: 'should-not-send',
      acceptedAt: new Date().toISOString(),
    }))
    const fallback = {
      name: 'resend',
      limits: ambiguous.provider.limits,
      reportsEvents: true,
      send: failoverSend,
      dnsRecords: () => [],
    } as Provider
    const router = new ProviderRouter([
      { provider: ambiguous.provider, priority: 0, weight: 100, enabled: true },
      { provider: fallback, priority: 1, weight: 100, enabled: true },
    ])
    const unknown = await router.send(ambiguous.message()).catch((error: unknown) => error)

    expect(unknown).toBeInstanceOf(SendError)
    expect((unknown as SendError).kind).toBe('unknown')
    expect((unknown as SendError).canFailover).toBe(false)
    expect(graphSends).toBe(1)
    expect(failoverSend).not.toHaveBeenCalled()
    expect(fetchMock).toHaveBeenCalledTimes(2) // one token request and one sendMail request
  })

  it('caches tokens per workspace and rotates them when the secret changes', async () => {
    const first = setup()
    let tokens = 0
    const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
      if (String(input).startsWith('https://login.test/')) {
        tokens++
        return new Response(JSON.stringify({ access_token: `token-${tokens}`, expires_in: 3600 }), {
          status: 200,
        })
      }
      return new Response(null, { status: 202 })
    })
    vi.stubGlobal('fetch', fetchMock)

    await first.provider.send(first.message())
    await first.provider.send(first.message())
    await new MicrosoftGraphProvider({ ...first.config, clientSecret: 'rotated-secret' }).send(
      first.message(),
    )
    await new MicrosoftGraphProvider({
      ...first.config,
      workspaceId: `${first.config.workspaceId}-other`,
    }).send(first.message())

    expect(tokens).toBe(3)
  })

  it('refreshes a token shortly before it expires', async () => {
    vi.useFakeTimers({ now: new Date('2026-12-11T00:00:00.000Z') })
    const { provider, message } = setup()
    let tokens = 0
    const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
      if (String(input).startsWith('https://login.test/')) {
        tokens++
        return new Response(
          JSON.stringify({ access_token: `short-token-${tokens}`, expires_in: 120 }),
          {
            status: 200,
          },
        )
      }
      return new Response(null, { status: 202 })
    })
    vi.stubGlobal('fetch', fetchMock)

    await provider.send(message())
    await vi.advanceTimersByTimeAsync(61_000)
    await provider.send(message())

    expect(tokens).toBe(2)
  })

  it('coalesces concurrent access-token refreshes', async () => {
    const { provider, message } = setup()
    let finishToken!: () => void
    const tokenGate = new Promise<void>((resolve) => {
      finishToken = resolve
    })
    let tokens = 0
    const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
      if (String(input).startsWith('https://login.test/')) {
        tokens++
        await tokenGate
        return new Response(JSON.stringify({ access_token: 'shared-token', expires_in: 3600 }), {
          status: 200,
        })
      }
      return new Response(null, { status: 202 })
    })
    vi.stubGlobal('fetch', fetchMock)

    const first = provider.send(message())
    const second = provider.send(message())
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(tokens).toBe(1)
    finishToken()
    await Promise.all([first, second])
  })
})
