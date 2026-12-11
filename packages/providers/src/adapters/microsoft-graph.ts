import { base64, buildMime } from '../mime.ts'
import type {
  DnsRequirement,
  IdentityState,
  OutboundMessage,
  Provider,
  ProviderLimits,
  SendResult,
} from '../types.ts'
import { SendError } from '../types.ts'

export interface GraphGovernorLimits {
  maxMessagesPerMinute: number
  maxRecipientsPerMessage: number
  maxRecipientsPerDay: number
  maxConcurrentRequests: number
}

/**
 * Microsoft Graph's application sendMail transport.
 *
 * It uses tenant-scoped client credentials and the mailbox in `From` as the
 * `/users/{id}/sendMail` resource. The workspace mailbox allowlist is checked
 * here as the final gate, even when the request was checked before it entered
 * the queue.
 */

const MAX_ATTACHMENT_BYTES = 3 * 1024 * 1024 - 1
const MAX_REQUEST_BYTES = 4 * 1024 * 1024
const TOKEN_SAFETY_MS = 60_000
const REQUEST_TIMEOUT_MS = 30_000

export const MICROSOFT_GRAPH_LIMITS: ProviderLimits = {
  maxRecipients: 500,
  maxMessageBytes: MAX_REQUEST_BYTES,
  maxAttachmentBytes: MAX_ATTACHMENT_BYTES,
  maxSubjectChars: 255,
  maxHeaderBytes: 16 * 1024,
  dailyQuota: 10_000,
}

export interface MicrosoftGraphProviderConfig {
  workspaceId: string
  tenantId: string
  clientId: string
  clientSecret: string
  authorizedSenders: string[]
  tenantMailboxes?: boolean
  maxRecipientsPerMessage?: number
  maxMessagesPerMinute?: number
  maxRecipientsPerDay?: number
  maxConcurrentRequests?: number
  graphBaseUrl?: string
  authorityBaseUrl?: string
  requestTimeoutMs?: number
  /** Persisted immediately before a Graph sendMail submission starts. */
  onBeforeSubmit?: (
    emailId: string,
    workspaceId: string,
    mailbox: string,
    recipients: number,
  ) => Promise<void>
  /** Clear the marker only after Graph confirms it did not accept the request. */
  onConfirmedRejection?: (emailId: string, workspaceId: string) => Promise<void>
  /** Release concurrency and charge accepted/unknown requests to tenant quotas. */
  onRequestOutcome?: (
    emailId: string,
    workspaceId: string,
    outcome: 'accepted' | 'rejected' | 'unknown',
  ) => Promise<void>
}

interface CachedToken {
  accessToken: string
  expiresAt: number
  secretFingerprint: string
}

interface TokenResponse {
  access_token?: unknown
  expires_in?: unknown
  error?: unknown
}

const tokenCache = new Map<string, CachedToken>()
const tokenInflight = new Map<string, Promise<CachedToken>>()

const normalizeMailbox = (value: string) => value.trim().toLowerCase()

const recipients = (addresses: OutboundMessage['to']) =>
  addresses.map((entry) => ({
    emailAddress: {
      address: entry.address,
      ...(entry.name ? { name: entry.name } : {}),
    },
  }))

function retryAfterSeconds(response: Response): number | undefined {
  const value = response.headers.get('retry-after')
  if (!value) return undefined
  const seconds = Number(value)
  if (Number.isFinite(seconds) && seconds >= 0) return Math.ceil(seconds)
  const at = Date.parse(value)
  return Number.isFinite(at) ? Math.max(0, Math.ceil((at - Date.now()) / 1000)) : undefined
}

async function responseCode(response: Response): Promise<string | undefined> {
  try {
    const body = (await response.clone().json()) as { error?: { code?: unknown } }
    return typeof body.error?.code === 'string' ? body.error.code.slice(0, 120) : undefined
  } catch {
    return undefined
  }
}

function headerError(message: OutboundMessage): string | null {
  for (const [name, value] of Object.entries(message.headers ?? {})) {
    if (!/^x-[!#$%&'*+.^_`|~0-9a-z-]+$/i.test(name)) {
      return 'Microsoft Graph supports custom internet headers with an X- prefix only.'
    }
    if (/[\r\n]/.test(value)) return 'Custom header values cannot contain line breaks.'
  }
  return null
}

export class MicrosoftGraphProvider implements Provider {
  readonly name = 'microsoft_graph' as const
  readonly limits: ProviderLimits
  readonly rateLimits: GraphGovernorLimits
  readonly tenantId: string
  /** Graph sendMail accepts mail; it does not report delivery events. */
  readonly reportsEvents = false

  #config: MicrosoftGraphProviderConfig

  constructor(config: MicrosoftGraphProviderConfig) {
    this.#config = {
      ...config,
      tenantId: config.tenantId.trim(),
      clientId: config.clientId.trim(),
      authorizedSenders: config.authorizedSenders.map(normalizeMailbox).filter(Boolean),
    }
    this.tenantId = this.#config.tenantId
    const configuredMax = config.maxRecipientsPerMessage ?? 50
    this.limits = {
      ...MICROSOFT_GRAPH_LIMITS,
      maxRecipients: Math.max(1, Math.min(500, Math.floor(configuredMax))),
    }
    this.rateLimits = {
      maxMessagesPerMinute: Math.max(
        1,
        Math.min(30, Math.floor(config.maxMessagesPerMinute ?? 10)),
      ),
      maxRecipientsPerMessage: this.limits.maxRecipients,
      maxRecipientsPerDay: Math.max(
        1,
        Math.min(10_000, Math.floor(config.maxRecipientsPerDay ?? 5_000)),
      ),
      maxConcurrentRequests: Math.max(
        1,
        Math.min(20, Math.floor(config.maxConcurrentRequests ?? 2)),
      ),
    }
  }

  authorizeSender(address: string): boolean {
    const mailbox = normalizeMailbox(address)
    return this.usesTenantMailboxScope
      ? /^[^\s@]+@[^\s@]+$/.test(mailbox)
      : this.#config.authorizedSenders.includes(mailbox)
  }

  get usesTenantMailboxScope(): boolean {
    return this.#config.tenantMailboxes === true
  }

  get authorizedSenders(): readonly string[] {
    return [...this.#config.authorizedSenders]
  }

  async listTenantDomains() {
    const base = (this.#config.graphBaseUrl ?? 'https://graph.microsoft.com/v1.0').replace(
      /\/$/,
      '',
    )
    const endpoint = new URL(`${base}/domains`)
    endpoint.searchParams.set('$select', 'id,isVerified,isDefault,isInitial')
    const token = await this.#accessToken()
    const domains = new Map<
      string,
      { name: string; verified: boolean; default: boolean; initial: boolean }
    >()
    const visited = new Set<string>()
    let next: URL | null = endpoint
    while (next) {
      if (
        next.origin !== endpoint.origin ||
        next.pathname !== endpoint.pathname ||
        next.username ||
        next.password ||
        visited.has(next.href)
      ) {
        throw new Error('Microsoft Graph returned an invalid domain pagination link.')
      }
      visited.add(next.href)
      const response = await fetch(next, {
        headers: { authorization: `Bearer ${token.accessToken}` },
        redirect: 'error',
        signal: AbortSignal.timeout(this.#config.requestTimeoutMs ?? REQUEST_TIMEOUT_MS),
      })
      if (response.status === 401) this.#invalidateToken(token.accessToken)
      if (response.status === 403) return { status: 'permission_required' as const, domains: [] }
      if (!response.ok) throw new Error(`Microsoft Graph returned HTTP ${response.status}.`)
      const page = (await response.json()) as {
        value: { id: string; isVerified: boolean; isDefault: boolean; isInitial: boolean }[]
        '@odata.nextLink'?: string
      }
      for (const domain of page.value) {
        const name = domain.id.toLowerCase()
        domains.set(name, {
          name,
          verified: domain.isVerified === true,
          default: domain.isDefault === true,
          initial: domain.isInitial === true,
        })
      }
      next = page['@odata.nextLink'] ? new URL(page['@odata.nextLink']) : null
    }
    return { status: 'ready' as const, domains: [...domains.values()] }
  }

  async send(message: OutboundMessage): Promise<SendResult> {
    if (message.expiresAt && Date.parse(message.expiresAt) <= Date.now()) {
      throw new SendError(
        'permanent',
        this.name,
        'This message expired before Microsoft Graph submission.',
      )
    }
    const from = normalizeMailbox(message.from.address)
    if (!this.authorizeSender(from)) {
      throw new SendError(
        'permanent',
        this.name,
        'The sender mailbox is not in this workspace’s Microsoft Graph allowlist.',
      )
    }

    const allRecipients = [...message.to, ...(message.cc ?? []), ...(message.bcc ?? [])]
    if (allRecipients.length === 0) {
      throw new SendError('permanent', this.name, 'At least one recipient is required.')
    }
    if (allRecipients.length > this.limits.maxRecipients) {
      throw new SendError(
        'permanent',
        this.name,
        `This mailbox is configured for at most ${this.limits.maxRecipients} recipients per message.`,
      )
    }
    if (!message.subject || message.subject.length > this.limits.maxSubjectChars) {
      throw new SendError(
        'permanent',
        this.name,
        `Microsoft Graph subjects must be between 1 and ${this.limits.maxSubjectChars} characters.`,
      )
    }
    if (!message.html && !message.text) {
      throw new SendError('permanent', this.name, 'The message has no HTML or plain-text body.')
    }
    if (message.attachments?.some((item) => /[\r\n]/.test(item.filename))) {
      throw new SendError('permanent', this.name, 'Attachment names cannot contain line breaks.')
    }
    if (
      message.attachments?.some((item) => item.content.byteLength > this.limits.maxAttachmentBytes)
    ) {
      throw new SendError(
        'permanent',
        this.name,
        'Microsoft Graph direct-send attachments must each be smaller than 3 MiB.',
      )
    }
    const invalidHeader = headerError(message)
    if (invalidHeader) throw new SendError('permanent', this.name, invalidHeader)

    const mime = Boolean(message.html && message.text)
    const payload = mime ? this.#mimePayload(message) : this.#jsonPayload(message)
    const size = new TextEncoder().encode(payload.body).byteLength
    if (size > this.limits.maxMessageBytes) {
      throw new SendError(
        'permanent',
        this.name,
        `The encoded Graph request is ${(size / 1048576).toFixed(2)} MiB; the direct-send limit is 4 MiB.`,
      )
    }

    let token = await this.#accessToken()
    let response = await this.#submit(message, token.accessToken, payload)
    if (response.status === 401) {
      this.#invalidateToken(token.accessToken)
      await this.#clearConfirmedRejection(message)
      token = await this.#accessToken()
      response = await this.#submit(message, token.accessToken, payload)
    }

    if (response.status === 202) {
      return {
        providerMessageId: null,
        provider: this.name,
        acceptedAt: new Date().toISOString(),
      }
    }

    const code = await responseCode(response)
    if (
      response.status === 401 ||
      response.status === 403 ||
      response.status === 400 ||
      response.status === 429
    ) {
      await this.#clearConfirmedRejection(message)
    }

    if (response.status === 400) {
      throw new SendError(
        'permanent',
        this.name,
        `Microsoft Graph rejected the message (HTTP 400${code ? `, ${code}` : ''}).`,
        { providerCode: code },
      )
    }
    if (response.status === 401 || response.status === 403) {
      throw new SendError(
        'auth',
        this.name,
        `Microsoft Graph authorization failed (HTTP ${response.status}${code ? `, ${code}` : ''}).`,
        { providerCode: code },
      )
    }
    if (response.status === 429) {
      throw new SendError(
        'throttled',
        this.name,
        'Microsoft Graph throttled this mailbox; retry after the indicated delay.',
        { retryAfterSeconds: retryAfterSeconds(response), providerCode: code },
      )
    }

    // A server error or interrupted response may happen after Exchange accepted
    // the request. Stop here and keep the durable submission marker for review.
    throw new SendError(
      'unknown',
      this.name,
      `Microsoft Graph returned an ambiguous outcome (HTTP ${response.status}${code ? `, ${code}` : ''}). The message was not submitted again.`,
      { providerCode: code },
    )
  }

  async verify(): Promise<{ status: 'ok' | 'unknown' | 'failed'; detail?: string }> {
    if (!this.usesTenantMailboxScope && this.#config.authorizedSenders.length === 0) {
      return { status: 'failed', detail: 'Add at least one authorized sender mailbox first.' }
    }
    try {
      await this.#accessToken()
      return {
        status: 'ok',
        detail:
          'Microsoft Entra authentication succeeded. This does not confirm Exchange mailbox send authorization; use Send test email to check that.',
      }
    } catch (error) {
      return {
        status: 'failed',
        detail:
          error instanceof SendError ? error.message : 'Microsoft Entra authentication failed.',
      }
    }
  }

  dnsRecords(_domain: string, _opts: { selector: string; returnPath: string }): DnsRequirement[] {
    // Microsoft 365 issues DKIM CNAME targets per tenant/domain. Do not invent
    // those values or add a Cloudflare Email Routing MX record here.
    return []
  }

  readonly identity = {
    ensure: async (_domain: string): Promise<IdentityState> => ({
      status: 'unknown',
      records: [],
      detail:
        'Microsoft 365 manages SPF and DKIM for this sender domain. Configure the tenant-issued DKIM CNAME targets and SPF/DMARC in your DNS zone; this integration does not change MX records.',
      external: {
        url: 'https://learn.microsoft.com/microsoft-365/admin/setup/add-domain',
        label: 'Configure the domain in Microsoft 365',
      },
    }),
    status: async (domain: string): Promise<IdentityState> => this.identity.ensure(domain),
  }

  async #submit(
    message: OutboundMessage,
    accessToken: string,
    payload: { contentType: string; body: string },
  ): Promise<Response> {
    if (message.expiresAt && Date.parse(message.expiresAt) <= Date.now()) {
      throw new SendError(
        'permanent',
        this.name,
        'This message expired before Microsoft Graph submission.',
      )
    }
    await this.#beforeSubmit(message)
    if (message.expiresAt && Date.parse(message.expiresAt) <= Date.now()) {
      await this.#clearConfirmedRejection(message)
      await this.#requestOutcome(message, 'rejected')
      throw new SendError(
        'permanent',
        this.name,
        'This message expired before Microsoft Graph submission.',
      )
    }
    const base = (this.#config.graphBaseUrl ?? 'https://graph.microsoft.com/v1.0').replace(
      /\/$/,
      '',
    )
    const url = `${base}/users/${encodeURIComponent(message.from.address)}/sendMail`
    let response: Response
    try {
      response = await fetch(url, {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': payload.contentType,
        },
        body: payload.body,
        signal: AbortSignal.timeout(this.#config.requestTimeoutMs ?? REQUEST_TIMEOUT_MS),
      })
    } catch {
      await this.#requestOutcome(message, 'unknown').catch(() => {})
      // Fetch cannot tell us whether the server accepted the POST before the
      // connection broke, so never include the error text or retry automatically.
      throw new SendError(
        'unknown',
        this.name,
        'The Microsoft Graph connection ended without a response. The send outcome is unknown and will not be retried automatically.',
      )
    }
    const outcome =
      response.status === 202
        ? 'accepted'
        : response.status === 400 ||
            response.status === 401 ||
            response.status === 403 ||
            response.status === 429
          ? 'rejected'
          : 'unknown'
    await this.#requestOutcome(message, outcome)
    return response
  }

  #jsonPayload(message: OutboundMessage): { contentType: string; body: string } {
    const customHeaders = Object.entries(message.headers ?? {}).map(([name, value]) => ({
      name,
      value,
    }))
    customHeaders.push({ name: 'X-Studytomy-Id', value: message.emailId })
    const graphMessage = {
      subject: message.subject,
      body: {
        contentType: message.html ? 'HTML' : 'Text',
        content: message.html ?? message.text ?? '',
      },
      from: {
        emailAddress: {
          address: message.from.address,
          ...(message.from.name ? { name: message.from.name } : {}),
        },
      },
      toRecipients: recipients(message.to),
      ...(message.cc?.length ? { ccRecipients: recipients(message.cc) } : {}),
      ...(message.bcc?.length ? { bccRecipients: recipients(message.bcc) } : {}),
      ...(message.replyTo?.length ? { replyTo: recipients(message.replyTo) } : {}),
      ...(customHeaders.length ? { internetMessageHeaders: customHeaders } : {}),
      ...(message.attachments?.length
        ? {
            attachments: message.attachments.map((attachment) => ({
              '@odata.type': '#microsoft.graph.fileAttachment',
              name: attachment.filename,
              contentType: attachment.contentType,
              contentBytes: base64(attachment.content),
              ...(attachment.contentId ? { isInline: true, contentId: attachment.contentId } : {}),
            })),
          }
        : {}),
    }
    return {
      contentType: 'application/json',
      body: JSON.stringify({ message: graphMessage, saveToSentItems: true }),
    }
  }

  #mimePayload(message: OutboundMessage): { contentType: string; body: string } {
    const raw = buildMime(
      {
        ...message,
        // Graph validates the mailbox through the URL and the authorized
        // Exchange scope. This MIME header preserves the sender's display name.
        dkim: undefined,
        returnPath: undefined,
        headers: { ...(message.headers ?? {}), 'X-Studytomy-Id': message.emailId },
      },
      { includeBcc: true },
    )
    return { contentType: 'text/plain', body: base64(new TextEncoder().encode(raw)) }
  }

  async #beforeSubmit(message: OutboundMessage): Promise<void> {
    try {
      const count = message.to.length + (message.cc?.length ?? 0) + (message.bcc?.length ?? 0)
      await this.#config.onBeforeSubmit?.(
        message.emailId,
        message.workspaceId,
        message.from.address,
        count,
      )
    } catch (error) {
      if (error instanceof SendError) throw error
      // Fail before the network call if the durable marker cannot be written.
      throw new SendError(
        'transient',
        this.name,
        'Could not persist the Microsoft Graph submission marker; no Graph request was sent.',
      )
    }
  }

  async #clearConfirmedRejection(message: OutboundMessage): Promise<void> {
    try {
      await this.#config.onConfirmedRejection?.(message.emailId, message.workspaceId)
    } catch {
      // The provider response was definitive, but without clearing the marker a
      // later worker cannot safely know that. Keep the no-duplicate guarantee.
      throw new SendError(
        'unknown',
        this.name,
        'Microsoft Graph rejected the request, but its durable submission marker could not be cleared. Automatic retry is disabled.',
      )
    }
  }

  async #requestOutcome(
    message: OutboundMessage,
    outcome: 'accepted' | 'rejected' | 'unknown',
  ): Promise<void> {
    try {
      await this.#config.onRequestOutcome?.(message.emailId, message.workspaceId, outcome)
    } catch {
      // The transport response remains authoritative. A failed quota write is
      // logged and the durable submission marker still prevents another POST.
      console.warn('[microsoft_graph] could not finalize tenant governor reservation')
      if (outcome === 'accepted') {
        throw new SendError(
          'unknown',
          this.name,
          'Microsoft Graph accepted the request, but the durable outcome could not be recorded. It will not be submitted again.',
        )
      }
    }
  }

  async #accessToken(): Promise<CachedToken> {
    const fingerprint = await this.#secretFingerprint()
    const cacheKey = `${this.#config.workspaceId}\u0000${this.#config.tenantId}\u0000${this.#config.clientId}`
    const cached = tokenCache.get(cacheKey)
    if (cached && cached.secretFingerprint === fingerprint && cached.expiresAt > Date.now()) {
      return cached
    }

    const inflightKey = `${cacheKey}\u0000${fingerprint}`
    const inFlight = tokenInflight.get(inflightKey)
    if (inFlight) return inFlight

    const request = this.#requestToken(fingerprint)
    tokenInflight.set(inflightKey, request)
    try {
      const token = await request
      tokenCache.set(cacheKey, token)
      return token
    } finally {
      tokenInflight.delete(inflightKey)
    }
  }

  async #requestToken(secretFingerprint: string): Promise<CachedToken> {
    const base = (this.#config.authorityBaseUrl ?? 'https://login.microsoftonline.com').replace(
      /\/$/,
      '',
    )
    const url = `${base}/${encodeURIComponent(this.#config.tenantId)}/oauth2/v2.0/token`
    let response: Response
    try {
      response = await fetch(url, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          client_id: this.#config.clientId,
          client_secret: this.#config.clientSecret,
          scope: 'https://graph.microsoft.com/.default',
          grant_type: 'client_credentials',
        }),
        signal: AbortSignal.timeout(this.#config.requestTimeoutMs ?? REQUEST_TIMEOUT_MS),
      })
    } catch {
      throw new SendError(
        'transient',
        this.name,
        'Could not reach Microsoft Entra ID to obtain an access token.',
      )
    }

    let body: TokenResponse = {}
    try {
      body = (await response.json()) as TokenResponse
    } catch {
      /* A malformed token response is handled as an authentication failure. */
    }
    if (!response.ok || typeof body.access_token !== 'string') {
      const oauthCode = typeof body.error === 'string' ? body.error.slice(0, 100) : undefined
      if (response.status === 429) {
        throw new SendError(
          'throttled',
          this.name,
          'Microsoft Entra ID throttled token requests.',
          {
            retryAfterSeconds: retryAfterSeconds(response),
            providerCode: oauthCode,
          },
        )
      }
      if (response.status >= 500) {
        throw new SendError(
          'transient',
          this.name,
          `Microsoft Entra ID returned HTTP ${response.status} while acquiring a token.`,
          { providerCode: oauthCode },
        )
      }
      throw new SendError(
        'auth',
        this.name,
        `Microsoft Entra ID rejected the client-credentials request${oauthCode ? ` (${oauthCode})` : ''}.`,
        { providerCode: oauthCode },
      )
    }

    const lifetimeSeconds =
      typeof body.expires_in === 'number' && Number.isFinite(body.expires_in)
        ? Math.max(1, body.expires_in)
        : 3600
    const safeLifetime = Math.max(1_000, lifetimeSeconds * 1000 - TOKEN_SAFETY_MS)
    return {
      accessToken: body.access_token,
      expiresAt: Date.now() + safeLifetime,
      secretFingerprint,
    }
  }

  async #secretFingerprint(): Promise<string> {
    const digest = await crypto.subtle.digest(
      'SHA-256',
      new TextEncoder().encode(this.#config.clientSecret),
    )
    return base64(new Uint8Array(digest))
  }

  #invalidateToken(token: string): void {
    const cacheKey = `${this.#config.workspaceId}\u0000${this.#config.tenantId}\u0000${this.#config.clientId}`
    if (tokenCache.get(cacheKey)?.accessToken === token) tokenCache.delete(cacheKey)
  }
}
