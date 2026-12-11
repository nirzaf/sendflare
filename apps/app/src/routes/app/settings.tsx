import {
  Button,
  Callout,
  Input,
  Label,
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
  Slider,
  Switch,
  Tabs,
  TabsContent,
  TabsList,
  TabsTrigger,
  Textarea,
  toast,
} from '@mailysend/ui'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { createFileRoute, Link, useNavigate } from '@tanstack/react-router'
import type { ReactNode } from 'react'
import { useId, useRef, useState } from 'react'
import { ConfirmDialog } from '~/components/app/confirm-dialog.tsx'
import { CopyValue } from '~/components/app/copy-value.tsx'
import { dateTime } from '~/components/app/format.ts'
import { PageHeader, PageSection } from '~/components/app/page.tsx'
import { useApi, useAppScope, useEnvironment } from '~/components/app/scope.tsx'
import { microsoftLinkNotices, SecurityPanel } from '~/components/app/security-panel.tsx'
import { DetailSkeleton, ErrorState } from '~/components/app/states.tsx'
import type {
  ProviderCatalogRecord,
  ProviderConfigRecord,
  ProviderSendTestRecord,
  ProviderTestRecord,
  WorkspaceSettingsRecord,
} from '~/lib/api-client.ts'
import { qk } from '~/lib/query.ts'
import { appHead } from '~/seo'

/**
 * Settings is one route with tabs rather than four nested routes, because the
 * draft state is shared — the provider you picked and the retention you dragged
 * are the same unsaved form — but the section still belongs in the URL so
 * "look at the retention setting" is a link and not an instruction.
 */

const SECTIONS = ['workspace', 'sending', 'provider', 'retention', 'security', 'danger'] as const
type Section = (typeof SECTIONS)[number]

const isSection = (value: unknown): value is Section =>
  typeof value === 'string' && (SECTIONS as readonly string[]).includes(value)

export const Route = createFileRoute('/app/settings')({
  head: () => appHead('Settings'),
  validateSearch: (
    search: Record<string, unknown>,
  ): { section: Section; microsoft?: keyof typeof microsoftLinkNotices } => ({
    section: isSection(search.section) ? search.section : 'workspace',
    microsoft:
      typeof search.microsoft === 'string' && Object.hasOwn(microsoftLinkNotices, search.microsoft)
        ? (search.microsoft as keyof typeof microsoftLinkNotices)
        : undefined,
  }),
  component: Settings,
})

type Provider = WorkspaceSettingsRecord['provider']

const PROVIDERS: { value: Provider; label: string; cost: string }[] = [
  {
    value: 'cloudflare',
    label: 'Cloudflare Email Routing',
    cost: 'Free, and it is already in your account — but it is send-only through a Worker binding, so there is no separate SMTP surface and no provider dashboard to check when a message stalls.',
  },
  {
    value: 'ses',
    label: 'Amazon SES',
    cost: 'Cheapest at volume, but it needs its own verified identity in your AWS account and starts in its own sandbox: until AWS lifts it you can only send to addresses you have verified.',
  },
  {
    value: 'resend',
    label: 'Resend',
    cost: 'A pass-through. Setup is the shortest of the four, and in exchange your deliverability rides on their shared reputation and their IP pools rather than yours.',
  },
  {
    value: 'smtp',
    label: 'SMTP',
    cost: 'Anything else with a hostname and credentials. It always works, and it gives up per-message provider telemetry — bounces arrive as SMTP codes, not as structured events.',
  },
  {
    value: 'microsoft_graph',
    label: 'Microsoft Graph / Microsoft 365',
    cost: 'Uses an Entra application and Exchange Online mailbox authorization. A successful 202 confirms acceptance only; Graph does not report final delivery events.',
  },
]

const providerLabel = (value: Provider): string =>
  PROVIDERS.find((provider) => provider.value === value)?.label ?? value

function Settings() {
  const api = useApi()
  const environment = useEnvironment()

  const settings = useQuery({
    queryKey: qk.settings(environment),
    queryFn: () => api.getSettings(),
  })

  return (
    <>
      <PageHeader
        eyebrow="Settings"
        title="How this workspace sends"
        description="Workspace identity, sending defaults, which provider carries the mail, and how long we keep what happened."
      />

      {settings.isLoading ? (
        <DetailSkeleton />
      ) : settings.error ? (
        <ErrorState
          error={settings.error}
          subject="the workspace settings"
          onRetry={() => void settings.refetch()}
        />
      ) : settings.data ? (
        <SettingsTabs settings={settings.data} />
      ) : null}
    </>
  )
}

function SettingsTabs({ settings }: { settings: WorkspaceSettingsRecord }) {
  const { section, microsoft } = Route.useSearch()
  const navigate = useNavigate({ from: Route.fullPath })

  return (
    <Tabs
      value={section}
      onValueChange={(next) => {
        if (isSection(next)) void navigate({ search: { section: next }, replace: true })
      }}
      className="flex flex-col gap-5"
    >
      <TabsList
        className="h-auto flex-wrap justify-start rounded-tile border border-line bg-card"
        aria-label="Settings sections"
      >
        <TabsTrigger value="workspace">Workspace</TabsTrigger>
        <TabsTrigger value="sending">Sending defaults</TabsTrigger>
        <TabsTrigger value="provider">Transports</TabsTrigger>
        <TabsTrigger value="retention">Log retention</TabsTrigger>
        <TabsTrigger value="security">Access</TabsTrigger>
        <TabsTrigger value="danger">Danger zone</TabsTrigger>
      </TabsList>

      <TabsContent value="workspace">
        <WorkspacePanel settings={settings} />
      </TabsContent>
      <TabsContent value="sending">
        <SendingPanel settings={settings} />
      </TabsContent>
      <TabsContent value="provider">
        <ProviderPanel settings={settings} />
      </TabsContent>
      <TabsContent value="retention">
        <RetentionPanel settings={settings} />
      </TabsContent>
      <TabsContent value="security">
        <SecurityPanel microsoft={microsoft} />
      </TabsContent>
      <TabsContent value="danger">
        <DangerPanel />
      </TabsContent>
    </Tabs>
  )
}

/** One place that saves, so every panel gets the same toast and the same invalidation. */
const useSaveSettings = () => {
  const api = useApi()
  const environment = useEnvironment()
  const queryClient = useQueryClient()

  return useMutation({
    mutationFn: (body: Record<string, unknown>) => api.updateSettings(body),
    onSuccess: (updated) => {
      queryClient.setQueryData(qk.settings(environment), updated)
      void queryClient.invalidateQueries({ queryKey: qk.settings(environment) })
      toast.success('Settings saved.')
    },
    onError: (error: Error) => toast.error(error.message),
  })
}

const Panel = ({ children }: { children: ReactNode }) => (
  <div className="flex flex-col gap-5 rounded-tile border border-line-soft bg-card p-5">
    {children}
  </div>
)

const Field = ({
  label,
  hint,
  children,
  htmlFor,
}: {
  label: string
  hint?: ReactNode
  children: ReactNode
  htmlFor?: string
}) => (
  <div className="flex flex-col gap-2">
    {htmlFor ? (
      <Label htmlFor={htmlFor}>{label}</Label>
    ) : (
      // No control to point at — the slug and the created date are read-only,
      // and a `for` aimed at nothing is worse than a plain heading.
      <span className="text-[13.5px] font-semibold text-ink">{label}</span>
    )}
    {children}
    {hint ? <p className="m-0 max-w-[70ch] text-[13px] leading-[1.6] text-muted">{hint}</p> : null}
  </div>
)

function WorkspacePanel({ settings }: { settings: WorkspaceSettingsRecord }) {
  const { user, workspaceId } = useAppScope()
  const save = useSaveSettings()
  const [name, setName] = useState(settings.name)
  const nameId = useId()

  const workspace = user?.workspaces.find((candidate) => candidate.id === workspaceId)

  return (
    <PageSection title="Workspace" description="What this workspace is called and when it started.">
      <Panel>
        <Field
          label="Name"
          htmlFor={nameId}
          hint="Shown in the workspace switcher and on invitation emails. Changing it does not change the slug."
        >
          <Input
            id={nameId}
            value={name}
            onChange={(event) => setName(event.target.value)}
            className="max-w-[420px]"
          />
        </Field>

        <Field
          label="Slug"
          hint="Fixed at creation. It appears in API error messages and in support conversations, so it is the phrase we ask for when confirming something destructive."
        >
          {workspace ? (
            <CopyValue value={workspace.slug} label="workspace slug" truncate={false} />
          ) : (
            <p className="m-0 text-[13.5px] text-muted">
              Not loaded — the slug comes from your session, not from this screen.
            </p>
          )}
        </Field>

        <Field label="Created">
          <p className="m-0 font-mono text-[12.5px] text-muted">
            {workspace ? dateTime(workspace.created_at) : '—'}
          </p>
        </Field>

        <div>
          <Button
            size="sm"
            disabled={save.isPending || name.trim() === '' || name === settings.name}
            onClick={() => save.mutate({ name: name.trim() })}
          >
            {save.isPending ? 'Saving…' : 'Save workspace'}
          </Button>
        </div>
      </Panel>
    </PageSection>
  )
}

function SendingPanel({ settings }: { settings: WorkspaceSettingsRecord }) {
  const save = useSaveSettings()
  const [from, setFrom] = useState(settings.default_from ?? '')
  const [replyTo, setReplyTo] = useState(settings.default_reply_to ?? '')
  const [openTracking, setOpenTracking] = useState(settings.open_tracking)
  const [clickTracking, setClickTracking] = useState(settings.click_tracking)
  const fromId = useId()
  const replyId = useId()

  const dirty =
    from !== (settings.default_from ?? '') ||
    replyTo !== (settings.default_reply_to ?? '') ||
    openTracking !== settings.open_tracking ||
    clickTracking !== settings.click_tracking

  return (
    <PageSection
      title="Sending defaults"
      description="Applied when a send does not name its own. A per-message value always wins."
    >
      <Panel>
        <Field
          label="Default From"
          htmlFor={fromId}
          hint="Must be on a verified domain, or the send is rejected before it reaches a provider."
        >
          <Input
            id={fromId}
            type="email"
            value={from}
            placeholder="Acme <hello@acme.dev>"
            onChange={(event) => setFrom(event.target.value)}
            className="max-w-[420px]"
          />
        </Field>

        <DefaultSendingDomainField settings={settings} />

        <Field
          label="Default Reply-To"
          htmlFor={replyId}
          hint="Where replies land. Leave it empty and replies go back to the From address."
        >
          <Input
            id={replyId}
            type="email"
            value={replyTo}
            placeholder="support@acme.dev"
            onChange={(event) => setReplyTo(event.target.value)}
            className="max-w-[420px]"
          />
        </Field>

        <div className="flex flex-col gap-4 rounded-code border border-line bg-tint p-4">
          <div className="flex items-start justify-between gap-4">
            <div className="min-w-0">
              <Label htmlFor="open-tracking">Open tracking</Label>
              <p className="m-0 mt-1 max-w-[62ch] text-[13px] leading-[1.6] text-muted">
                Inserts a 1×1 tracking pixel into the HTML body of every message. The recipient's
                mail client fetches it from us, which is how an open is recorded — and which means
                the recipient's client can see the request, block it, or prefetch it on their
                behalf.
              </p>
            </div>
            <Switch
              id="open-tracking"
              checked={openTracking}
              onCheckedChange={setOpenTracking}
              aria-label="Open tracking"
            />
          </div>

          <div className="flex items-start justify-between gap-4">
            <div className="min-w-0">
              <Label htmlFor="click-tracking">Click tracking</Label>
              <p className="m-0 mt-1 max-w-[62ch] text-[13px] leading-[1.6] text-muted">
                Rewrites every link in the message to point at our redirector before the real
                destination. That is what produces click data, and it is visible to the recipient:
                the URL they see on hover is ours, not yours.
              </p>
            </div>
            <Switch
              id="click-tracking"
              checked={clickTracking}
              onCheckedChange={setClickTracking}
              aria-label="Click tracking"
            />
          </div>

          <p className="m-0 text-[13px] leading-[1.6] text-muted">
            Both are visible to the recipient's mail client. Neither is silent, and neither is
            required to send — so both are off until you turn them on, here or per domain.
          </p>
        </div>

        <div>
          <Button
            size="sm"
            disabled={save.isPending || !dirty}
            onClick={() =>
              save.mutate({
                default_from: from.trim() || null,
                default_reply_to: replyTo.trim() || null,
                open_tracking: openTracking,
                click_tracking: clickTracking,
              })
            }
          >
            {save.isPending ? 'Saving…' : 'Save sending defaults'}
          </Button>
        </div>
      </Panel>
    </PageSection>
  )
}

/**
 * Which verified domain the instance's own mail leaves from.
 *
 * It used to be whichever domain was created first, which is invisible, and in
 * `saas` mode was not even scoped to the workspace. Sign-in codes are the mail
 * that matters here: they are sent by the instance, to you, at the moment you
 * cannot get in.
 */
function DefaultSendingDomainField({ settings }: { settings: WorkspaceSettingsRecord }) {
  const api = useApi()
  const environment = useEnvironment()
  const queryClient = useQueryClient()
  const selectId = useId()

  const domains = useQuery({
    queryKey: qk.domains(environment),
    queryFn: () => api.listDomains({ limit: 100 }),
  })
  const verified = (domains.data?.data ?? []).filter((domain) => domain.status === 'verified')

  const setDefault = useMutation({
    mutationFn: (domainId: string | null) => api.setDefaultSendingDomain(domainId),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: qk.settings(environment) })
      toast.success('Default sending domain saved.')
    },
    onError: (error: Error) => toast.error(error.message),
  })

  return (
    <Field
      label="Default sending domain"
      htmlFor={selectId}
      hint={
        verified.length === 0
          ? 'No verified domain yet. Until there is one, this instance cannot email a sign-in code and says so instead of pretending it sent one.'
          : 'Sign-in codes and other mail this instance sends itself leave from here. Only verified domains can be chosen.'
      }
    >
      <Select
        value={settings.default_sending_domain ?? 'auto'}
        onValueChange={(value) => setDefault.mutate(value === 'auto' ? null : value)}
        disabled={setDefault.isPending || verified.length === 0}
      >
        <SelectTrigger id={selectId} className="max-w-[420px]">
          <SelectValue placeholder="Oldest verified domain" />
        </SelectTrigger>
        <SelectContent>
          <SelectItem value="auto">Oldest verified domain</SelectItem>
          {verified.map((domain) => (
            <SelectItem key={domain.id} value={domain.id}>
              {domain.name}
            </SelectItem>
          ))}
        </SelectContent>
      </Select>
    </Field>
  )
}

/**
 * Transports.
 *
 * This panel used to be four radio buttons writing a `provider` column that
 * `buildRouter` never read: `provider_configs` had no write path anywhere, so
 * whatever you picked here, sending went on using the deployment's environment
 * variables. It now edits the rows the router actually reads, and it says which
 * of the two is in force.
 */
function ProviderPanel({ settings }: { settings: WorkspaceSettingsRecord }) {
  const { api, user, workspaceId } = useAppScope()
  const role = user?.workspaces.find((workspace) => workspace.id === workspaceId)?.role
  const owner = role === 'owner'
  const canTest = owner || role === 'developer'
  const save = useSaveSettings()
  const queryClient = useQueryClient()

  const catalog = useQuery({
    queryKey: qk.providerCatalog(),
    queryFn: () => api.providerCatalog(),
    staleTime: 5 * 60_000,
  })
  const configured = useQuery({ queryKey: qk.providers(), queryFn: () => api.listProviders() })

  const fallback = configured.data?.environment_fallback ?? []
  const defaultProvider = configured.data?.default_provider ?? null
  const graphFirst =
    defaultProvider === 'microsoft_graph' ||
    configured.data?.data.some((row) => row.provider === 'microsoft_graph')
  const entries = catalog.data?.data.filter((entry) => entry.provider !== 'ses') ?? []
  const ordered = graphFirst
    ? [...entries].sort(
        (a, b) =>
          Number(b.provider === 'microsoft_graph') - Number(a.provider === 'microsoft_graph'),
      )
    : entries
  const anyEnabled = (configured.data?.data ?? []).some((row) => row.enabled)

  return (
    <PageSection
      title="Transports"
      description="Who actually carries the mail, what each one needs, and what it will not tell you."
    >
      {fallback.length > 0 ? (
        <Callout variant="info" title="Sending from the deployment's environment">
          Nothing is enabled here, so mail goes out over{' '}
          {fallback.map((name) => providerLabel(name)).join(', ')} using the variables this instance
          was deployed with. That is a working setup, not a broken one — configure a transport below
          only when you want this workspace to differ from the deployment.
        </Callout>
      ) : null}

      {/* The default was real all along and invisible: Cloudflare heads the
          router's fallback order, and nothing on this screen said so. A `null`
          here is the case worth shouting about — no transport can be stood up
          at all, and only Test mode will send. */}
      {!anyEnabled ? (
        defaultProvider ? (
          <Callout variant="info" title="Default transport">
            With nothing configured, this workspace sends over{' '}
            <strong>{providerLabel(defaultProvider)}</strong>. Cloudflare Email is the default
            whenever this deployment can stand it up, which is what makes a one-click install able
            to send on its first run.
          </Callout>
        ) : (
          <Callout variant="warn" title="No transport can be used">
            Nothing is configured here and this deployment supplies no credentials either — no
            <code> send_email</code> binding, no Cloudflare account id and token, no SES, Resend or
            SMTP. Live sends will fail with "no sending provider is configured". Test mode still
            works, because it never touches a transport.
          </Callout>
        )
      ) : null}

      {!graphFirst && catalog.data ? (
        <Button asChild variant="outline" size="sm">
          <a href="#microsoft-graph-transport">Set up Microsoft Graph</a>
        </Button>
      ) : null}
      {catalog.isLoading ? (
        <DetailSkeleton />
      ) : catalog.error ? (
        <ErrorState
          error={catalog.error}
          subject="the transport catalog"
          onRetry={() => void catalog.refetch()}
        />
      ) : (
        <div className="flex flex-col gap-4">
          {ordered.map((entry) => (
            <TransportCard
              key={entry.provider}
              entry={entry}
              owner={owner}
              canTest={canTest}
              graphTestSender={configured.data?.graph_test_sender}
              graphTenantMailboxes={configured.data?.graph_tenant_mailboxes}
              config={configured.data?.data.find((row) => row.provider === entry.provider) ?? null}
              onSaved={() => {
                void queryClient.invalidateQueries({ queryKey: qk.providers() })
              }}
              isDefault={defaultProvider === entry.provider}
              onMakeDefault={async () => {
                try {
                  const rows = configured.data?.data ?? []
                  await api.saveProvider(entry.provider, { enabled: true, priority: 0 })
                  let priority = 100
                  for (const row of rows) {
                    if (row.provider === entry.provider || !row.enabled) continue
                    await api.saveProvider(row.provider, { priority })
                    priority += 100
                  }
                  await queryClient.invalidateQueries({ queryKey: qk.providers() })
                  toast.success(`${entry.label} is now the default transport.`)
                } catch (error) {
                  toast.error(
                    error instanceof Error
                      ? error.message
                      : 'Could not change the default transport.',
                  )
                }
              }}
            />
          ))}
        </div>
      )}

      <Panel>
        <Field
          label="Failover transport"
          hint="Used only when the primary refuses the handoff. A message already assigned to a transport is never re-routed mid-flight, so a failover changes the next send, not the current queue."
        >
          <Select
            disabled={!owner}
            value={settings.failover_provider ?? 'none'}
            onValueChange={(value) =>
              save.mutate({ failover_provider: value === 'none' ? null : value })
            }
          >
            <SelectTrigger className="max-w-[320px]" aria-label="Failover transport">
              <SelectValue placeholder="No failover" />
            </SelectTrigger>
            <SelectContent>
              <SelectItem value="none">No failover — fail the send instead</SelectItem>
              {PROVIDERS.filter((provider) => provider.value !== settings.provider).map(
                (provider) => (
                  <SelectItem key={provider.value} value={provider.value}>
                    {provider.label}
                  </SelectItem>
                ),
              )}
            </SelectContent>
          </Select>
        </Field>
      </Panel>
    </PageSection>
  )
}

const bytes = (value: number): string =>
  value >= 1024 * 1024
    ? `${Math.round(value / (1024 * 1024))} MiB`
    : `${Math.round(value / 1024)} KiB`

function TransportCard({
  entry,
  config,
  onSaved,
  isDefault,
  onMakeDefault,
  owner,
  canTest,
  graphTestSender,
  graphTenantMailboxes,
}: {
  entry: ProviderCatalogRecord
  config: ProviderConfigRecord | null
  onSaved: () => void
  isDefault: boolean
  onMakeDefault: () => Promise<void>
  owner: boolean
  canTest: boolean
  graphTestSender?: string | null
  graphTenantMailboxes?: boolean
}) {
  const api = useApi()
  const environment = useEnvironment()
  const graph = entry.provider === 'microsoft_graph'
  const secretInputs = useRef(new Map<string, HTMLInputElement>())
  const [hasSecret, setHasSecret] = useState(false)
  const [confirmSend, setConfirmSend] = useState(false)
  const [confirmDefault, setConfirmDefault] = useState(false)
  const [draft, setDraft] = useState<Record<string, string>>({})
  const [result, setResult] = useState<ProviderTestRecord | null>(null)
  const [testRecipient, setTestRecipient] = useState('')
  const [testSender, setTestSender] = useState('')
  const selectedTestSender = graphTenantMailboxes
    ? testSender.trim() || graphTestSender
    : graphTestSender
  const validTestSender = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(selectedTestSender ?? '')
  const [sendTestResult, setSendTestResult] = useState<ProviderSendTestRecord | null>(null)
  const fieldId = useId()

  const save = useMutation({
    mutationFn: async ({ includeCredentials, ...body }: Record<string, unknown>) => {
      const secrets = includeCredentials
        ? [...secretInputs.current].flatMap(([key, input]) =>
            input.value ? [[key, input.value] as const] : [],
          )
        : []
      const credentials = {
        ...(body.credentials as Record<string, string> | undefined),
        ...Object.fromEntries(secrets),
      }
      try {
        return await api.saveProvider(entry.provider, {
          ...body,
          ...(Object.keys(credentials).length ? { credentials } : {}),
        })
      } finally {
        if (includeCredentials) {
          for (const input of secretInputs.current.values()) input.value = ''
          setHasSecret(false)
        }
      }
    },
    onSuccess: () => {
      // The form never holds a secret longer than the request that carries it.
      setDraft({})
      setResult(null)
      onSaved()
      toast.success(`${entry.label} saved.`)
    },
    onError: (error: Error) => toast.error(error.message),
  })

  const test = useMutation({
    mutationFn: () => api.testProvider(entry.provider),
    onSuccess: setResult,
    onError: (error: Error) => toast.error(error.message),
  })

  const remove = useMutation({
    mutationFn: () => api.deleteProvider(entry.provider),
    onSuccess: () => {
      setResult(null)
      onSaved()
      toast.success(`${entry.label} removed.`)
    },
    onError: (error: Error) => toast.error(error.message),
  })

  const sendTest = useMutation({
    mutationFn: () =>
      api.testProviderSend(entry.provider, testRecipient.trim(), selectedTestSender ?? undefined),
    onSuccess: (response) => {
      setSendTestResult(response)
      setConfirmSend(false)
    },
    onError: (error: Error) => toast.error(error.message),
  })

  const isSet = (key: string) => config?.credentials_set.includes(key) ?? false

  return (
    <div
      id={graph ? 'microsoft-graph-transport' : undefined}
      className="scroll-mt-20 flex flex-col gap-4 rounded-tile border border-line-soft bg-card p-5"
    >
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div className="min-w-0">
          <h3 className="m-0 text-[14px] font-semibold text-ink">{entry.label}</h3>
          <p className="mt-1 m-0 font-mono text-[11px] uppercase tracking-[0.1em] text-muted-2">
            {bytes(entry.maxMessageBytes)} max
            {entry.reportsEvents ? ' · reports delivery events' : ' · no delivery events'}
            {entry.available_from_environment ? ' · available from the environment' : ''}
          </p>
        </div>
        <div className="flex items-center gap-3">
          <Label htmlFor={`${fieldId}-enabled`} className="text-[13px] text-muted">
            Enabled
          </Label>
          <Switch
            id={`${fieldId}-enabled`}
            checked={config?.enabled ?? false}
            onCheckedChange={(checked) => save.mutate({ enabled: checked })}
            disabled={!owner || save.isPending}
          />
        </div>
      </div>

      <ul className="m-0 flex list-none flex-col gap-1.5 p-0">
        {entry.caveats.map((caveat) => (
          <li key={caveat} className="max-w-[80ch] text-[13px] leading-[1.6] text-muted">
            {caveat}
          </li>
        ))}
      </ul>

      {graph ? (
        <>
          <p className="m-0 text-sm text-muted">
            {config
              ? config.enabled
                ? graphTestSender
                  ? 'Workspace credentials configured'
                  : 'Workspace credentials incomplete or unreadable'
                : 'Workspace transport disabled'
              : entry.available_from_environment
                ? graphTenantMailboxes
                  ? 'Uses deployment credentials for tenant mailboxes'
                  : 'Uses deployment credentials'
                : 'Microsoft Graph is not configured'}
          </p>
          <ol className="m-0 grid list-decimal gap-1 pl-5 text-sm text-muted">
            <li>Save application credentials</li>
            <li>Authorize sender mailboxes</li>
            <li>Test connection</li>
            <li>Send a confirmed Live test</li>
            <li>Choose the default transport</li>
          </ol>
        </>
      ) : null}
      {owner && (entry.fields.length > 0 || entry.config.length > 0) ? (
        <div className="grid gap-4 sm:grid-cols-2">
          {entry.fields.map((field) => (
            <Field
              key={field.key}
              label={field.label}
              htmlFor={`${fieldId}-${field.key}`}
              hint={
                field.secret && isSet(field.key)
                  ? 'Stored. Leave blank to keep the current secret.'
                  : field.help
              }
            >
              <Input
                id={`${fieldId}-${field.key}`}
                type={field.secret ? 'password' : 'text'}
                autoComplete="off"
                placeholder={isSet(field.key) ? '•••••••• set' : ''}
                disabled={!owner}
                ref={
                  field.secret
                    ? (input) => {
                        if (input) secretInputs.current.set(field.key, input)
                        else secretInputs.current.delete(field.key)
                      }
                    : undefined
                }
                value={field.secret ? undefined : (draft[field.key] ?? '')}
                onChange={
                  field.secret
                    ? () =>
                        setHasSecret(
                          [...secretInputs.current.values()].some((input) => Boolean(input.value)),
                        )
                    : (event) => setDraft((held) => ({ ...held, [field.key]: event.target.value }))
                }
              />
            </Field>
          ))}
          {entry.config
            .filter((field) => !graph || field.key === 'authorized_senders')
            .map((field) => (
              <Field
                key={field.key}
                label={field.label}
                htmlFor={`${fieldId}-cfg-${field.key}`}
                {...(field.help ? { hint: field.help } : {})}
              >
                {field.multiline ? (
                  <Textarea
                    id={`${fieldId}-cfg-${field.key}`}
                    value={draft[`cfg:${field.key}`] ?? String(config?.config[field.key] ?? '')}
                    onChange={(event) =>
                      setDraft((held) => ({ ...held, [`cfg:${field.key}`]: event.target.value }))
                    }
                  />
                ) : (
                  <Input
                    id={`${fieldId}-cfg-${field.key}`}
                    value={draft[`cfg:${field.key}`] ?? String(config?.config[field.key] ?? '')}
                    onChange={(event) =>
                      setDraft((held) => ({ ...held, [`cfg:${field.key}`]: event.target.value }))
                    }
                  />
                )}
              </Field>
            ))}
        </div>
      ) : null}

      {owner && graph && entry.config.some((field) => field.key !== 'authorized_senders') ? (
        <details className="rounded-lg border border-line px-4 py-3">
          <summary className="cursor-pointer text-sm font-medium text-ink">
            Advanced rate limits
          </summary>
          <div className="mt-4 grid gap-4 sm:grid-cols-2">
            {entry.config
              .filter((field) => field.key !== 'authorized_senders')
              .map((field) => (
                <Field key={field.key} label={field.label} htmlFor={`${fieldId}-rate-${field.key}`}>
                  <Input
                    id={`${fieldId}-rate-${field.key}`}
                    type="number"
                    min={1}
                    value={draft[`cfg:${field.key}`] ?? String(config?.config[field.key] ?? '')}
                    onChange={(event) =>
                      setDraft((held) => ({ ...held, [`cfg:${field.key}`]: event.target.value }))
                    }
                  />
                </Field>
              ))}
          </div>
        </details>
      ) : null}

      {result ? (
        <Callout
          variant={
            result.status === 'ok' ? 'success' : result.status === 'failed' ? 'warn' : 'info'
          }
          title={
            result.status === 'ok'
              ? entry.provider === 'microsoft_graph'
                ? 'Authentication verified'
                : 'Reachable'
              : result.status === 'failed'
                ? 'Not reachable'
                : 'Cannot be checked from here'
          }
        >
          {result.detail ?? 'No further detail.'}
        </Callout>
      ) : null}

      {entry.provider === 'microsoft_graph' ? (
        <Link
          to="/app/microsoft-365"
          search={{}}
          className="text-sm font-medium text-accent underline underline-offset-4"
        >
          Connect a Microsoft 365 administrator
        </Link>
      ) : null}
      {graph && owner ? (
        <div className="flex flex-col gap-2 rounded-md border border-line-soft bg-canvas p-4">
          <p className="m-0 text-[13px] leading-[1.55] text-muted">
            Authentication checks Entra only. Send a message to an address you control to confirm
            Exchange Online authorizes the selected sender mailbox. This is a live email; HTTP 202
            means accepted, not delivered.
          </p>
          <div className="flex flex-wrap items-end gap-2">
            {graphTenantMailboxes ? (
              <Field label="Test sender" htmlFor={`${fieldId}-test-sender`}>
                <Input
                  id={`${fieldId}-test-sender`}
                  type="email"
                  autoComplete="off"
                  value={testSender}
                  onChange={(event) => setTestSender(event.target.value)}
                  placeholder={graphTestSender ?? 'sender@example.com'}
                />
              </Field>
            ) : null}
            <Field label="Test recipient" htmlFor={`${fieldId}-test-recipient`}>
              <Input
                id={`${fieldId}-test-recipient`}
                type="email"
                autoComplete="off"
                value={testRecipient}
                onChange={(event) => setTestRecipient(event.target.value)}
                placeholder="you@example.com"
              />
            </Field>
            <Button
              variant="outline"
              size="sm"
              disabled={
                environment !== 'live' ||
                !validTestSender ||
                !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(testRecipient.trim()) ||
                sendTest.isPending
              }
              onClick={() => setConfirmSend(true)}
            >
              {sendTest.isPending ? 'Sending…' : 'Send test email'}
            </Button>
          </div>
          {environment !== 'live' ? (
            <p className="m-0 text-[12px] text-muted">Switch to Live to send this explicit test.</p>
          ) : null}
          {sendTestResult ? (
            <Callout
              variant={sendTestResult.status === 'accepted' ? 'success' : 'warn'}
              title={
                sendTestResult.status === 'accepted'
                  ? 'Accepted by Microsoft'
                  : sendTestResult.status === 'unknown'
                    ? 'Outcome unknown'
                    : 'Test send failed'
              }
            >
              {sendTestResult.detail}
              {sendTestResult.status === 'unknown'
                ? ' Check Sent Items or the Exchange message trace before trying again.'
                : ''}
            </Callout>
          ) : null}
        </div>
      ) : null}

      <ConfirmDialog
        open={confirmSend}
        onOpenChange={setConfirmSend}
        title="Send a Live test email?"
        description={`From ${selectedTestSender ?? ''} to ${testRecipient.trim()}. This sends a real message.`}
        confirmLabel="Send Live test"
        pending={sendTest.isPending}
        onConfirm={() => {
          if (owner && environment === 'live' && validTestSender) sendTest.mutate()
        }}
      />
      <ConfirmDialog
        open={confirmDefault}
        onOpenChange={setConfirmDefault}
        title="Change the default transport?"
        description={`New messages without a domain-specific transport will use ${entry.label}.`}
        confirmLabel="Set default transport"
        onConfirm={() => {
          setConfirmDefault(false)
          void onMakeDefault()
        }}
      />
      <div className="flex flex-wrap gap-2">
        {owner ? (
          <Button
            variant="primary"
            size="sm"
            disabled={save.isPending || (!hasSecret && Object.keys(draft).length === 0)}
            onClick={() => {
              const credentials: Record<string, string> = {}
              const configValues: Record<string, string> = {}
              for (const [key, value] of Object.entries(draft)) {
                if (key.startsWith('cfg:')) configValues[key.slice(4)] = value
                else credentials[key] = value
              }
              save.mutate({
                includeCredentials: true,
                ...(Object.keys(credentials).length > 0 ? { credentials } : {}),
                ...(Object.keys(configValues).length > 0 ? { config: configValues } : {}),
              })
            }}
          >
            {save.isPending ? 'Saving…' : 'Save'}
          </Button>
        ) : null}
        {canTest ? (
          <Button
            variant="outline"
            size="sm"
            disabled={test.isPending}
            onClick={() => test.mutate()}
          >
            {test.isPending ? 'Checking…' : 'Test connection'}
          </Button>
        ) : null}
        {isDefault ? (
          <span className="self-center text-[12px] font-medium text-positive">
            Default transport
          </span>
        ) : owner ? (
          <Button
            variant="ghost"
            size="sm"
            disabled={save.isPending || (graph && !graphTestSender)}
            onClick={() => setConfirmDefault(true)}
          >
            Make default
          </Button>
        ) : null}
        {owner && config ? (
          <Button
            variant="ghost"
            size="sm"
            disabled={remove.isPending}
            onClick={() => remove.mutate()}
          >
            Remove
          </Button>
        ) : null}
        <a
          className="self-center text-[13px] text-accent underline-offset-2 hover:underline"
          href={entry.docs}
        >
          How this transport is set up
        </a>
      </div>
    </div>
  )
}

function RetentionPanel({ settings }: { settings: WorkspaceSettingsRecord }) {
  const save = useSaveSettings()
  const [logDays, setLogDays] = useState(settings.log_retention_days)
  const [rawDays, setRawDays] = useState(settings.raw_message_retention_days)
  const [confirming, setConfirming] = useState(false)

  const dirty =
    logDays !== settings.log_retention_days || rawDays !== settings.raw_message_retention_days
  const lowering =
    logDays < settings.log_retention_days || rawDays < settings.raw_message_retention_days

  const submit = () =>
    save.mutate({ log_retention_days: logDays, raw_message_retention_days: rawDays })

  return (
    <PageSection
      title="Log retention"
      description="How long events and raw MIME stay readable. This is a bill as well as a policy."
    >
      <Panel>
        <Callout variant="info" title="where the money goes">
          Events are small rows; raw MIME is the whole message, attachments included, sitting in R2.
          Raw storage dominates the bill by an order of magnitude, so the second slider is the one
          that moves the invoice. Shortening either value deletes objects that already exist on the
          next sweep — it is not a rule that only applies to future messages.
        </Callout>

        <Field
          label={`Event log retention — ${logDays} days`}
          hint="Deliveries, bounces, opens and clicks. Analytics can only look back as far as this."
        >
          <Slider
            value={[logDays]}
            min={7}
            max={365}
            step={1}
            aria-label="Event log retention in days"
            className="max-w-[460px]"
            onValueChange={([value]) => setLogDays(value ?? logDays)}
          />
        </Field>

        <Field
          label={`Raw message retention — ${rawDays} days`}
          hint="The verbatim MIME we handed the provider. Needed to re-read a message body or to answer a deliverability question after the fact."
        >
          <Slider
            value={[rawDays]}
            min={0}
            max={180}
            step={1}
            aria-label="Raw message retention in days"
            className="max-w-[460px]"
            onValueChange={([value]) => setRawDays(value ?? rawDays)}
          />
        </Field>

        <div>
          <Button
            size="sm"
            disabled={save.isPending || !dirty}
            onClick={() => (lowering ? setConfirming(true) : submit())}
          >
            {save.isPending ? 'Saving…' : 'Save retention'}
          </Button>
        </div>
      </Panel>

      <ConfirmDialog
        open={confirming}
        onOpenChange={setConfirming}
        title="Shorten retention?"
        description="You are lowering at least one retention window."
        confirmLabel="Shorten retention"
        confirmPhrase="delete older data"
        pending={save.isPending}
        consequences={
          <>
            The next sweep deletes everything already older than the new window — events past{' '}
            {logDays} days and raw MIME past {rawDays} days — not just messages sent from now on.
            Deleted raw messages cannot be regenerated: the body is gone, and the log row that
            references it will render without one.
          </>
        }
        onConfirm={() =>
          save.mutate(
            { log_retention_days: logDays, raw_message_retention_days: rawDays },
            { onSettled: () => setConfirming(false) },
          )
        }
      />
    </PageSection>
  )
}

function DangerPanel() {
  const api = useApi()
  const { user, workspaceId } = useAppScope()
  const workspace = user?.workspaces.find((candidate) => candidate.id === workspaceId)
  const [deleting, setDeleting] = useState(false)

  const remove = useMutation({
    mutationFn: () => api.deleteWorkspace(workspaceId ?? ''),
    onSuccess: () => {
      toast.success('Workspace deleted.')
      setDeleting(false)
    },
    onError: (error: Error) => toast.error(error.message),
  })

  return (
    <PageSection title="Danger zone" description="Two actions with no undo behind them.">
      <div className="flex flex-col gap-4 rounded-tile border border-accent-border bg-accent-soft p-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="min-w-0">
            <h3 className="m-0 text-[15px] font-semibold text-ink">Rotate all API keys</h3>
            <p className="m-0 mt-1 max-w-[62ch] text-[13px] leading-[1.6] text-muted">
              Every key in this workspace would stop working the moment it is rotated — every
              deployed worker, CI job and script using one starts getting 401s until it is
              redeployed with the new value. There is no bulk-rotate endpoint on the API yet, so
              this is not available here; delete and recreate keys one at a time on the API keys
              screen.
            </p>
          </div>
          <Button size="sm" variant="outline" disabled>
            Not available yet
          </Button>
        </div>

        <div className="h-px bg-line-soft" />

        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="min-w-0">
            <h3 className="m-0 text-[15px] font-semibold text-ink">Delete this workspace</h3>
            <p className="m-0 mt-1 max-w-[62ch] text-[13px] leading-[1.6] text-muted">
              Removes the workspace and everything addressed by it, in both the live and test
              environments.
            </p>
          </div>
          <Button
            size="sm"
            variant="accent"
            disabled={!workspace}
            onClick={() => setDeleting(true)}
          >
            Delete workspace
          </Button>
        </div>
      </div>

      <ConfirmDialog
        open={deleting}
        onOpenChange={setDeleting}
        title="Delete this workspace?"
        description={`Everything under ${workspace?.name ?? 'this workspace'} goes, in live and in test.`}
        confirmPhrase={workspace?.slug}
        confirmLabel="Delete workspace"
        pending={remove.isPending}
        consequences={
          <>
            Verified domains and their DNS-verified sending identities, every API key, every
            audience and every contact in it, all templates, broadcasts and automations, and the
            entire message log including raw message bodies in R2. Members lose access immediately.
            None of it can be restored, and the slug cannot be claimed again.
          </>
        }
        onConfirm={() => remove.mutate()}
      />
    </PageSection>
  )
}
