import type { EmailStatus } from '@mailysend/contracts'
import type { Status } from '@mailysend/ui'
import {
  Button,
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
  Input,
  KeyValue,
  KeyValueList,
  Label,
  LogRow,
  MonoChip,
  StatTile,
  StatusDot,
  toast,
} from '@mailysend/ui'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { createFileRoute, Link } from '@tanstack/react-router'
import { Send } from 'lucide-react'
import { type FormEvent, useState } from 'react'
import { SubmissionChart } from '~/components/app/charts.tsx'
import { FirstRunChecklist } from '~/components/app/first-run.tsx'
import { logTime, num, relativeTime } from '~/components/app/format.ts'
import { PageHeader, PageSection } from '~/components/app/page.tsx'
import { useAppScope } from '~/components/app/scope.tsx'
import { CardsSkeleton, EmptyState, ErrorState, TableSkeleton } from '~/components/app/states.tsx'
import type { AnalyticsOverviewRecord } from '~/lib/api-client.ts'
import { useDemo } from '~/lib/demo/state.ts'
import { qk } from '~/lib/query.ts'
import { appHead } from '~/seo'

export const Route = createFileRoute('/app/')({
  head: () => appHead('Overview'),
  component: Overview,
})

/**
 * Every `last_event` the API can return has a badge tone. The badge's union is
 * the wider of the two — it also covers domains and broadcasts — so the mapping
 * is explicit, and `Record<EmailStatus, …>` is what makes a new status a
 * compile error here rather than a silent fallback in the log.
 */
const STATUS_MAP: Record<EmailStatus, Status> = {
  queued: 'queued',
  scheduled: 'scheduled',
  sending: 'sending',
  sent: 'sent',
  delivery_delayed: 'pending',
  delivered: 'delivered',
  opened: 'opened',
  clicked: 'clicked',
  canceled: 'canceled',
  complained: 'complained',
  bounced: 'bounced',
  failed: 'failed',
  unknown: 'unknown',
}

export const toBadgeStatus = (value: string): Status =>
  (STATUS_MAP as Record<string, Status | undefined>)[value] ?? 'queued'

export const emailStatusLabel = (provider: string | null | undefined, status: string) =>
  provider === 'microsoft_graph' && status === 'sent' ? 'Accepted by Microsoft' : undefined

const WINDOWS = [
  { label: '24 hours', days: 1, granularity: 'hour' },
  { label: '7 days', days: 7, granularity: 'day' },
  { label: '30 days', days: 30, granularity: 'day' },
] as const

function Overview() {
  const { api, environment, user, workspaceId } = useAppScope()
  const scope = user?.workspaces.find((workspace) => workspace.id === workspaceId)
  const demo = useDemo()
  const [windowIndex, setWindowIndex] = useState(0)
  const [testOpen, setTestOpen] = useState(false)
  const window = WINDOWS[windowIndex] ?? WINDOWS[0]
  const analytics = useQuery({
    queryKey: qk.analytics(environment, {
      view: 'operations',
      days: window.days,
      granularity: window.granularity,
    }),
    queryFn: () => {
      const to = new Date()
      const from = new Date(to.getTime() - window.days * 86_400_000)
      return api.operationalAnalytics({
        from: from.toISOString(),
        to: to.toISOString(),
        granularity: window.granularity,
      })
    },
    refetchInterval: 30_000,
    refetchIntervalInBackground: false,
  })

  const recent = useQuery({
    queryKey: qk.emails(environment, { limit: 8 }),
    queryFn: () => api.listEmails({ limit: 8 }),
    refetchInterval: 30_000,
    refetchIntervalInBackground: false,
  })

  const totals = analytics.data?.totals
  const queue = analytics.data?.queue

  return (
    <>
      <PageHeader
        title="Overview"
        description="Message activity and queue health for this workspace and environment."
        actions={
          <>
            <Button asChild variant="outline" size="sm">
              <Link to="/app/logs">View emails</Link>
            </Button>
            {!demo &&
            (scope?.role === 'owner' ||
              scope?.role === 'developer' ||
              scope?.role === 'marketer') ? (
              <Button type="button" size="sm" onClick={() => setTestOpen(true)}>
                <Send aria-hidden="true" />
                Send test email
              </Button>
            ) : null}
          </>
        }
      />
      <TestEmailDialog open={testOpen} onOpenChange={setTestOpen} />
      <FirstRunChecklist enabled={!demo && scope?.role === 'owner'} />

      <div className="flex flex-wrap items-center justify-between gap-3">
        <fieldset className="m-0 flex flex-wrap gap-2 border-0 p-0">
          <legend className="sr-only">Dashboard time range</legend>
          {WINDOWS.map(({ label }, index) => (
            <Button
              key={label}
              type="button"
              size="sm"
              variant={index === windowIndex ? 'outline' : 'ghost'}
              aria-pressed={index === windowIndex}
              onClick={() => setWindowIndex(index)}
            >
              {label}
            </Button>
          ))}
        </fieldset>
        {analytics.dataUpdatedAt ? (
          <span className="text-xs text-muted">
            Last refreshed {logTime(new Date(analytics.dataUpdatedAt).toISOString())}
          </span>
        ) : null}
      </div>

      {analytics.error ? (
        <ErrorState
          error={analytics.error}
          subject="message metrics"
          onRetry={() => void analytics.refetch()}
        />
      ) : null}
      {analytics.isLoading ? <CardsSkeleton count={5} /> : null}
      {totals ? (
        <>
          <div className="grid grid-cols-[repeat(auto-fit,minmax(144px,1fr))] gap-3">
            <StatTile
              label="Submitted"
              value={num(totals.submitted)}
              delta={environment === 'test' ? 'Simulated submissions' : 'Provider acceptance'}
            />
            <StatTile
              label="Delivered"
              value={totals.tracked_submitted ? num(totals.delivered) : 'Not reported'}
              delta={
                totals.tracked_submitted
                  ? `Reported for ${num(totals.tracked_submitted)} tracked-provider submissions`
                  : 'No tracked-provider submissions'
              }
            />
            <StatTile label="Failed" value={num(totals.failed)} delta="Errors and bounces" />
            <StatTile
              label="Unknown"
              value={num(totals.unknown)}
              delta="Submission outcome uncertain"
            />
            <StatTile
              label="Queued or scheduled"
              value={queue ? num(queue.queued + queue.sending + queue.scheduled) : '—'}
              delta="Current queue"
            />
          </div>
          <SubmissionChart points={analytics.data?.series ?? []} />
        </>
      ) : null}

      <PageSection
        title="Recent emails"
        description="The eight newest messages in this environment."
        action={
          <Button asChild variant="link" size="sm">
            <Link to="/app/logs">All emails</Link>
          </Button>
        }
      >
        {recent.error ? (
          <ErrorState
            error={recent.error}
            subject="recent emails"
            onRetry={() => void recent.refetch()}
          />
        ) : null}
        {recent.isLoading ? <TableSkeleton rows={5} columns={3} /> : null}
        {recent.data?.data.length === 0 ? (
          <EmptyState
            icon={Send}
            title="No emails yet"
            description="Send a test email or use a Test API key to try the request flow."
            action={{ label: 'API keys', href: '/app/api-keys' }}
            secondaryAction={{ label: 'API quickstart', href: '/docs#quickstart' }}
          />
        ) : null}
        {recent.data?.data.length ? (
          <div className="overflow-hidden rounded-tile border border-line-soft bg-card">
            {recent.data.data.map((email) => (
              <LogRow
                key={email.id}
                showBadge
                status={toBadgeStatus(email.last_event)}
                statusLabel={emailStatusLabel(email.provider, email.last_event)}
                context={`${email.from} · ${email.provider ?? 'unassigned'}`}
                timestamp={logTime(email.created_at)}
                recipient={email.to[0] ?? '—'}
                subject={email.subject}
                details={
                  <KeyValueList>
                    <KeyValue label="Message" value={email.id} mono />
                    <KeyValue label="Created" value={relativeTime(email.created_at)} />
                    <KeyValue
                      label=""
                      value={
                        <Button asChild variant="link" size="sm">
                          <Link to="/app/emails/$emailId" params={{ emailId: email.id }}>
                            Open message
                          </Link>
                        </Button>
                      }
                    />
                  </KeyValueList>
                }
              />
            ))}
          </div>
        ) : null}
      </PageSection>

      <PageSection title="Queue">
        <QueuePanel queue={queue} loading={analytics.isLoading} />
      </PageSection>
    </>
  )
}

function TestEmailDialog({
  open,
  onOpenChange,
}: {
  open: boolean
  onOpenChange: (open: boolean) => void
}) {
  const { api, environment } = useAppScope()
  const queryClient = useQueryClient()
  const send = useMutation({
    mutationFn: ({ from, to }: { from: string; to: string }) => api.sendTestEmail(from, to),
    onSuccess: () => {
      toast.success('Test email recorded.')
      if (environment === 'test') void queryClient.invalidateQueries()
      onOpenChange(false)
    },
  })
  const submit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    if (send.isPending) return
    const data = new FormData(event.currentTarget)
    send.mutate({ from: String(data.get('from') ?? ''), to: String(data.get('to') ?? '') })
  }
  return (
    <Dialog
      open={open}
      onOpenChange={(next) => {
        if (!send.isPending) {
          send.reset()
          onOpenChange(next)
        }
      }}
    >
      <DialogContent>
        <DialogHeader>
          <DialogTitle>Send test email</DialogTitle>
          <DialogDescription>
            Records a message in Test. No mail provider receives it.
          </DialogDescription>
        </DialogHeader>
        <form onSubmit={submit} className="grid gap-3">
          <Label htmlFor="test-email-from">Sender</Label>
          <Input type="email" name="from" id="test-email-from" required />
          <Label htmlFor="test-email-to">Recipient</Label>
          <Input type="email" name="to" id="test-email-to" required />
          {send.error ? (
            <p role="alert" className="m-0 text-sm text-negative">
              {send.error.message}
            </p>
          ) : null}
          <DialogFooter>
            <Button type="submit" disabled={send.isPending}>
              {send.isPending ? 'Recording…' : 'Record test email'}
            </Button>
          </DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  )
}

/**
 * What is waiting to go out.
 *
 * This panel used to be four hardcoded facts: a green pulsing dot and the words
 * "Send queue drained", on every load, with no query behind them. On the load
 * where a transport was misconfigured and ten thousand messages were piling up
 * it said exactly the same thing — and this is the panel somebody opens
 * *because* they suspect a backlog, so it was reassuring precisely when it
 * should not have been.
 *
 * Now it reports the counts, and the dot's colour is derived from them rather
 * than written down. A queue with work in it is not an alarm — that is what a
 * queue is for — so depth alone stays neutral and only an old head turns
 * warning: something accepted more than ten minutes ago and still not sent is
 * the shape of a stuck queue rather than a busy one.
 */
const STUCK_AFTER_MS = 10 * 60_000

function QueuePanel({
  queue,
  loading,
}: {
  queue: AnalyticsOverviewRecord['queue']
  loading: boolean
}) {
  const scheduled = (
    <>
      Scheduled messages stay in <MonoChip size="sm">scheduled</MonoChip> until their time, and are
      cancellable until the moment they leave.
    </>
  )

  // An older deployment's `/analytics/dashboard` does not carry `queue`, and a
  // dot with nothing behind it is the thing this panel exists to stop being.
  if (loading || !queue) {
    return (
      <div className="flex flex-wrap items-center gap-3 rounded-tile border border-line-soft bg-card p-4 text-[14px] text-muted">
        <span>{loading ? 'Reading the queue…' : scheduled}</span>
      </div>
    )
  }

  const waiting = queue.queued + queue.sending
  const stuckSince =
    queue.oldest_waiting_at && Date.now() - Date.parse(queue.oldest_waiting_at) > STUCK_AFTER_MS
      ? queue.oldest_waiting_at
      : null

  return (
    <div className="flex flex-wrap items-center gap-3 rounded-tile border border-line-soft bg-card p-4 text-[14px] text-muted">
      <StatusDot
        tone={stuckSince ? 'warning' : waiting > 0 ? 'accent' : 'positive'}
        size={8}
        pulse={waiting > 0}
      />
      <span>
        {waiting === 0 ? (
          <>Nothing waiting to send. {scheduled}</>
        ) : (
          <>
            {num(queue.queued)} queued, {num(queue.sending)} in flight
            {stuckSince ? (
              <>
                {' '}
                — the oldest was accepted {relativeTime(stuckSince)} and has not left yet, which
                usually means the transport is refusing it.
              </>
            ) : (
              <>, moving.</>
            )}
          </>
        )}
      </span>
      {queue.scheduled > 0 ? (
        <span>
          {num(queue.scheduled)} scheduled
          {queue.next_scheduled_at ? <>, next {relativeTime(queue.next_scheduled_at)}</> : null}.
        </span>
      ) : null}
      <Button asChild variant="link" size="sm" className="ml-auto">
        <Link to="/app/logs" search={{ status: stuckSince ? 'queued' : 'scheduled' }}>
          {stuckSince ? 'Show what is waiting →' : 'Scheduled messages →'}
        </Link>
      </Button>
    </div>
  )
}
