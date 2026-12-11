import type { Microsoft365ConnectionRecord } from '@mailysend/contracts'
import { Button, Callout } from '@mailysend/ui'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { createFileRoute, Link, useNavigate } from '@tanstack/react-router'
import { Building2, ExternalLink, ShieldCheck } from 'lucide-react'
import { CopyValue } from '~/components/app/copy-value.tsx'
import { dateTime } from '~/components/app/format.ts'
import { PageHeader, PageSection } from '~/components/app/page.tsx'
import { useAppScope } from '~/components/app/scope.tsx'
import { ApiClientError } from '~/lib/api-client.ts'
import { appHead } from '~/seo'

const NOTICES = {
  connected: 'Microsoft 365 is connected to this workspace.',
  expired: 'That sign-in attempt expired or a newer one was started. Try again.',
  cancelled: 'Microsoft sign-in was cancelled or permission was declined. You can try again.',
  admin_required:
    'Microsoft did not confirm an eligible tenant admin role. Use an administrator account with an active role and check that the app emits directory roles.',
  verification_failed:
    'We could not verify the Microsoft account or its permissions. Check the Entra sign-in app settings and try again.',
  unavailable: 'The Microsoft sign-in app is not configured for this deployment.',
} as const

type Notice = keyof typeof NOTICES

export const Route = createFileRoute('/app/microsoft-365')({
  head: () => appHead('Connect Microsoft 365'),
  validateSearch: (search: Record<string, unknown>): { connection?: Notice } =>
    typeof search.connection === 'string' && Object.hasOwn(NOTICES, search.connection)
      ? { connection: search.connection as Notice }
      : {},
  component: Microsoft365Page,
})

function Microsoft365Page() {
  const { api, workspaceId, user, userLoading } = useAppScope()
  const owner = user?.workspaces.some(
    (workspace) => workspace.id === workspaceId && workspace.role === 'owner',
  )
  const { connection: notice } = Route.useSearch()
  const navigate = useNavigate({ from: Route.fullPath })
  const queryClient = useQueryClient()
  const key = ['microsoft-365', workspaceId] as const
  const status = useQuery({
    queryKey: key,
    queryFn: () => api.microsoft365Status(),
    enabled: owner === true,
    retry: false,
  })
  const connect = useMutation({
    mutationFn: () => api.connectMicrosoft365(),
    onSuccess: ({ authorization_url }) => window.location.assign(authorization_url),
  })
  const disconnect = useMutation({
    mutationFn: () => api.disconnectMicrosoft365(),
    onSuccess: async () => {
      await queryClient.invalidateQueries({ queryKey: key })
      await navigate({ search: {}, replace: true })
    },
  })
  const error = connect.error ?? disconnect.error
  const setup = status.data
  const connection = setup?.connection

  return (
    <div className="mx-auto flex w-full max-w-3xl flex-col gap-6">
      <PageHeader
        title="Connect Microsoft 365"
        description="Sign in with a Microsoft 365 administrator to verify the tenant and review the access this workspace received."
        actions={
          <Button asChild variant="ghost" size="sm">
            <Link to="/app/settings" search={{ section: 'provider' }}>
              Back to transports
            </Link>
          </Button>
        }
      />

      {notice && owner ? (
        <Callout variant={notice === 'connected' ? 'success' : 'warn'}>{NOTICES[notice]}</Callout>
      ) : null}

      {error ? <Callout variant="warn">{error.message}</Callout> : null}
      {userLoading || (owner && status.isPending) ? (
        <p role="status" className="text-sm text-muted">
          Checking connection…
        </p>
      ) : !owner || (status.error instanceof ApiClientError && status.error.status === 403) ? (
        <Callout variant="info">A workspace owner can connect Microsoft 365.</Callout>
      ) : status.isError ? (
        <Callout variant="warn" title="Could not load the connection.">
          <Button variant="outline" size="sm" onClick={() => void status.refetch()}>
            Try again
          </Button>
        </Callout>
      ) : setup ? (
        <>
          <section className="flex flex-col gap-5 rounded-tile border border-line bg-card p-5 sm:p-6">
            <div className="flex items-start gap-4">
              <span className="grid size-11 shrink-0 place-items-center rounded-lg bg-tint text-accent">
                {connection ? (
                  <ShieldCheck size={22} aria-hidden="true" />
                ) : (
                  <Building2 size={22} aria-hidden="true" />
                )}
              </span>
              <div className="min-w-0">
                <h2 className="font-display text-lg font-medium">
                  {connection
                    ? (connection.display_name ?? connection.account ?? 'Microsoft administrator')
                    : 'Microsoft administrator sign-in'}
                </h2>
                <p className="mt-1 break-words text-sm text-muted">
                  {connection
                    ? `${connection.account ? `${connection.account} · ` : ''}Verified ${dateTime(connection.verified_at)}`
                    : 'Microsoft handles the sign-in and asks you to grant access to your profile.'}
                </p>
              </div>
            </div>
            <div className="flex flex-wrap gap-2">
              {setup.configured ? (
                <Button
                  disabled={connect.isPending || disconnect.isPending}
                  onClick={() => connect.mutate()}
                >
                  {connect.isPending
                    ? 'Opening Microsoft…'
                    : connection
                      ? 'Verify again with Microsoft'
                      : 'Continue with Microsoft'}
                  <ExternalLink size={15} aria-hidden="true" />
                </Button>
              ) : null}
              {connection ? (
                <Button
                  variant="outline"
                  disabled={disconnect.isPending || connect.isPending}
                  onClick={() => disconnect.mutate()}
                >
                  {disconnect.isPending ? 'Disconnecting…' : 'Disconnect workspace'}
                </Button>
              ) : null}
            </div>
            {!setup.configured ? (
              <Callout variant="info" title="Set up the Microsoft sign-in app">
                <p className="mb-2">
                  Add this Web redirect URI to the single-tenant Microsoft Entra app:
                </p>
                <CopyValue value={setup.redirect_uri} label="redirect URI" truncate={false} />
                <p className="mt-2">
                  Enable directory role claims and delegated User.Read in Entra. Ask your deployment
                  operator to configure a dedicated connection app or enable the fallback to the
                  dashboard sign-in app.
                </p>
              </Callout>
            ) : null}
          </section>

          {connection ? <ConnectionDetails connection={connection} /> : null}
          <p className="text-sm text-muted">
            To send mail, configure the sender mailbox and Exchange permissions under Microsoft
            Graph in Transports.
          </p>
        </>
      ) : null}
    </div>
  )
}

function ConnectionDetails({ connection }: { connection: Microsoft365ConnectionRecord }) {
  const claims = [
    ['Tenant ID', connection.tenant_id],
    ['Administrator object ID', connection.object_id],
    ['Application ID', connection.application_id],
    ['Token issuer', connection.issuer],
  ] as const
  return (
    <>
      <PageSection title="Verified identity claims">
        <dl className="grid gap-4 rounded-tile border border-line bg-card p-5 sm:grid-cols-2">
          {claims.map(([label, value]) => (
            <div key={label} className="min-w-0">
              <dt className="text-sm text-muted">{label}</dt>
              <dd className="mt-1 break-all font-mono text-xs">{value}</dd>
            </div>
          ))}
        </dl>
      </PageSection>
      <PageSection
        title="Roles and granted permissions"
        description="Snapshot from the latest Microsoft sign-in."
      >
        <div className="grid gap-4 rounded-tile border border-line bg-card p-5 sm:grid-cols-2">
          <div>
            <h3 className="text-sm font-medium">Entra directory roles</h3>
            <ul className="mt-1 grid list-none gap-1 text-sm text-muted">
              {connection.directory_roles.map(({ id, name }) => (
                <li key={id} className="break-all">
                  {name ?? id}
                </li>
              ))}
            </ul>
          </div>
          <div>
            <h3 className="text-sm font-medium">Delegated scopes</h3>
            <ul className="mt-1 grid list-none gap-1 font-mono text-xs text-muted">
              {connection.granted_scopes.map((scope) => (
                <li key={scope} className="break-all">
                  {scope}
                </li>
              ))}
            </ul>
          </div>
          {connection.application_roles.length ? (
            <div>
              <h3 className="text-sm font-medium">Sign-in application roles</h3>
              <ul className="mt-1 grid list-none gap-1 text-sm text-muted">
                {connection.application_roles.map((role) => (
                  <li key={role} className="break-all">
                    {role}
                  </li>
                ))}
              </ul>
            </div>
          ) : null}
        </div>
      </PageSection>
    </>
  )
}
