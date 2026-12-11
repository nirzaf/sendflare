# Microsoft Graph / Microsoft 365

QTS MailFlare Portal can send transactional messages through Microsoft Graph using
Microsoft Entra application authentication and Exchange Online. The sender is
an Exchange mailbox that has been explicitly allowlisted in the workspace.

## 1. Register the application

Use a separate Entra registration for the sending transport. Dashboard sign-in uses
`MS_OIDC_*` and account linking, while the administrator snapshot uses `MS_M365_CONNECT_*`
and its own delegated registration. [Microsoft dashboard sign-in](AUTH.md#microsoft-work-or-school-accounts)

Create a single-tenant app registration in Microsoft Entra ID. Record its
**Directory (tenant) ID** and **Application (client) ID**, then create a client
secret and copy its value into a secret manager. QTS MailFlare Portal exchanges
these values at the tenant-specific Entra token endpoint using the
`client_credentials` grant and `https://graph.microsoft.com/.default` scope.

The adapter calls `POST /users/{mailbox}/sendMail`; it does not use the
delegated `/me/sendMail` route. Microsoft documents application `Mail.Send` as
the least-privileged permission for the endpoint and documents `202 Accepted`
as acceptance only, not confirmation of delivery. See the
[sendMail reference](https://learn.microsoft.com/graph/api/user-sendmail?view=graph-rest-1.0).

## 2. Restrict Exchange mailbox access

Use Exchange Online Application RBAC to give the app `Application Mail.Send`
only over the mailboxes it sends from. Do not grant an unrestricted Entra
application `Mail.Send` permission alongside the scoped role: Entra and
Exchange application grants are additive, so a broad Entra grant defeats the
scope. This transport does not need `Mail.Read`, `Mail.ReadWrite`, directory
read permissions, or interactive user sign-in.

Connect to Exchange Online PowerShell as an administrator authorized to manage
Application RBAC. The example tags only the intended mailboxes with an unused
custom attribute; choose an attribute that your organization does not already
use.

```powershell
Connect-ExchangeOnline

# Repeat for every approved sender mailbox.
Set-Mailbox -Identity sender@contoso.com -CustomAttribute15 "StudytomyGraphSend"

# Use the client ID and the Enterprise application's service-principal Object ID.
# The service-principal Object ID is on Enterprise applications, not App registrations.
New-ServicePrincipal `
  -AppId <application-client-id> `
  -ObjectId <enterprise-application-object-id> `
  -DisplayName "QTS MailFlare Portal Graph sender"

New-ManagementScope `
  -Name "QTS MailFlare Portal Graph senders" `
  -RecipientRestrictionFilter "CustomAttribute15 -eq 'StudytomyGraphSend'"

New-ManagementRoleAssignment `
  -Name "QTS MailFlare Portal scoped Mail.Send" `
  -App <enterprise-application-object-id> `
  -Role "Application Mail.Send" `
  -CustomResourceScope "QTS MailFlare Portal Graph senders"

Test-ServicePrincipalAuthorization `
  -Identity <enterprise-application-object-id> `
  -Resource sender@contoso.com
```

Confirm the test output includes `Application Mail.Send` with `InScope` set to
`True` for each mailbox. Microsoft notes that
`Test-ServicePrincipalAuthorization` does not include permissions granted
separately in Entra ID, so review **API permissions** on the app registration
as well. The Exchange setup and supported cmdlets are in Microsoft's
[Application RBAC guide](https://learn.microsoft.com/exchange/permissions-exo/application-rbac).

## 3. Configure the transport

In **Settings → Transports → Microsoft Graph / Microsoft 365**, enter the tenant
ID, client ID, client secret, and the exact sender mailbox addresses. Use one
address per line. These addresses are the workspace allowlist; both request
acceptance and queue execution check it before Graph is contacted.

Set a dedicated `MS_DATA_KEY` of at least 32 characters before saving Graph
credentials in Settings. It encrypts stored provider credentials with the
existing AES-GCM implementation. Credential responses contain field names and
set/unset state only; they never contain the client secret or access token.
Rotate the client secret in Entra, update it in Settings, verify authentication,
then remove the old secret from Entra. A key rotation for `MS_DATA_KEY` requires
re-saving credentials encrypted with the new key.

The optional environment variables are useful for a single-workspace
deployment:

| Variable | Purpose |
|---|---|
| `MS_GRAPH_TENANT_ID` | Microsoft Entra tenant ID |
| `MS_GRAPH_CLIENT_ID` | Application client ID |
| `MS_GRAPH_CLIENT_SECRET` | Application client secret |
| `MS_GRAPH_SENDER_MAILBOXES` | Comma-, semicolon-, or newline-separated sender addresses |
| `MS_GRAPH_MAX_MESSAGES_PER_MINUTE` | Conservative message-rate setting; maximum 30 |
| `MS_GRAPH_MAX_RECIPIENTS_PER_MESSAGE` | To + CC + BCC ceiling; this API caps it at 500 |
| `MS_GRAPH_MAX_RECIPIENTS_PER_DAY` | Rolling recipient ceiling; maximum 10,000 |
| `MS_GRAPH_MAX_CONCURRENT_REQUESTS` | Concurrent Graph requests; maximum 20 |

For local Wrangler development, place values in the ignored `apps/app/.dev.vars`
file. For a deployed Worker, add the secrets with Wrangler after deployment:

```sh
bunx wrangler secret put MS_GRAPH_TENANT_ID
bunx wrangler secret put MS_GRAPH_CLIENT_ID
bunx wrangler secret put MS_GRAPH_CLIENT_SECRET
bunx wrangler secret put MS_GRAPH_SENDER_MAILBOXES
```

Set `MS_DEFAULT_PROVIDER=microsoft_graph` as a Worker `vars` value when Graph
should be the deployment's only environment fallback. For a Node deployment,
provide the same names through the process environment or the ignored local
`.env` file. Never commit development or production credentials.

Workspace provider settings take precedence. If a Graph settings row exists,
incomplete, disabled, or undecryptable workspace credentials do not fall back
to deployment secrets. `MS_DEFAULT_PROVIDER=microsoft_graph` makes Graph the
only environment fallback; a missing or invalid Graph configuration fails
closed rather than switching to another transport. See
[CONFIGURATION.md](CONFIGURATION.md) for deployment variables.

QTS MailFlare Portal production uses a dedicated Graph Sender registration and binds `STUDYTOMY_PORTAL_GRAPH_CLIENT_SECRET` from Cloudflare
Secrets Store as `MS_GRAPH_CLIENT_SECRET_STORE`. Its Exchange Online
`Application Mail.Send` role is organization-wide. In the default workspace,
`MS_GRAPH_TENANT_MAILBOXES=1` lets Exchange resolve and authorize sender mailboxes
across the tenant's domains, including domains absent from QTS MailFlare Portal.
Mailboxes still need to exist and be usable by Graph. Workspace credential
overrides and installations with this setting off continue to use a mailbox
allowlist. The production test form can select a sender and defaults to
`info@quadrate.lk`.

To list registered domains automatically in **Sending domains**, grant the sender
app Microsoft Graph's `Domain.Read.All` application permission and admin consent.
In tenant mailbox mode, the portal reads the live domain list for workspace
members with a Microsoft identity linked to the same tenant. Microsoft 365 reports
each domain's verification state. The portal does not create local domain
records or verify mailbox eligibility from the domain list.

Use **Test connection** to check Entra token acquisition. To verify Exchange sender
authorization, select **Live**, enter an address you control, and confirm the sender and
recipient in the **Send test email** dialog. For request-flow testing without provider
submission, use a Test API key or the dashboard's **Overview → Send test email** action.

## 4. Set up the sending domain in Microsoft 365

Create or add the domain in the Microsoft 365 admin center. For outbound Graph
sends, QTS MailFlare Portal does not generate DKIM keys, guess tenant-specific DNS
records, create Cloudflare Email Routing records, or change MX records.

- **SPF:** keep one SPF TXT record for the domain. Merge
  `include:spf.protection.outlook.com` into the existing record alongside every
  other authorized sender; do not publish a second `v=spf1` record. Microsoft's
  [SPF guidance](https://learn.microsoft.com/office365/enterprise/external-domain-name-dns-records)
  explains the required value and merge rule.
- **DKIM:** enable DKIM for the domain in Microsoft 365 and copy the exact two
  CNAME targets Microsoft supplies into your DNS provider. The targets are
  tenant- and domain-specific; Microsoft manages the keys and rotation. Follow
  the [Microsoft 365 DKIM guide](https://learn.microsoft.com/defender-office-365/email-authentication-dkim-configure).
- **DMARC:** publish and monitor a policy that matches your organization's
  rollout plan. Start with reporting if you need to identify remaining
  senders, then tighten enforcement when SPF/DKIM alignment is established.

Choose **Microsoft Graph / Microsoft 365** as the domain's sending transport.
The domain shows an external DNS status because Microsoft provides and checks
the tenant's records. Mailbox authorization is confirmed with the explicit test
email rather than a DNS lookup.

## 5. Message limits and delivery status

Graph sends support text and HTML, To/CC/BCC/Reply-To, display names, custom
`X-` headers, templates, scheduled sends, and inline/file attachments. The MIME
path is used when both text and HTML are present. The adapter does not add
QTS MailFlare Portal DKIM signatures or return-path headers.

- Each direct-send attachment must be **under 3 MiB**.
- The complete JSON or base64 MIME request must be **at most 4 MiB**, including
  encoding overhead. Larger files require Graph upload sessions, which this
  integration does not use because they involve broader mailbox write
  permissions and a multi-request send flow.
- The app's default governor is 10 messages/minute, 50 recipients/message,
  5,000 recipients per rolling day, and 2 concurrent requests. Limits are shared
  across the tenant as well as tracked per mailbox; changing sender mailboxes
  cannot increase tenant throughput. Exchange Online documents a ceiling of
  30 messages/minute and 10,000 recipients per mailbox per 24 hours, and tenant
  settings can be lower. See
  [Exchange Online limits](https://learn.microsoft.com/office365/servicedescriptions/exchange-online-service-description/exchange-online-limits).
- A Graph `202 Accepted` result is recorded as **sent/accepted**, not delivered.
  The provider does not give this integration a message ID or delivery-event
  callback, so the internal email ID remains the correlation key and no
  delivered, bounced, or complaint event is fabricated.
- Graph `429` responses use Microsoft's `Retry-After` delay. Read the
  [Graph throttling guidance](https://learn.microsoft.com/graph/throttling).
  Confirmed `400`, `401`, `403`, and `429` responses are classified separately.
  A network interruption or server error after submission is **unknown**: the
  message is not automatically retried or failed over because Exchange may have
  accepted it. Check the sender's Sent Items and Exchange message trace before
  manually resending.
- Set `expires_at` on time-sensitive messages such as OTPs. QTS MailFlare Portal
  checks it at acceptance and immediately before Graph submission; expired
  messages are not sent.

Transactional open and click tracking stay off by default for new domains. No
live Graph delivery is claimed by mocked tests; a real smoke send requires
authorized Entra/Exchange credentials and a designated recipient.

## Connect a Microsoft 365 administrator to a workspace

Workspace owners can open **Settings → Transports → Connect a Microsoft 365
administrator**. Microsoft handles sign-in in its own window. QTS MailFlare Portal
records the verified tenant, administrator identity, Entra directory roles, and
delegated scopes returned for this sign-in. This is a snapshot. Use **Verify
again with Microsoft** to check the current roles and scopes.

### Set up the sign-in application

1. In Microsoft Entra, register a single-tenant application for this connection.
   Add a **Web** redirect URI matching the one shown on the connection page:
   `https://your-deployment/v1/microsoft-365/callback`.
2. Add Microsoft Graph **delegated** `User.Read`. The app uses it to confirm
   the signed-in account with Graph. Approve the requested access according
   to your tenant's consent policy.
3. In the app manifest set `"groupMembershipClaims": "DirectoryRole"` so
   Microsoft emits the `wids` directory roles claim in the ID token.
   Sign in with an active Global, Exchange, Application, Cloud Application,
   or Privileged Role Administrator role. If you use Privileged Identity
   Management, activate the role before signing in.
4. Set `MS_M365_CONNECT_TENANT_ID` and `MS_M365_CONNECT_CLIENT_ID` in the
   deployment configuration. Set `MS_M365_CONNECT_CLIENT_SECRET` as a server
   secret. On Cloudflare use Wrangler secrets, and on Node use the process
   environment. The sign-in registration is tied to one tenant per deployment.

The connection stores the verification snapshot. Microsoft tokens, passwords,
and refresh tokens are excluded. A workspace owner can disconnect the workspace
to remove its snapshot. Review tenant consent in Microsoft Entra if you also
want to revoke the app's delegated access.

For outbound email, complete the separate Exchange mailbox authorization and
Microsoft Graph transport setup above. The delegated permission shown on the
connection page covers the administrator's profile. The sending transport uses
its own application credentials and mailbox scope.

Microsoft references: [Authorization code flow](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow),
[directory role claims](https://learn.microsoft.com/en-us/entra/identity/hybrid/connect/how-to-connect-fed-group-claims),
[Microsoft Graph profile permissions](https://learn.microsoft.com/en-us/graph/api/user-get?view=graph-rest-1.0).
