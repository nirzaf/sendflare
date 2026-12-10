# Microsoft Graph / Microsoft 365

Studytomy Portal can send transactional messages through Microsoft Graph using
Microsoft Entra application authentication and Exchange Online. The sender is
an Exchange mailbox that has been explicitly allowlisted in the workspace.

## 1. Register the application

Create a single-tenant app registration in Microsoft Entra ID. Record its
**Directory (tenant) ID** and **Application (client) ID**, then create a client
secret and copy its value into a secret manager. Studytomy Portal exchanges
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
  -DisplayName "Studytomy Portal Graph sender"

New-ManagementScope `
  -Name "Studytomy Portal Graph senders" `
  -RecipientRestrictionFilter "CustomAttribute15 -eq 'StudytomyGraphSend'"

New-ManagementRoleAssignment `
  -Name "Studytomy Portal scoped Mail.Send" `
  -App <enterprise-application-object-id> `
  -Role "Application Mail.Send" `
  -CustomResourceScope "Studytomy Portal Graph senders"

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

Use **Test connection** to check Entra token acquisition. It does not establish
Exchange permission to send from a mailbox. Use **Send test email** to send one
explicit live message to an address you control and verify Exchange
authorization. That action is a real email send.

## 4. Set up the sending domain in Microsoft 365

Create or add the domain in the Microsoft 365 admin center. For outbound Graph
sends, Studytomy Portal does not generate DKIM keys, guess tenant-specific DNS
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
Studytomy Portal DKIM signatures or return-path headers.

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
- Set `expires_at` on time-sensitive messages such as OTPs. Studytomy Portal
  checks it at acceptance and immediately before Graph submission; expired
  messages are not sent.

Transactional open and click tracking stay off by default for new domains. No
live Graph delivery is claimed by mocked tests; a real smoke send requires
authorized Entra/Exchange credentials and a designated recipient.
