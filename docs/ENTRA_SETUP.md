# Microsoft Entra setup for QTS MailFlare Portal

Use Azure CLI for Entra configuration and Exchange Online PowerShell for mailbox
authorization. Use the browser for interactive sign-in, MFA, and tenant consent
when required. All tenant-specific values below are placeholders. Commands assume
the Microsoft public cloud and a single-workspace deployment.

## Choose the registrations

| Registration | Purpose | Microsoft access |
| --- | --- | --- |
| QTS MailFlare Portal Dashboard Sign-in | Sign in and link Microsoft work accounts | OIDC scopes `openid profile email` |
| QTS MailFlare Portal Graph Sender | Send through Graph and list tenant domains | Exchange Online `Application Mail.Send` and Graph application `Domain.Read.All` for automatic domain discovery |
| QTS MailFlare Portal Microsoft 365 Connection (optional) | Verify a workspace administrator and record their claims and delegated scopes | OIDC plus Graph delegated `User.Read` |

Keep the Graph sender registration and credential separate. The optional
administrator connection can use a dedicated registration or reuse the dashboard
app as described below. It does not control dashboard access, mail delivery,
or the domains list.

## 1. Sign in to the intended tenant

Use Bash, Azure CLI, and PowerShell 7 with the `ExchangeOnlineManagement` module.
The administrator must be authorized to register applications, consent to
Microsoft Graph application permissions, and manage Exchange Application RBAC
as applicable. Activate any required Privileged Identity Management role before
sign-in. For an automated setup, verify the target tenant, intended mailbox
scope, and approved permissions before making changes. Reuse known application
IDs on subsequent runs. The creation commands below are for new registrations.

```bash
TENANT_ID='<entra-directory-id>'
PORTAL_ORIGIN='https://<portal-hostname>'
OWNER_UPN='<initial-owner-user-principal-name>'
az login --tenant "$TENANT_ID" --allow-no-subscriptions --output none
az account show --query '{tenant:tenantId,account:user.name}' --output table
```

For a terminal without browser integration, add `--use-device-code` if the
organization permits it. Complete Microsoft sign-in in the browser as the
administrator. If Conditional Access blocks device flow, use an approved
interactive sign-in from a compliant browser. In the Entra admin center, use
**Switch directory** and verify the directory before editing an application.
[Azure CLI interactive login](https://learn.microsoft.com/en-us/cli/azure/authenticate-azure-cli-interactively)

## 2. Configure Microsoft dashboard sign-in

```bash
OIDC_APP_ID=$(az ad app create \
  --display-name 'QTS MailFlare Portal Dashboard Sign-in' \
  --sign-in-audience AzureADMyOrg \
  --web-redirect-uris "$PORTAL_ORIGIN/v1/auth/oidc/callback" \
  --query appId --output tsv)
az ad sp create --id "$OIDC_APP_ID" --output none

OIDC_APP_OBJECT_ID=$(az ad app show --id "$OIDC_APP_ID" --query id --output tsv)
az rest --method patch \
  --url "https://graph.microsoft.com/v1.0/applications/$OIDC_APP_OBJECT_ID" \
  --body '{"groupMembershipClaims":"DirectoryRole"}' --output none

OWNER_OBJECT_ID=$(az ad user show --id "$OWNER_UPN" --query id --output tsv)
```

**Browser equivalent.** In **Entra ID → App registrations → New registration**,
select **Accounts in this organizational directory only**. Select **Web** and
enter the exact callback above. Under **Manifest**, set
`groupMembershipClaims` to `DirectoryRole` so the ID token carries the
`wids` claim. Find the initial owner's object ID under **Entra ID → Users**.
Review the redirect URI under **Authentication** and keep implicit token
issuance disabled. This project uses the server-side authorization code flow.
[Azure CLI app registration](https://learn.microsoft.com/en-us/cli/azure/ad/app) ·
[Microsoft ID token claims](https://learn.microsoft.com/en-us/entra/identity-platform/id-token-claims-reference)

| Portal setting | Value |
| --- | --- |
| `MS_PUBLIC_URL` | `<portal-origin>` with no trailing slash |
| `MS_OIDC_ISSUER` | `https://login.microsoftonline.com/<entra-directory-id>/v2.0` |
| `MS_OIDC_CLIENT_ID` | Sign-in application client ID |
| `MS_OIDC_CLIENT_SECRET_STORE` | Cloudflare Secrets Store binding described below |
| `MS_OWNER_EMAIL` | Approved initial owner email address |
| `MS_MICROSOFT_OWNER_OBJECT_ID` | Approved initial owner's Entra user object ID |
| `MS_REQUIRE_CLAIM_CODE` | `0` for the Microsoft-first setup used here |

On a fresh database, **Continue with Microsoft** creates the owner only when
the verified tenant and object ID match and the ID token includes an active
Global Administrator role. The portal binds the Microsoft identity to that
owner. On an existing instance, the current owner signs in using their
existing method, opens **Settings → Access → Link Microsoft account** within
ten minutes, and completes the Microsoft flow. Future sign-ins use the
existing tenant/object ID link and preserve the member's workspace role.
See [Authentication](AUTH.md).

## 3. Register the Graph sender and consent to domain reads

```bash
SENDER_APP_ID=$(az ad app create \
  --display-name 'QTS MailFlare Portal Graph Sender' \
  --sign-in-audience AzureADMyOrg --query appId --output tsv)
SENDER_SP_ID=$(az ad sp create --id "$SENDER_APP_ID" --query id --output tsv)

# This is Microsoft's public Graph application ID.
GRAPH_API_ID='00000003-0000-0000-c000-000000000000'
DOMAIN_ROLE_ID=$(az ad sp show --id "$GRAPH_API_ID" \
  --query "appRoles[?value=='Domain.Read.All' && contains(allowedMemberTypes, 'Application')].id | [0]" \
  --output tsv)
test -n "$DOMAIN_ROLE_ID" && az ad app permission add --id "$SENDER_APP_ID" \
  --api "$GRAPH_API_ID" --api-permissions "${DOMAIN_ROLE_ID}=Role"
az ad app permission list --id "$SENDER_APP_ID" --output json
# After reviewing the configured permissions and confirming only approved entries:
az ad app permission admin-consent --id "$SENDER_APP_ID"
az rest --method get \
  --url "https://graph.microsoft.com/v1.0/servicePrincipals/$SENDER_SP_ID/appRoleAssignments" \
  --query 'value[].{resource:resourceDisplayName,roleId:appRoleId}' --output table
```

The sender has no redirect URI. `az ad app permission add` configures the
permission request. Admin consent grants it. Compare the returned role ID with
`DOMAIN_ROLE_ID`. `admin-consent` applies to the registration's configured
permissions. If the sender has other requested scopes, review them before
consenting. During setup, the default ungranted delegated `User.Read` entry was
removed from the dedicated sender before granting consent.

**Browser equivalent.** Create a single-tenant registration without a redirect
URI. Go to **API permissions → Add a permission → Microsoft Graph → Application
permissions → Domain.Read.All**. For a dedicated sender with an unused,
ungranted `User.Read` entry, remove it from the configured list before consent.
Review the list, select **Grant admin consent**, and confirm **Granted for**
the intended tenant. In **Enterprise applications**, retrieve the sender's
service principal **Object ID**. Use that ID in Exchange. The registration's
object ID identifies a different object.
[Azure CLI consent](https://learn.microsoft.com/en-us/cli/azure/ad/app/permission) ·
[Graph list domains](https://learn.microsoft.com/en-us/graph/api/domain-list?view=graph-rest-1.0)

## 4. Authorize Exchange Online sending

Use PowerShell for Application RBAC. On a workstation where the module is
missing, install `ExchangeOnlineManagement` with `Install-Module
ExchangeOnlineManagement -Scope CurrentUser`. Sign in interactively with
`Connect-ExchangeOnline`. On a supported headless PowerShell session,
`Connect-ExchangeOnline -Device` uses browser approval.

```powershell
$senderAppId = '<sender-application-client-id>'
$senderSpId = '<sender-enterprise-application-object-id>'

Connect-ExchangeOnline -UserPrincipalName '<exchange-admin-upn>'
Get-ServicePrincipal -Identity $senderSpId
# Create the Exchange service principal only if it is absent.
New-ServicePrincipal -AppId $senderAppId -ObjectId $senderSpId `
  -DisplayName 'QTS MailFlare Portal Graph Sender'

Get-ManagementRoleAssignment -RoleAssignee $senderSpId -Role 'Application Mail.Send'
# Create this organization-wide assignment only for approved tenant-wide sending.
New-ManagementRoleAssignment -Name 'QTS MailFlare Portal tenant Mail.Send' `
  -App $senderSpId -Role 'Application Mail.Send'

Test-ServicePrincipalAuthorization -Identity $senderSpId -Resource '<first-sender-mailbox>'
Test-ServicePrincipalAuthorization -Identity $senderSpId -Resource '<sender-in-another-tenant-domain>'
Disconnect-ExchangeOnline -Confirm:$false
```

For a mailbox-only deployment, use a custom resource scope and the portal sender
allowlist. See [scoped mailbox setup](MICROSOFT_GRAPH.md#2-restrict-exchange-mailbox-access).
When expanding a previously scoped deployment to tenant-wide sending, inspect
the existing assignments, verify the new assignment against representative
mailboxes, then retire the superseded scoped assignment. Entra application mail
grants and Exchange Application RBAC are additive. This setup grants
`Application Mail.Send` in Exchange and reserves Microsoft Graph application
consent for domain reads. Check for unexpected Entra mail grants separately
because the Exchange test does not include them.
[Exchange Application RBAC](https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac) ·
[Connect to Exchange Online PowerShell](https://learn.microsoft.com/en-us/powershell/exchange/connect-to-exchange-online-powershell)

## 5. Store credentials and deploy

Use the existing Cloudflare account's Secrets Store, and select the correct
account and Worker configuration before running Wrangler. For an initial
credential, pipe the Azure CLI result directly to Wrangler. From the repository
root, run the following with shell tracing disabled. Confirm both destination
entries are absent before creating them. The Wrangler config must select the
intended Cloudflare account. The `--append` flag preserves existing Entra
credentials. If the pipe fails after creation, inspect credential metadata
before retrying so unused credentials can be identified and retired.

```bash
set +x
set -o pipefail
STORE_ID='<cloudflare-secrets-store-id>'
WRANGLER_CONFIG='<path-to-the-target-worker-config>'

az ad app credential reset --id "$OIDC_APP_ID" --append \
  --display-name 'QTS MailFlare Portal Worker sign-in' --years 1 --query password --output tsv |
  bunx --no-install wrangler secrets-store secret create "$STORE_ID" \
    --config "$WRANGLER_CONFIG" --name PORTAL_OIDC_CLIENT_SECRET --scopes workers --remote

az ad app credential reset --id "$SENDER_APP_ID" --append \
  --display-name 'QTS MailFlare Portal Worker Graph' --years 1 --query password --output tsv |
  bunx --no-install wrangler secrets-store secret create "$STORE_ID" \
    --config "$WRANGLER_CONFIG" --name PORTAL_GRAPH_CLIENT_SECRET --scopes workers --remote
```

In the browser, the equivalent is **App registrations → Certificates & secrets
→ New client secret**, followed by **Cloudflare → Secrets Store → Add secret**
with Workers scope. Transfer the secret **Value** directly to Cloudflare. The
Entra secret ID is metadata. Keep values out of chat, source control, command
arguments, logs, and build variables.

Add the following bindings to the configuration generated or consumed by
your deployment. In this repository, the hosted build generates them from
[`scripts/configure-production-worker.mjs`](../scripts/configure-production-worker.mjs).
Use the entry names chosen for your deployment. The CI token needs the account
**Secrets Store Write** permission to deploy Workers with these bindings.

```json
{
  "secrets_store_secrets": [
    {
      "binding": "MS_OIDC_CLIENT_SECRET_STORE",
      "store_id": "<cloudflare-secrets-store-id>",
      "secret_name": "PORTAL_OIDC_CLIENT_SECRET"
    },
    {
      "binding": "MS_GRAPH_CLIENT_SECRET_STORE",
      "store_id": "<cloudflare-secrets-store-id>",
      "secret_name": "PORTAL_GRAPH_CLIENT_SECRET"
    }
  ]
}
```

Set `MS_GRAPH_TENANT_ID` and `MS_GRAPH_CLIENT_ID` from the sender registration,
`MS_DEFAULT_PROVIDER=microsoft_graph`, and `MS_GRAPH_SENDER_MAILBOXES` to a
valid default test sender. Set `MS_GRAPH_TENANT_MAILBOXES=1` for the default
workspace of a single-workspace deployment with approved tenant-wide sending.
Automatic domain discovery uses this mode and a workspace member's Microsoft
identity linked to the same tenant. Leave the workspace Graph provider override
unset when using deployment credentials. A saved empty override can mask the
production credentials. Check that it contains no intentional settings before
removing it under **Settings → Transports → Microsoft Graph**.

Deploy via the configured Workers Builds workflow and confirm `/v1/health` reports
an operational service and healthy database. For rotation, append a replacement
Entra credential, bind the replacement from Secrets Store, deploy and verify,
then retire the old credential in Entra. Node deployments use the server process
secrets `MS_OIDC_CLIENT_SECRET` and `MS_GRAPH_CLIENT_SECRET`.
[Cloudflare Workers Secrets Store integration](https://developers.cloudflare.com/secrets-store/integrations/workers/) ·
[Azure CLI credentials](https://learn.microsoft.com/en-us/cli/azure/ad/app/credential)

## 6. Verify production

1. Sign in as the approved work account and verify ownership or membership in the
   intended workspace. For redirect errors, compare the browser origin,
   `MS_PUBLIC_URL`, and the registration's Web redirect URI character for character.
2. Open **Microsoft Graph → Test connection** and check for **Authentication
   verified**. This verifies token acquisition.
3. Open **Sending domains** as a linked Microsoft user. Compare the names with
   **Entra ID → Domain names**, including the initial domain and any unverified
   domains. Verify the default marker. Domain verification reflects Entra's
   records. Sending from any listed domain still requires an eligible Exchange
   mailbox. If the UI reports missing consent, check the enterprise
   application's assignments and allow time for token and permission changes
   to propagate.
4. Run an explicitly approved **Send Live test** from an eligible sender to a
   controlled recipient. For tenant-wide authorization, repeat with an approved
   sender in a different registered domain. Graph's HTTP 202 confirms acceptance.
   Check the recipient inbox or Exchange Admin Center **Mail flow → Message
   trace** to confirm delivery or diagnose a bounce. If the Exchange RBAC test
   succeeds while live sending returns a permissions error, allow propagation
   and retest before changing grants.
   [Graph sendMail](https://learn.microsoft.com/en-us/graph/api/user-sendmail?view=graph-rest-1.0) ·
   [Exchange message trace](https://learn.microsoft.com/en-us/exchange/monitoring/trace-an-email-message/message-trace-modern-eac)

## Optional Microsoft 365 administrator connection

The portal uses the dedicated registration when the three
`MS_M365_CONNECT_*` credentials are configured. To reuse the dashboard sign-in
app as a fallback, leave `MS_M365_CONNECT_TENANT_ID`,
`MS_M365_CONNECT_CLIENT_ID`, and `MS_M365_CONNECT_CLIENT_SECRET` unset. Set
`MS_M365_CONNECT_USE_OIDC=1` and redeploy. A partially configured dedicated app
prevents fallback. The shared app uses the existing single-tenant `MS_OIDC_*`
configuration and credential, including its Secrets Store binding when present.

In Entra **Authentication**, add `$PORTAL_ORIGIN/v1/microsoft-365/callback`
as a Web redirect URI alongside `$PORTAL_ORIGIN/v1/auth/oidc/callback`. Keep
`groupMembershipClaims` set to `DirectoryRole` and configure Microsoft Graph
delegated `User.Read` on the dashboard app. Use its client ID in the permission
command below. The connection flow requests that scope at sign-in.

For a dedicated app, repeat the dashboard CLI registration step with a separate display name and
`$PORTAL_ORIGIN/v1/microsoft-365/callback`. Apply the same `DirectoryRole`
manifest setting. Resolve and configure the Graph delegated scope using the
registration's own client ID.

```bash
CONNECTION_APP_ID='<administrator-connection-application-client-id>'
USER_READ_SCOPE_ID=$(az ad sp show --id "$GRAPH_API_ID" \
  --query "oauth2PermissionScopes[?value=='User.Read'].id | [0]" --output tsv)
test -n "$USER_READ_SCOPE_ID" && az ad app permission add --id "$CONNECTION_APP_ID" \
  --api "$GRAPH_API_ID" --api-permissions "${USER_READ_SCOPE_ID}=Scope"
```

Set `MS_M365_CONNECT_TENANT_ID` and `MS_M365_CONNECT_CLIENT_ID`. Provide
`MS_M365_CONNECT_CLIENT_SECRET` as a server secret. This optional flow reads
a direct secret string, so use a Worker secret or the Node process environment.
In Entra, the browser equivalent is **API permissions → Microsoft Graph →
Delegated permissions → User.Read** on that registration. Follow the tenant's
consent policy. As workspace owner, open **Microsoft 365**, sign in as an
administrator with an active supported role, and verify the displayed tenant,
administrator identity, Entra roles, and delegated scopes. Use **Verify again
with Microsoft** to refresh the snapshot.
[Administrator connection details](MICROSOFT_GRAPH.md)

### Verify the fallback in a private window

1. Close any existing private windows to start without a portal or Microsoft
   session. Open a new private window and visit
   `<portal-origin>/app/microsoft-365`. Check that the portal redirects to its
   sign-in page.
2. Select **Continue with Microsoft**. Sign in with a work account already
   linked to the portal workspace owner and with an active supported Entra
   administrator role. Complete Microsoft authentication and confirm the
   browser returns to the signed-in portal.
3. On **Connect Microsoft 365**, select **Continue with Microsoft** for a new
   connection or **Verify again with Microsoft** for an existing one. Select
   the tenant administrator and follow your tenant's consent policy if Microsoft
   prompts for profile access.
4. Confirm the portal reports **Microsoft 365 is connected to this workspace**
   and the **Verified** timestamp reflects this attempt. A previously saved
   connection can still appear after an unsuccessful attempt.
5. Under **Verified identity claims**, compare the **Application ID** with
   `MS_OIDC_CLIENT_ID` or the dashboard registration's **Application (client)
   ID** in Entra. The match confirms the dashboard fallback handled the
   connection. Under **Roles and granted permissions**, confirm the expected
   administrator role and delegated `User.Read` scope.
