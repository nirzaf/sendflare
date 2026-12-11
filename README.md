# Cloudflare Mail Portal via Microsoft Graph API

A self-hosted transactional email API and dashboard for Microsoft 365. The app runs on
Cloudflare Workers and submits mail through Microsoft Graph `sendMail` using Exchange
Online application permissions.

[Sending reference](docs/SENDING.md) · [Upstream MailySend](https://github.com/GagnDeep/mailysend)

## Local development

Use **Bun 1.4.5** and **Node.js 24**.

```bash
bun install --frozen-lockfile
bun run dev
```

Open [localhost:8917](http://localhost:8917/). On a fresh local instance, use `/setup`
to create an owner passkey. For a built Node server with SQLite, run
`bun run build:node && bun run start`. To exercise Cloudflare bindings locally, run
`bun run --filter @mailysend/app preview`.

| Task | Command |
| --- | --- |
| Lint, typecheck, and run tests | `bun run verify` |
| Run the test suite | `bun run test` |
| Generate and embed database migrations | `bun run db:generate` |
| Build the Worker and static assets | `bun run build:cf` |

## Microsoft configuration

[Microsoft Entra setup runbook](docs/ENTRA_SETUP.md) covers terminal and browser setup.

1. Set `MS_PUBLIC_URL` to the deployment’s HTTPS origin. For dashboard sign-in,
   register a single-tenant Entra **Web** application with
   `<origin>/v1/auth/oidc/callback` and configure `MS_OIDC_*`. The hosted deployment
   uses Microsoft sign-in for initial owner setup. [Authentication](docs/AUTH.md)
2. To reuse the dashboard app for **Connect Microsoft 365**, add the Web callback
   `<origin>/v1/microsoft-365/callback`, enable directory role claims and delegated
   `User.Read`, and set `MS_M365_CONNECT_USE_OIDC=1`. Leave the three dedicated
   connection settings unset. In a private window, sign in with Microsoft, open
   **Connect Microsoft 365**, and verify that the connection timestamp updates
   and its application ID matches the dashboard app.
   [Private-window verification](docs/ENTRA_SETUP.md#verify-the-fallback-in-a-private-window)
3. Create a separate Entra application for Graph delivery. Assign Exchange Online
   `Application Mail.Send` with the intended mailbox scope. Set
   `MS_GRAPH_TENANT_ID`, `MS_GRAPH_CLIENT_ID`, and the client secret or its Secrets
   Store binding. Configure the sender list, or enable `MS_GRAPH_TENANT_MAILBOXES=1`
   for the default workspace in a single-workspace deployment. Exchange must
   authorize each sender. [Graph setup](docs/MICROSOFT_GRAPH.md)
4. Open **Microsoft Graph** in the dashboard and use **Test connection** to verify Entra token
   acquisition. Use **Send Live test** to verify Graph accepts a message.
   Check the inbox or Exchange message trace for delivery. [Environment variables and bindings](docs/CONFIGURATION.md)

## Send an email

Create a Test API key in **API Keys**. Set `MAIL_API_URL` to your instance origin and
`MAIL_API_KEY` to the key. Use a sender from a domain configured for that instance.

```bash
curl --fail-with-body "$MAIL_API_URL/v1/emails" \
  -H "Authorization: Bearer $MAIL_API_KEY" \
  -H "Content-Type: application/json" \
  --data '{"from":"sender@example.com","to":["recipient@example.net"],"subject":"API test","text":"Hello"}'
```

Test keys simulate sending. Live keys submit through the configured transport. The
API returns an internal message ID for `GET /v1/emails/{id}`. Graph’s `202 Accepted`
confirms provider acceptance. [Sending reference](docs/SENDING.md)

## Cloudflare deployment

For a new Cloudflare instance, provision the bindings in
[apps/app/wrangler.jsonc](apps/app/wrangler.jsonc) and follow the
[Workers deployment guide](docs/CONFIGURATION.md#workers-builds).

The hosted Worker deploys automatically on pushes to `main`. The production build uses `bun run build:cf:production` for a Wrangler
dry run. The deployment token needs **Account Secrets Store Write** to bind the
Entra and Graph credentials. Verify a release at `<origin>/v1/health`.
[Production build config](scripts/configure-production-worker.mjs) · [CI workflow](.github/workflows/ci.yml)

## Code map

| Path | Responsibility |
| --- | --- |
| `apps/app` | TanStack Start and React dashboard, Hono API, queue consumers |
| `packages/db` | Drizzle schema and D1/SQLite migrations |
| `packages/providers` | Microsoft Graph and other transport adapters |
| `packages/platform` | Workers and Node runtime adapters |
| `cli` and `sdks` | CLI and client libraries |

Cloudflare uses D1 for relational data, Queues for asynchronous work, R2 for blobs,
KV for caching and suppressions, and Durable Objects for coordination and rate limits.

[Contributing](CONTRIBUTING.md) · [MIT license](LICENSE)
