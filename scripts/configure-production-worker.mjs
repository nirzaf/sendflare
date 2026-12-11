import { readFileSync, writeFileSync } from 'node:fs'
import { scopeQueueNames } from './instance-names.mjs'

const serverDir = new URL('../apps/app/.output-cf/server/', import.meta.url)
const config = JSON.parse(readFileSync(new URL('wrangler.json', serverDir), 'utf8'))
const workerName = 'studytomy-mailservice'
const hostname = 'mail-api.quadrate.lk'
const compactId = /^[0-9a-f]{32}$/i
const uuid = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i

function requireId(variable, pattern) {
  const value = process.env[variable]?.trim()
  if (!value || !pattern.test(value)) throw new Error(`Set a valid ${variable} for production.`)
  return value
}

config.name = workerName
config.account_id = requireId('CLOUDFLARE_ACCOUNT_ID', compactId)
config.workers_dev = false
config.preview_urls = false
config.keep_vars = true
config.routes = [{ pattern: hostname, custom_domain: true, zone_name: 'quadrate.lk' }]
config.vars = {
  ...config.vars,
  MS_PUBLIC_URL: `https://${hostname}`,
  MS_DEFAULT_PROVIDER: 'microsoft_graph',
  MS_GRAPH_TENANT_ID: '53b078b5-0f9c-4535-aca0-ab264c7a2a62',
  MS_GRAPH_CLIENT_ID: '363ee807-b9f8-4483-9c54-f89075ded377',
  MS_GRAPH_SENDER_MAILBOXES: 'info@quadrate.lk',
  MS_GRAPH_TENANT_MAILBOXES: '1',
  MS_REQUIRE_CLAIM_CODE: '0',
  MS_OWNER_EMAIL: 'info@quadrate.lk',
  MS_MICROSOFT_OWNER_OBJECT_ID: 'a3181221-f163-42e6-b565-1ccf91dfa29a',
  MS_M365_CONNECT_USE_OIDC: '1',
  MS_OIDC_ISSUER: 'https://login.microsoftonline.com/53b078b5-0f9c-4535-aca0-ab264c7a2a62/v2.0',
  MS_OIDC_CLIENT_ID: '5fd3967f-aadf-41f4-9876-e4d137fccc88',
}
config.secrets_store_secrets = [
  ...(config.secrets_store_secrets ?? []),
  {
    binding: 'MS_GRAPH_CLIENT_SECRET_STORE',
    store_id: '3b2ae50054ad4d84bf717e3b84844b14',
    secret_name: 'STUDYTOMY_PORTAL_GRAPH_CLIENT_SECRET',
  },
  {
    binding: 'MS_OIDC_CLIENT_SECRET_STORE',
    store_id: '3b2ae50054ad4d84bf717e3b84844b14',
    secret_name: 'STUDYTOMY_PORTAL_OIDC_CLIENT_SECRET',
  },
]
config.assets.run_worker_first = [
  ...new Set(['/', '/setup', '/setup/', ...config.assets.run_worker_first]),
]

// Reuse the resources already bound to the live Worker.
scopeQueueNames(config)
const db = config.d1_databases.find(({ binding }) => binding === 'DB')
const bucket = config.r2_buckets.find(({ binding }) => binding === 'BUCKET')
if (!db || !bucket) throw new Error('Production requires the DB and BUCKET bindings.')
db.database_name = workerName
db.database_id = requireId('MS_PRODUCTION_D1_ID', uuid)
bucket.bucket_name = workerName
for (const namespace of config.kv_namespaces) {
  namespace.id = requireId(`MS_PRODUCTION_${namespace.binding}_KV_ID`, compactId)
}
delete config.send_email
delete config.analytics_engine_datasets

writeFileSync(
  new URL('wrangler.production.json', serverDir),
  `${JSON.stringify(config, null, 2)}\n`,
)
