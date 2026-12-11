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
  MS_REQUIRE_CLAIM_CODE: '1',
}
config.assets.run_worker_first = [...new Set(['/', ...config.assets.run_worker_first])]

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
