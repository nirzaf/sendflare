import { cpSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const PACKAGE_DIR = fileURLToPath(new URL('../packages/sdk-node', import.meta.url))
const PUBLISH_DIR = join(PACKAGE_DIR, '.publish')
const manifest = JSON.parse(readFileSync(join(PACKAGE_DIR, 'package.json'), 'utf8'))
const publishExports = manifest.publishConfig?.exports

if (!publishExports) {
  throw new Error('packages/sdk-node/package.json has no publishConfig.exports to stage')
}

const publishManifest = structuredClone(manifest)
publishManifest.exports = publishExports
delete publishManifest.scripts
delete publishManifest.devDependencies
delete publishManifest.publishConfig.exports

rmSync(PUBLISH_DIR, { recursive: true, force: true })
mkdirSync(PUBLISH_DIR, { recursive: true })
writeFileSync(join(PUBLISH_DIR, 'package.json'), `${JSON.stringify(publishManifest, null, 2)}\n`)

for (const file of ['dist', 'README.md', 'LICENSE']) {
  const source = join(PACKAGE_DIR, file)
  if (!existsSync(source)) throw new Error(`Missing ${source}. Build the SDK first.`)
  cpSync(source, join(PUBLISH_DIR, file), { recursive: true })
}

console.log(`Prepared SDK package at ${PUBLISH_DIR}`)
