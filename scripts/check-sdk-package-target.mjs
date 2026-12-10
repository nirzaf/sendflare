import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const packageDirectory = fileURLToPath(new URL('../packages/sdk-node', import.meta.url))
const publishDirectory = join(packageDirectory, '.publish')

if (resolve(process.cwd()) !== publishDirectory) {
  console.error(
    'Prepare the built SDK package first with `bun run verify:package`, then publish packages/sdk-node/.publish.',
  )
  process.exit(1)
}
