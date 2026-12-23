import { cpSync, existsSync, mkdirSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const src = resolve(root, 'node_modules/docxodus/dist/wasm')
const dest = resolve(root, 'public/wasm')

if (!existsSync(src)) {
  console.warn('docxodus WASM assets are not installed yet; skip copy')
  process.exit(0)
}

mkdirSync(dest, { recursive: true })
cpSync(src, dest, { recursive: true })
console.log('Copied docxodus WASM assets to public/wasm')
