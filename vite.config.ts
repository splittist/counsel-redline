import { cpSync, existsSync, mkdirSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig, type Plugin } from 'vite'

const root = dirname(fileURLToPath(import.meta.url))

function copyDocxodusWasm(): Plugin {
  const copy = () => {
    const src = resolve(root, 'node_modules/docxodus/dist/wasm')
    const dest = resolve(root, 'public/wasm')
    if (!existsSync(src)) {
      throw new Error(`docxodus WASM assets not found at ${src}`)
    }
    mkdirSync(dest, { recursive: true })
    cpSync(src, dest, { recursive: true })
  }

  return {
    name: 'copy-docxodus-wasm',
    buildStart: copy,
    configureServer: copy,
  }
}

export default defineConfig({
  plugins: [react(), copyDocxodusWasm()],
  worker: {
    format: 'es',
  },
  optimizeDeps: {
    exclude: ['docxodus'],
  },
  server: {
    host: '127.0.0.1',
    port: 5173,
  },
  preview: {
    host: '127.0.0.1',
    port: 4173,
  },
})
