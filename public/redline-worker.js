// Docxodus WASM comparison worker.
// Use addEventListener rather than assigning self.onmessage. The .NET browser
// runtime treats a worker with importScripts and a set onmessage handler as a
// non-sidecar context, and dotnet.create() then never resolves.
let runtime = null
let initPromise = null

function wasmBasePath(explicit) {
  if (explicit) return explicit.endsWith('/') ? explicit : `${explicit}/`
  return new URL('/wasm/', self.location.origin).href
}

async function ensureReady(explicitPath) {
  if (runtime) return
  if (!initPromise) {
    initPromise = (async () => {
      const base = wasmBasePath(explicitPath)
      const mod = await import(`${base}_framework/dotnet.js`)
      const { getAssemblyExports, getConfig } = await mod.dotnet.withDiagnosticTracing(false).create()
      const config = getConfig()
      const exports = await getAssemblyExports(config.mainAssemblyName)
      runtime = exports.DocxodusWasm
      if (!runtime?.DocxDiffBridge?.Compare) {
        throw new Error('DocxDiff is unavailable in this Docxodus runtime.')
      }
    })().catch((error) => {
      initPromise = null
      runtime = null
      throw error
    })
  }
  await initPromise
}

function toUint8Array(bytes) {
  if (bytes instanceof Uint8Array) return bytes.slice()
  return new Uint8Array(bytes)
}

self.addEventListener('message', async (event) => {
  const request = event.data
  try {
    await ensureReady(request.wasmBasePath)
    if (request.type === 'prepare') {
      self.postMessage({ id: request.id, ok: true })
      return
    }
    if (request.type !== 'compare') {
      throw new Error(`Unknown worker request: ${request.type}`)
    }
    const settings = JSON.stringify({
      authorForRevisions: request.author || 'Counsel',
      detectMoves: request.detectMoves !== false,
      trackBlockFormatChanges: Boolean(request.trackFormatting),
      preAcceptInputRevisions: true,
      deterministic: false,
      dateTimeForRevisions: new Date().toISOString().replace(/\.\d{3}Z$/, 'Z'),
    })
    const result = runtime.DocxDiffBridge.Compare(request.left, request.right, settings)
    if (!result || result.length === 0) {
      throw new Error('DocxDiff comparison returned an empty document.')
    }
    const copy = toUint8Array(result)
    self.postMessage({ id: request.id, ok: true, bytes: copy }, [copy.buffer])
  } catch (error) {
    self.postMessage({
      id: request.id,
      ok: false,
      error: error instanceof Error ? error.message : String(error),
    })
  }
})
