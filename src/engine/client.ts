import type { CompareRequest, WorkerResponse } from './protocol'

export interface CompareEngine {
  prepare(): Promise<void>
  compare(
    left: Uint8Array,
    right: Uint8Array,
    options: { author: string; detectMoves: boolean; trackFormatting: boolean },
  ): Promise<Uint8Array>
}

const PREPARE_TIMEOUT_MS = 90_000
const COMPARE_TIMEOUT_MS = 120_000

function assetUrl(path: string): string {
  const base = import.meta.env.BASE_URL || '/'
  return new URL(path.replace(/^\//, ''), new URL(base, window.location.origin)).href
}

class BrowserWorkerEngine implements CompareEngine {
  private worker: Worker
  private pending = new Map<string, { resolve: (value: WorkerResponse) => void; reject: (error: Error) => void }>()
  private seq = 0
  private wasmBasePath = assetUrl('wasm/')

  constructor() {
    this.worker = new Worker(assetUrl('redline-worker.js'), { type: 'module' })
    this.worker.onmessage = (event: MessageEvent<WorkerResponse>) => {
      const pending = this.pending.get(event.data.id)
      if (!pending) return
      this.pending.delete(event.data.id)
      pending.resolve(event.data)
    }
    this.worker.onerror = (event) => {
      const error = new Error(event.message || 'Redline worker failed')
      for (const pending of this.pending.values()) pending.reject(error)
      this.pending.clear()
    }
  }

  private request(
    payload: CompareRequest | { id: string; type: 'prepare' },
    timeoutMs: number,
  ): Promise<WorkerResponse> {
    return new Promise((resolve, reject) => {
      const timer = window.setTimeout(() => {
        this.pending.delete(payload.id)
        reject(new Error(`Comparison engine timed out during ${payload.type}.`))
      }, timeoutMs)
      this.pending.set(payload.id, {
        resolve: (value) => {
          window.clearTimeout(timer)
          resolve(value)
        },
        reject: (error) => {
          window.clearTimeout(timer)
          reject(error)
        },
      })
      const message = { ...payload, wasmBasePath: this.wasmBasePath }
      if (payload.type === 'compare') {
        const left = payload.left.slice()
        const right = payload.right.slice()
        this.worker.postMessage({ ...message, left, right }, [left.buffer, right.buffer])
      } else {
        this.worker.postMessage(message)
      }
    })
  }

  async prepare(): Promise<void> {
    const id = `prep-${++this.seq}`
    const response = await this.request({ id, type: 'prepare' }, PREPARE_TIMEOUT_MS)
    if (!response.ok) throw new Error(response.error)
  }

  async compare(
    left: Uint8Array,
    right: Uint8Array,
    options: { author: string; detectMoves: boolean; trackFormatting: boolean },
  ): Promise<Uint8Array> {
    const id = `cmp-${++this.seq}`
    const response = await this.request(
      {
        id,
        type: 'compare',
        left,
        right,
        author: options.author,
        detectMoves: options.detectMoves,
        trackFormatting: options.trackFormatting,
      },
      COMPARE_TIMEOUT_MS,
    )
    if (!response.ok || !response.bytes) throw new Error(response.ok ? 'Comparison returned no document' : response.error)
    return response.bytes
  }
}

let browserEngine: BrowserWorkerEngine | null = null

export function getBrowserEngine(): CompareEngine {
  if (!browserEngine) browserEngine = new BrowserWorkerEngine()
  return browserEngine
}

export async function createNodeEngine(): Promise<CompareEngine> {
  const { initialize, docxDiffCompare } = await import('docxodus/core')
  await initialize()
  return {
    async prepare() {},
    async compare(left, right, options) {
      return docxDiffCompare(left, right, {
        authorForRevisions: options.author,
        detectMoves: options.detectMoves,
        trackBlockFormatChanges: options.trackFormatting,
        preAcceptInputRevisions: true,
        deterministic: false,
        dateTimeForRevisions: new Date().toISOString().replace(/\.\d{3}Z$/, 'Z'),
      })
    },
  }
}
