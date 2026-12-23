export interface CompareRequest {
  id: string
  type: 'compare'
  left: Uint8Array
  right: Uint8Array
  author: string
  detectMoves: boolean
  trackFormatting: boolean
}

export interface PrepareRequest {
  id: string
  type: 'prepare'
}

export type WorkerRequest = CompareRequest | PrepareRequest

export interface WorkerSuccess {
  id: string
  ok: true
  bytes?: Uint8Array
}

export interface WorkerFailure {
  id: string
  ok: false
  error: string
}

export type WorkerResponse = WorkerSuccess | WorkerFailure
