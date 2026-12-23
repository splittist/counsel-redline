export type PreCleanMode = 'none' | 'accept' | 'reject'

export type Confidence = 'high' | 'medium' | 'low'

export interface UploadedDoc {
  id: string
  name: string
  relativePath: string
  size: number
  lastModified: number
  bytes: Uint8Array
  title?: string
  author?: string
  firstHeading?: string
}

export interface ComparisonJob {
  id: string
  baseFileId: string
  revisedFileId: string
  outputFilename: string
  preCleanBase: PreCleanMode
  preCleanRevised: PreCleanMode
  author: string
  group?: string
  notes?: string
  matchConfidence?: Confidence
  matchReason?: string
}

export interface RecipeFile {
  version: 1
  comparisons: Array<{
    baseFileId: string
    revisedFileId: string
    outputFilename: string
    preCleanBase: PreCleanMode
    preCleanRevised: PreCleanMode
    author: string
    group?: string
    notes?: string
  }>
}

export interface SetManifestFile {
  id: string
  filename: string
  relativePath: string
  size: number
  lastModified: string
  title?: string
  author?: string
  firstHeading?: string
}

export interface SetManifest {
  kind: 'counsel-redline-set-manifest'
  version: 1
  generatedAt: string
  fileCount: number
  files: SetManifestFile[]
}

export interface CommentRichRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
}

export interface ParsedComment {
  id: string
  paraId: string
  durableId?: string
  parentParaId?: string
  author: string
  initials?: string
  date?: string
  dateUtc?: string
  resolved: boolean
  text: string
  richText: CommentRichRun[]
  excerpt: string
}

export interface CommentThread {
  root: ParsedComment
  replies: ParsedComment[]
}

export interface CommentSnapshot {
  comments: ParsedComment[]
  threads: CommentThread[]
  hasCommentsPart: boolean
  hasExtended: boolean
  hasIds: boolean
  hasExtensible: boolean
}

export type CommentChangeKind =
  | 'added'
  | 'deleted'
  | 'edited'
  | 'reply-added'
  | 'resolved'
  | 'reopened'

export interface CommentChange {
  kind: CommentChangeKind
  author: string
  timestamp?: string
  text: string
  previousText?: string
  richText: CommentRichRun[]
  excerpt: string
  threadAuthor?: string
  resolved?: boolean
}

export interface CommentDiffReport {
  baseName: string
  revisedName: string
  generatedAt: string
  summary: {
    added: number
    deleted: number
    edited: number
    repliesAdded: number
    resolved: number
    reopened: number
    unchanged: number
  }
  changes: CommentChange[]
}

export interface RevisionMetrics {
  insertions: number
  deletions: number
  moves: number
  formatChanges: number
  commentChanges: number
}

export interface PairResult {
  jobId: string
  outputFilename: string
  redline: Uint8Array
  metrics: RevisionMetrics
  commentReport: CommentDiffReport
  warnings: string[]
}

export interface LlmSettings {
  provider: 'openai-compatible' | 'anthropic'
  baseUrl: string
  apiKey: string
  model: string
  persist: 'local' | 'session'
}

export interface AppSettings {
  author: string
  suppressFormatting: boolean
  includeMetadataInManifest: boolean
  includeCommentReportsInZip: boolean
  defaultPreCleanBase: PreCleanMode
  defaultPreCleanRevised: PreCleanMode
}
