import type { ComparisonJob, Confidence, PreCleanMode, UploadedDoc } from '../types'

const VERSION_RE = /(?:^|[_\-\s.])(?:v|ver|version)?\s*(\d+)(?:[_\-\s.]|$)/i
const DATE_RE = /(20\d{2}[-_.]?\d{2}[-_.]?\d{2}|\d{1,2}[-_.]\d{1,2}[-_.]20\d{2})/
const ROLE_TOKENS = ['clean', 'markup', 'redline', 'blackline', 'draft', 'executed', 'signed', 'final', 'revised', 'original', 'compare']

export interface MatchSuggestion {
  baseFileId: string
  revisedFileId: string
  confidence: Confidence
  reason: string
  score: number
}

function stem(name: string): string {
  return name
    .replace(/\.docx$/i, '')
    .replace(/[_\-.]+/g, ' ')
    .replace(DATE_RE, ' ')
    .replace(/\bv(?:er|ersion)?\s*\d+\b/gi, ' ')
    .replace(/\b\d+\b/g, ' ')
    .replace(new RegExp(`\\b(?:${ROLE_TOKENS.join('|')})\\b`, 'gi'), ' ')
    .replace(/[^a-z0-9]+/gi, ' ')
    .trim()
    .toLowerCase()
}

function tokens(name: string): string[] {
  return stem(name).split(/\s+/).filter(Boolean)
}

function jaccard(a: string[], b: string[]): number {
  const left = new Set(a)
  const right = new Set(b)
  if (left.size === 0 && right.size === 0) return 0
  let inter = 0
  for (const token of left) if (right.has(token)) inter += 1
  return inter / new Set([...left, ...right]).size
}

function versionOf(name: string): number | null {
  const match = name.match(/(?:^|[_\-\s.])v(?:er|ersion)?\s*(\d+)/i) ?? name.match(VERSION_RE)
  return match ? Number(match[1]) : null
}

function dateOf(name: string): string | null {
  const match = name.match(DATE_RE)
  return match ? match[1].replace(/[_.]/g, '-') : null
}

function roleScore(name: string): number {
  const lower = name.toLowerCase()
  if (/\b(clean|original|base)\b/.test(lower)) return 0
  if (/\b(markup|redline|blackline|revised|draft)\b/.test(lower)) return 2
  if (/\b(final|executed|signed)\b/.test(lower)) return 3
  return 1
}

function headingSimilarity(a?: string, b?: string): number {
  if (!a || !b) return 0
  return jaccard(tokens(a), tokens(b))
}

export function scorePair(base: UploadedDoc, revised: UploadedDoc): MatchSuggestion | null {
  if (base.id === revised.id) return null
  const nameScore = jaccard(tokens(base.name), tokens(revised.name))
  const pathScore = jaccard(tokens(base.relativePath), tokens(revised.relativePath))
  const titleScore = headingSimilarity(base.title || base.firstHeading, revised.title || revised.firstHeading)
  const vBase = versionOf(base.name)
  const vRev = versionOf(revised.name)
  const dBase = dateOf(base.name)
  const dRev = dateOf(revised.name)

  let orderedBase = base
  let orderedRevised = revised
  const reasons: string[] = []

  if (vBase != null && vRev != null && vBase !== vRev) {
    if (vBase > vRev) {
      orderedBase = revised
      orderedRevised = base
    }
    reasons.push(`version ${Math.min(vBase, vRev)} → ${Math.max(vBase, vRev)}`)
  } else if (dBase && dRev && dBase !== dRev) {
    if (dBase > dRev) {
      orderedBase = revised
      orderedRevised = base
    }
    reasons.push('filename dates')
  } else if (roleScore(base.name) !== roleScore(revised.name)) {
    if (roleScore(base.name) > roleScore(revised.name)) {
      orderedBase = revised
      orderedRevised = base
    }
    reasons.push('clean/markup tokens')
  } else if (base.lastModified !== revised.lastModified) {
    if (base.lastModified > revised.lastModified) {
      orderedBase = revised
      orderedRevised = base
    }
    reasons.push('file timestamps')
  }

  let score = Math.max(nameScore, pathScore) * 0.7 + titleScore * 0.3
  if (vBase != null && vRev != null && Math.abs(vBase - vRev) === 1) score += 0.25
  if (vBase != null && vRev != null && vBase !== vRev) score += 0.1
  if (stem(base.name) && stem(base.name) === stem(revised.name)) score += 0.35
  if (titleScore >= 0.8) score += 0.1

  if (score < 0.45) return null

  const confidence: Confidence = score >= 0.9 ? 'high' : score >= 0.65 ? 'medium' : 'low'
  return {
    baseFileId: orderedBase.id,
    revisedFileId: orderedRevised.id,
    confidence,
    reason: reasons.join(', ') || 'filename similarity',
    score,
  }
}

export function suggestMatches(files: UploadedDoc[]): MatchSuggestion[] {
  const suggestions: MatchSuggestion[] = []
  for (let i = 0; i < files.length; i += 1) {
    for (let j = i + 1; j < files.length; j += 1) {
      const scored = scorePair(files[i], files[j])
      if (scored) suggestions.push(scored)
    }
  }
  suggestions.sort((a, b) => b.score - a.score)

  const used = new Set<string>()
  const chosen: MatchSuggestion[] = []
  for (const suggestion of suggestions) {
    const key = `${suggestion.baseFileId}->${suggestion.revisedFileId}`
    if (used.has(key)) continue
    // Prefer consecutive versions; still allow one file to appear in multiple pairs
    // when scores are high, because cumulative recipes need v1→v3 as well as v2→v3.
    chosen.push(suggestion)
    used.add(key)
  }
  return chosen
}

export function defaultOutputName(base: UploadedDoc, revised: UploadedDoc): string {
  const left = base.name.replace(/\.docx$/i, '')
  const right = revised.name.replace(/\.docx$/i, '')
  return `${left}_vs_${right}_redline.docx`
}

export function jobsFromSuggestions(
  files: UploadedDoc[],
  suggestions: MatchSuggestion[],
  defaults: { author: string; preCleanBase: PreCleanMode; preCleanRevised: PreCleanMode },
): ComparisonJob[] {
  const byId = new Map(files.map((file) => [file.id, file]))
  return suggestions.map((suggestion) => {
    const base = byId.get(suggestion.baseFileId)!
    const revised = byId.get(suggestion.revisedFileId)!
    return {
      id: crypto.randomUUID(),
      baseFileId: suggestion.baseFileId,
      revisedFileId: suggestion.revisedFileId,
      outputFilename: defaultOutputName(base, revised),
      preCleanBase: defaults.preCleanBase,
      preCleanRevised: defaults.preCleanRevised,
      author: defaults.author,
      matchConfidence: suggestion.confidence,
      matchReason: suggestion.reason,
      group: stem(base.name) || undefined,
    }
  })
}

export function consecutiveAndCumulative(files: UploadedDoc[]): MatchSuggestion[] {
  const groups = new Map<string, UploadedDoc[]>()
  for (const file of files) {
    const key = stem(file.name) || file.name.toLowerCase()
    const list = groups.get(key) ?? []
    list.push(file)
    groups.set(key, list)
  }
  const suggestions: MatchSuggestion[] = []
  for (const group of groups.values()) {
    const ordered = [...group].sort((a, b) => {
      const va = versionOf(a.name)
      const vb = versionOf(b.name)
      if (va != null && vb != null && va !== vb) return va - vb
      return a.lastModified - b.lastModified
    })
    if (ordered.length < 2) continue
    for (let i = 0; i < ordered.length - 1; i += 1) {
      suggestions.push({
        baseFileId: ordered[i].id,
        revisedFileId: ordered[i + 1].id,
        confidence: 'high',
        reason: 'incremental version sequence',
        score: 1,
      })
    }
    if (ordered.length > 2) {
      suggestions.push({
        baseFileId: ordered[0].id,
        revisedFileId: ordered[ordered.length - 1].id,
        confidence: 'high',
        reason: 'cumulative first → latest',
        score: 0.95,
      })
    }
  }
  return suggestions
}
