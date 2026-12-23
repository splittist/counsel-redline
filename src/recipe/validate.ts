import type { ComparisonJob, PreCleanMode, RecipeFile, UploadedDoc } from '../types'
import { normalizeOutputFilename } from '../export/filenames'

export interface RecipeValidation {
  ok: boolean
  errors: string[]
  warnings: string[]
  jobs: ComparisonJob[]
}

const PRECLEAN = new Set<PreCleanMode>(['none', 'accept', 'reject'])

function isRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value)
}

function extractJson(text: string): unknown {
  const trimmed = text.trim()
  try {
    return JSON.parse(trimmed)
  } catch {
    const start = trimmed.indexOf('{')
    const end = trimmed.lastIndexOf('}')
    if (start >= 0 && end > start) return JSON.parse(trimmed.slice(start, end + 1))
    throw new Error('No JSON object found in the pasted recipe.')
  }
}

export function validateRecipe(input: unknown, files: UploadedDoc[], fallbackAuthor: string): RecipeValidation {
  const errors: string[] = []
  const warnings: string[] = []
  const jobs: ComparisonJob[] = []
  const ids = new Set(files.map((file) => file.id))
  const usedOutputs = new Set<string>()
  const referenced = new Set<string>()

  let parsed = input
  if (typeof input === 'string') {
    try {
      parsed = extractJson(input)
    } catch (error) {
      return {
        ok: false,
        errors: [error instanceof Error ? error.message : 'Recipe is not valid JSON.'],
        warnings,
        jobs,
      }
    }
  }

  if (!isRecord(parsed)) {
    return { ok: false, errors: ['Recipe must be a JSON object.'], warnings, jobs }
  }
  if (parsed.version !== 1) errors.push('Recipe version must be 1.')
  if (!Array.isArray(parsed.comparisons) || parsed.comparisons.length === 0) {
    errors.push('Recipe must include a non-empty comparisons array.')
    return { ok: false, errors, warnings, jobs }
  }

  parsed.comparisons.forEach((item, index) => {
    const label = `Comparison ${index + 1}`
    if (!isRecord(item)) {
      errors.push(`${label} must be an object.`)
      return
    }
    const baseFileId = typeof item.baseFileId === 'string' ? item.baseFileId : ''
    const revisedFileId = typeof item.revisedFileId === 'string' ? item.revisedFileId : ''
    const outputFilename = typeof item.outputFilename === 'string' ? item.outputFilename.trim() : ''
    const preCleanBase = item.preCleanBase
    const preCleanRevised = item.preCleanRevised
    const author = typeof item.author === 'string' && item.author.trim() ? item.author.trim() : fallbackAuthor

    if (!baseFileId || !ids.has(baseFileId)) errors.push(`${label}: baseFileId is missing or unknown.`)
    if (!revisedFileId || !ids.has(revisedFileId)) errors.push(`${label}: revisedFileId is missing or unknown.`)
    if (baseFileId && revisedFileId && baseFileId === revisedFileId) {
      errors.push(`${label}: base and revised files must be different.`)
    }
    if (!outputFilename) errors.push(`${label}: outputFilename is required.`)
    else if (!outputFilename.toLowerCase().endsWith('.docx')) errors.push(`${label}: outputFilename must end with .docx.`)
    else if (outputFilename.includes('..') || outputFilename.startsWith('/') || outputFilename.includes('\\')) {
      errors.push(`${label}: outputFilename must be a relative path without parent segments.`)
    }
    if (outputFilename) {
      const key = normalizeOutputFilename(outputFilename)
      if (usedOutputs.has(key)) errors.push(`${label}: duplicate output filename "${outputFilename}".`)
      usedOutputs.add(key)
    }
    if (!PRECLEAN.has(preCleanBase as PreCleanMode)) errors.push(`${label}: preCleanBase must be none, accept, or reject.`)
    if (!PRECLEAN.has(preCleanRevised as PreCleanMode)) {
      errors.push(`${label}: preCleanRevised must be none, accept, or reject.`)
    }

    if (baseFileId) referenced.add(baseFileId)
    if (revisedFileId) referenced.add(revisedFileId)

    if (
      baseFileId &&
      revisedFileId &&
      ids.has(baseFileId) &&
      ids.has(revisedFileId) &&
      outputFilename &&
      PRECLEAN.has(preCleanBase as PreCleanMode) &&
      PRECLEAN.has(preCleanRevised as PreCleanMode)
    ) {
      jobs.push({
        id: crypto.randomUUID(),
        baseFileId,
        revisedFileId,
        outputFilename,
        preCleanBase: preCleanBase as PreCleanMode,
        preCleanRevised: preCleanRevised as PreCleanMode,
        author,
        group: typeof item.group === 'string' ? item.group : undefined,
        notes: typeof item.notes === 'string' ? item.notes : undefined,
      })
    }
  })

  for (const file of files) {
    if (!referenced.has(file.id)) warnings.push(`Unmatched file: ${file.relativePath || file.name}`)
  }

  return { ok: errors.length === 0, errors, warnings, jobs: errors.length === 0 ? jobs : [] }
}

export function recipeFromJobs(jobs: ComparisonJob[]): RecipeFile {
  return {
    version: 1,
    comparisons: jobs.map((job) => ({
      baseFileId: job.baseFileId,
      revisedFileId: job.revisedFileId,
      outputFilename: job.outputFilename,
      preCleanBase: job.preCleanBase,
      preCleanRevised: job.preCleanRevised,
      author: job.author,
      group: job.group,
      notes: job.notes,
    })),
  }
}
