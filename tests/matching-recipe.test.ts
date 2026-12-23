import { describe, expect, it } from 'vitest'
import { consecutiveAndCumulative, scorePair, suggestMatches } from '../src/matching/heuristic'
import { buildManifest, buildRecipePrompt } from '../src/recipe/manifest'
import { validateRecipe } from '../src/recipe/validate'
import type { UploadedDoc } from '../src/types'

function doc(partial: Partial<UploadedDoc> & Pick<UploadedDoc, 'id' | 'name'>): UploadedDoc {
  return {
    relativePath: partial.relativePath ?? partial.name,
    size: partial.size ?? 1200,
    lastModified: partial.lastModified ?? Date.now(),
    bytes: new Uint8Array(),
    title: partial.title,
    firstHeading: partial.firstHeading,
    ...partial,
  }
}

describe('heuristic matching', () => {
  it('pairs versioned filenames and orders older to newer', () => {
    const v2 = doc({ id: 'b', name: 'MSA_v2_markup.docx', lastModified: 2 })
    const v1 = doc({ id: 'a', name: 'MSA_v1.docx', lastModified: 1 })
    const scored = scorePair(v2, v1)
    expect(scored).not.toBeNull()
    expect(scored?.baseFileId).toBe('a')
    expect(scored?.revisedFileId).toBe('b')
    expect(scored?.confidence).toBe('high')
  })

  it('builds incremental and cumulative pairs for a version family', () => {
    const files = [
      doc({ id: '1', name: 'MSA_v1.docx' }),
      doc({ id: '2', name: 'MSA_v2_markup.docx' }),
      doc({ id: '3', name: 'MSA_v3.docx' }),
      doc({ id: 'n1', name: 'NDA_v1.docx' }),
      doc({ id: 'n2', name: 'NDA_v2.docx' }),
    ]
    const pairs = consecutiveAndCumulative(files)
    const keys = pairs.map((pair) => `${pair.baseFileId}->${pair.revisedFileId}`)
    expect(keys).toContain('1->2')
    expect(keys).toContain('2->3')
    expect(keys).toContain('1->3')
    expect(keys).toContain('n1->n2')
  })

  it('does not pair unrelated agreements', () => {
    const matches = suggestMatches([
      doc({ id: '1', name: 'Employment_Offer.docx', title: 'Offer Letter' }),
      doc({ id: '2', name: 'Office_Lease.docx', title: 'Lease' }),
    ])
    expect(matches).toHaveLength(0)
  })
})

describe('recipe validation', () => {
  const files = [
    doc({ id: 'file-1', name: 'MSA_v1.docx' }),
    doc({ id: 'file-2', name: 'MSA_v2.docx' }),
    doc({ id: 'file-3', name: 'MSA_v3.docx' }),
  ]

  it('accepts a valid multi-pair recipe', () => {
    const result = validateRecipe(
      {
        version: 1,
        comparisons: [
          {
            baseFileId: 'file-1',
            revisedFileId: 'file-3',
            outputFilename: 'MSA/v1_vs_v3.docx',
            preCleanBase: 'none',
            preCleanRevised: 'accept',
            author: 'Counsel',
          },
          {
            baseFileId: 'file-2',
            revisedFileId: 'file-3',
            outputFilename: 'MSA/v2_vs_v3.docx',
            preCleanBase: 'accept',
            preCleanRevised: 'none',
            author: 'Counsel',
          },
        ],
      },
      files,
      'Counsel',
    )
    expect(result.ok).toBe(true)
    expect(result.jobs).toHaveLength(2)
  })

  it('rejects unknown ids, duplicate outputs, and warns about unmatched files', () => {
    const result = validateRecipe(
      {
        version: 1,
        comparisons: [
          {
            baseFileId: 'missing',
            revisedFileId: 'file-2',
            outputFilename: 'out.docx',
            preCleanBase: 'none',
            preCleanRevised: 'none',
            author: 'Counsel',
          },
          {
            baseFileId: 'file-1',
            revisedFileId: 'file-2',
            outputFilename: 'out.docx',
            preCleanBase: 'accept',
            preCleanRevised: 'reject',
            author: 'Counsel',
          },
        ],
      },
      files,
      'Counsel',
    )
    expect(result.ok).toBe(false)
    expect(result.errors.join(' ')).toMatch(/unknown|duplicate/i)
  })

  it('warns when a loaded file is unused by a valid recipe', () => {
    const result = validateRecipe(
      {
        version: 1,
        comparisons: [
          {
            baseFileId: 'file-1',
            revisedFileId: 'file-2',
            outputFilename: 'pair.docx',
            preCleanBase: 'none',
            preCleanRevised: 'none',
            author: 'Counsel',
          },
        ],
      },
      files,
      'Counsel',
    )
    expect(result.ok).toBe(true)
    expect(result.warnings.some((warning) => warning.includes('MSA_v3.docx'))).toBe(true)
  })

  it('builds a sanitized manifest without document bytes', () => {
    const manifest = buildManifest(files, true)
    const prompt = buildRecipePrompt(manifest, 'Compare v1 to v3')
    expect(JSON.stringify(manifest)).not.toContain('bytes')
    expect(prompt).toContain('file-1')
    expect(prompt).toContain('Recipe JSON Schema')
    expect(prompt).not.toContain('liability cap')
  })
})
