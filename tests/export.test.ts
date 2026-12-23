import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { buildResultsZipBytes } from '../src/export/download'
import {
  disambiguateOutputFilename,
  duplicateOutputFilenameMessage,
  duplicateOutputFilenames,
} from '../src/export/filenames'
import type { CommentDiffReport, PairResult } from '../src/types'

function emptyReport(): CommentDiffReport {
  return {
    baseName: 'a.docx',
    revisedName: 'b.docx',
    generatedAt: '2026-02-01T00:00:00Z',
    summary: {
      added: 0,
      deleted: 0,
      edited: 0,
      repliesAdded: 0,
      resolved: 0,
      reopened: 0,
      unchanged: 0,
    },
    changes: [],
  }
}

function result(jobId: string, outputFilename: string, marker: string): PairResult {
  return {
    jobId,
    outputFilename,
    redline: new TextEncoder().encode(marker),
    metrics: {
      insertions: 0,
      deletions: 0,
      moves: 0,
      formatChanges: 0,
      commentChanges: 0,
    },
    commentReport: emptyReport(),
    warnings: [],
  }
}

describe('export filename uniqueness', () => {
  it('detects duplicate output names case-insensitively', () => {
    expect(duplicateOutputFilenames(['MSA.docx', 'msa.docx', 'NDA.docx'])).toEqual(['MSA.docx'])
    expect(duplicateOutputFilenameMessage(['pair.docx', 'pair.docx'])).toMatch(/duplicate output filename/i)
  })

  it('disambiguates colliding default export names', () => {
    expect(disambiguateOutputFilename('MSA_v1_vs_MSA_v2_redline.docx', [])).toBe(
      'MSA_v1_vs_MSA_v2_redline.docx',
    )
    expect(
      disambiguateOutputFilename('MSA_v1_vs_MSA_v2_redline.docx', ['MSA_v1_vs_MSA_v2_redline.docx']),
    ).toBe('MSA_v1_vs_MSA_v2_redline-2.docx')
  })

  it('rejects ZIP export when two jobs share an output filename', async () => {
    await expect(
      buildResultsZipBytes(
        [result('job-1', 'shared_redline.docx', 'first'), result('job-2', 'shared_redline.docx', 'second')],
        true,
      ),
    ).rejects.toThrow(/duplicate output filename/i)
  })

  it('keeps both redlines when output filenames are unique', async () => {
    const bytes = await buildResultsZipBytes(
      [result('job-1', 'first_redline.docx', 'first-bytes'), result('job-2', 'second_redline.docx', 'second-bytes')],
      true,
    )
    const zip = await JSZip.loadAsync(bytes)
    expect(Object.keys(zip.files).sort()).toEqual(
      [
        'first_redline.comments.html',
        'first_redline.comments.json',
        'first_redline.comments.md',
        'first_redline.docx',
        'second_redline.comments.html',
        'second_redline.comments.json',
        'second_redline.comments.md',
        'second_redline.docx',
      ].sort(),
    )
    expect(await zip.file('first_redline.docx')?.async('string')).toBe('first-bytes')
    expect(await zip.file('second_redline.docx')?.async('string')).toBe('second-bytes')
  })
})
