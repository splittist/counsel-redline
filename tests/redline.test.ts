import { describe, expect, it } from 'vitest'
import { createNodeEngine } from '../src/engine/client'
import { runComparisonJob } from '../src/engine/pipeline'
import { buildSampleDealSet } from '../src/samples/dealSet'
import { parseComments } from '../src/ooxml/comments'
import { getText, readDocx } from '../src/ooxml/zip'
import type { ComparisonJob, UploadedDoc } from '../src/types'

function asDoc(id: string, name: string, bytes: Uint8Array): UploadedDoc {
  return {
    id,
    name,
    relativePath: name,
    size: bytes.byteLength,
    lastModified: Date.now(),
    bytes,
  }
}

describe('end-to-end redline generation', () => {
  it('produces a Word redline with native tracked changes and preserved modern comments', async () => {
    const samples = await buildSampleDealSet()
    const v2 = samples.find((file) => file.name.includes('v2_markup'))!
    const v3 = samples.find((file) => file.name === 'MSA_v3.docx')!
    const files = new Map<string, UploadedDoc>([
      ['base', asDoc('base', v2.name, v2.bytes)],
      ['revised', asDoc('revised', v3.name, v3.bytes)],
    ])
    const job: ComparisonJob = {
      id: 'job-1',
      baseFileId: 'base',
      revisedFileId: 'revised',
      outputFilename: 'MSA_v2_vs_v3_redline.docx',
      preCleanBase: 'accept',
      preCleanRevised: 'none',
      author: 'Test Counsel',
    }
    const engine = await createNodeEngine()
    const result = await runComparisonJob(job, files, engine, { suppressFormatting: true })
    const pkg = await readDocx(result.redline)
    const xml = getText(pkg, 'word/document.xml') ?? ''
    expect(xml).toMatch(/<w:ins\b/)
    expect(xml).toMatch(/<w:del\b/)
    expect(xml).toContain('Test Counsel')
    expect(pkg.files.has('word/comments.xml')).toBe(true)
    expect(pkg.files.has('word/commentsExtended.xml')).toBe(true)
    expect(pkg.files.has('word/commentsIds.xml')).toBe(true)
    expect(pkg.files.has('word/commentsExtensible.xml')).toBe(true)
    const comments = await parseComments(result.redline)
    expect(comments.comments.length).toBeGreaterThan(0)
    expect(comments.hasExtensible).toBe(true)
    expect(result.commentReport.summary.repliesAdded + result.commentReport.summary.resolved).toBeGreaterThan(0)
    expect(result.metrics.insertions + result.metrics.deletions).toBeGreaterThan(0)
  })
})
