import { describe, expect, it } from 'vitest'
import { buildDocx } from '../src/ooxml/builder'
import { preCleanDocx, resolveRevisionsInXml } from '../src/ooxml/revisions'
import { getText, readDocx } from '../src/ooxml/zip'

function documentXml(body: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${body}
  </w:body>
</w:document>`
}

function paragraphCount(xml: string): number {
  return [...xml.matchAll(/<w:p[\s>]/g)].length
}

async function dirtyDraft(): Promise<Uint8Array> {
  return buildDocx({
    title: 'Services Agreement',
    creator: 'Test',
    paragraphs: [
      {
        text: '',
        revisions: [
          { kind: 'text', text: 'Payment is due in ' },
          { kind: 'del', text: 'thirty', author: 'Markup', date: '2026-02-01T00:00:00Z' },
          { kind: 'ins', text: 'forty-five', author: 'Markup', date: '2026-02-01T00:00:00Z' },
          { kind: 'text', text: ' days.' },
        ],
      },
    ],
  })
}

describe('OOXML pre-diff tracked change cleanup', () => {
  it('accepts existing insertions and deletions', async () => {
    const cleaned = await preCleanDocx(await dirtyDraft(), 'accept')
    const xml = getText(await readDocx(cleaned), 'word/document.xml') ?? ''
    expect(xml).toContain('forty-five')
    expect(xml).not.toContain('thirty')
    expect(xml).not.toMatch(/<w:ins\b/)
    expect(xml).not.toMatch(/<w:del\b/)
  })

  it('rejects existing insertions and deletions', async () => {
    const cleaned = await preCleanDocx(await dirtyDraft(), 'reject')
    const xml = getText(await readDocx(cleaned), 'word/document.xml') ?? ''
    expect(xml).toContain('thirty')
    expect(xml).not.toContain('forty-five')
    expect(xml).not.toMatch(/<w:ins\b/)
    expect(xml).not.toMatch(/<w:del\b/)
  })

  it('leaves markup untouched when mode is none', async () => {
    const original = await dirtyDraft()
    const cleaned = await preCleanDocx(original, 'none')
    const xml = getText(await readDocx(cleaned), 'word/document.xml') ?? ''
    expect(xml).toMatch(/<w:ins\b/)
    expect(xml).toMatch(/<w:del\b/)
  })

  it('removes a deleted table row when accepting revisions', () => {
    const xml = resolveRevisionsInXml(
      documentXml(`
        <w:tbl>
          <w:tr>
            <w:tc><w:p><w:r><w:t>Keep row</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:trPr><w:del w:id="1" w:author="Markup" w:date="2026-02-01T00:00:00Z"/></w:trPr>
            <w:tc><w:p><w:r><w:delText>Deleted row</w:delText></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>`),
      'accept',
    )
    expect(xml).toContain('Keep row')
    expect(xml).not.toContain('Deleted row')
    expect(xml).not.toMatch(/<w:del\b/)
    expect([...xml.matchAll(/<w:tr[\s>]/g)]).toHaveLength(1)
  })

  it('removes an inserted table row when rejecting revisions', () => {
    const xml = resolveRevisionsInXml(
      documentXml(`
        <w:tbl>
          <w:tr>
            <w:tc><w:p><w:r><w:t>Keep row</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:trPr><w:ins w:id="2" w:author="Markup" w:date="2026-02-01T00:00:00Z"/></w:trPr>
            <w:tc><w:p><w:r><w:t>Inserted row</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>`),
      'reject',
    )
    expect(xml).toContain('Keep row')
    expect(xml).not.toContain('Inserted row')
    expect([...xml.matchAll(/<w:tr[\s>]/g)]).toHaveLength(1)
  })

  it('keeps a deleted table row when rejecting revisions', () => {
    const xml = resolveRevisionsInXml(
      documentXml(`
        <w:tbl>
          <w:tr>
            <w:trPr><w:del w:id="3" w:author="Markup" w:date="2026-02-01T00:00:00Z"/></w:trPr>
            <w:tc><w:p><w:r><w:delText>Restored row</w:delText></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>`),
      'reject',
    )
    expect(xml).toContain('Restored row')
    expect(xml).not.toMatch(/<w:del\b/)
    expect([...xml.matchAll(/<w:tr[\s>]/g)]).toHaveLength(1)
  })

  it('consumes a deleted paragraph mark and merges with the next paragraph', () => {
    const xml = resolveRevisionsInXml(
      documentXml(`
        <w:p>
          <w:pPr><w:rPr><w:del w:id="4" w:author="Markup" w:date="2026-02-01T00:00:00Z"/></w:rPr></w:pPr>
          <w:r><w:t>Alpha</w:t></w:r>
        </w:p>
        <w:p>
          <w:r><w:t>Bravo</w:t></w:r>
        </w:p>`),
      'accept',
    )
    expect(paragraphCount(xml)).toBe(1)
    expect(xml).toContain('Alpha')
    expect(xml).toContain('Bravo')
    expect(xml).not.toMatch(/<w:del\b/)
  })

  it('collapses consecutive deleted paragraph boundaries', () => {
    const xml = resolveRevisionsInXml(
      documentXml(`
        <w:p>
          <w:pPr><w:rPr><w:del w:id="5" w:author="Markup" w:date="2026-02-01T00:00:00Z"/></w:rPr></w:pPr>
          <w:r><w:t>Alpha</w:t></w:r>
        </w:p>
        <w:p>
          <w:pPr><w:rPr><w:del w:id="6" w:author="Markup" w:date="2026-02-01T00:00:00Z"/></w:rPr></w:pPr>
          <w:r><w:t>Bravo</w:t></w:r>
        </w:p>
        <w:p>
          <w:r><w:t>Charlie</w:t></w:r>
        </w:p>`),
      'accept',
    )
    expect(paragraphCount(xml)).toBe(1)
    expect(xml).toContain('Alpha')
    expect(xml).toContain('Bravo')
    expect(xml).toContain('Charlie')
    expect(xml).not.toMatch(/<w:del\b/)
  })

  it('merges paragraphs when rejecting an inserted paragraph mark', () => {
    const xml = resolveRevisionsInXml(
      documentXml(`
        <w:p>
          <w:pPr><w:rPr><w:ins w:id="7" w:author="Markup" w:date="2026-02-01T00:00:00Z"/></w:rPr></w:pPr>
          <w:r><w:t>Alpha</w:t></w:r>
        </w:p>
        <w:p>
          <w:r><w:t>Bravo</w:t></w:r>
        </w:p>`),
      'reject',
    )
    expect(paragraphCount(xml)).toBe(1)
    expect(xml).toContain('Alpha')
    expect(xml).toContain('Bravo')
    expect(xml).not.toMatch(/<w:ins\b/)
  })
})
