import { describe, expect, it } from 'vitest'
import { buildDocx } from '../src/ooxml/builder'
import { preCleanDocx } from '../src/ooxml/revisions'
import { getText, readDocx } from '../src/ooxml/zip'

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
})
