import { describe, expect, it } from 'vitest'
import { buildDocx } from '../src/ooxml/builder'
import { diffComments } from '../src/ooxml/commentDiff'
import { buildModernCommentParts, parseComments } from '../src/ooxml/comments'
import { reconcileComments } from '../src/ooxml/commentReconcile'
import { getText, readDocx, setText, writeDocx } from '../src/ooxml/zip'
import type { CommentSnapshot } from '../src/types'

async function commented(options: {
  text: string
  commentText: string
  resolved?: boolean
  reply?: string
}): Promise<Uint8Array> {
  return buildDocx({
    title: 'MSA',
    creator: 'Test',
    paragraphs: [{ text: options.text, comments: options.reply ? [0, 1] : [0] }],
    comments: [
      {
        id: 0,
        paraId: 'AAAABBBB',
        durableId: 'D0000001',
        author: 'Ada Counsel',
        initials: 'AC',
        date: '2026-01-10T12:00:00Z',
        resolved: options.resolved,
        text: options.commentText,
        richText: [
          { text: options.commentText.split(' ')[0] + ' ', bold: true },
          { text: options.commentText.split(' ').slice(1).join(' ') },
        ],
        anchorText: options.text,
      },
      ...(options.reply
        ? [
            {
              id: 1,
              paraId: 'CCCCDDDD',
              durableId: 'D0000002',
              parentParaId: 'AAAABBBB',
              author: 'Ben Client',
              initials: 'BC',
              date: '2026-01-11T12:00:00Z',
              resolved: options.resolved,
              text: options.reply,
              anchorText: options.text,
            },
          ]
        : []),
    ],
  })
}

describe('modern comments', () => {
  it('parses threads, rich text, and resolved status from all comment parts', async () => {
    const bytes = await commented({
      text: 'The liability cap is six months of fees.',
      commentText: 'Please confirm the cap.',
      reply: 'Twelve months is acceptable.',
      resolved: true,
    })
    const snapshot = await parseComments(bytes)
    expect(snapshot.hasCommentsPart).toBe(true)
    expect(snapshot.hasExtended).toBe(true)
    expect(snapshot.hasIds).toBe(true)
    expect(snapshot.hasExtensible).toBe(true)
    expect(snapshot.comments).toHaveLength(2)
    expect(snapshot.threads).toHaveLength(1)
    expect(snapshot.threads[0].replies).toHaveLength(1)
    expect(snapshot.comments[0].resolved).toBe(true)
    expect(snapshot.comments[0].richText[0]?.bold).toBe(true)
    expect(snapshot.comments[0].excerpt).toContain('liability cap')
  })

  it('reports added, edited, replied, and resolved comment changes', async () => {
    const base = await parseComments(
      await commented({
        text: 'The liability cap is six months of fees.',
        commentText: 'Please confirm the cap.',
      }),
    )
    const revised = await parseComments(
      await commented({
        text: 'The liability cap is twelve months of fees.',
        commentText: 'Please confirm the updated cap.',
        reply: 'Twelve months works.',
        resolved: true,
      }),
    )
    const report = diffComments(base, revised, { baseName: 'v1.docx', revisedName: 'v2.docx' })
    expect(report.summary.edited).toBe(1)
    expect(report.summary.repliesAdded).toBe(1)
    expect(report.summary.resolved).toBeGreaterThanOrEqual(1)
    expect(report.changes.some((change) => change.author === 'Ada Counsel')).toBe(true)
  })

  it('restores commentsExtensible and relationships when a package drops them', async () => {
    const source = await commented({
      text: 'Notices go to legal@example.com.',
      commentText: 'Confirm notice addresses.',
    })
    const pkg = await readDocx(source)
    pkg.files.delete('word/commentsExtensible.xml')
    const { writeDocx } = await import('../src/ooxml/zip')
    const stripped = await writeDocx(pkg)
    const reconciled = await reconcileComments(stripped, source, source)
    const restored = await readDocx(reconciled.bytes)
    expect(restored.files.has('word/comments.xml')).toBe(true)
    expect(restored.files.has('word/commentsExtended.xml')).toBe(true)
    expect(restored.files.has('word/commentsIds.xml')).toBe(true)
    expect(restored.files.has('word/commentsExtensible.xml')).toBe(true)
    const rels = new TextDecoder().decode(restored.files.get('word/_rels/document.xml.rels'))
    const types = new TextDecoder().decode(restored.files.get('[Content_Types].xml'))
    expect(rels).toContain('commentsExtensible')
    expect(types).toContain('commentsExtensible')
  })

  it('allocates consistent identifiers for legacy comments without paraId', async () => {
    const source = await commented({
      text: 'Notices go to legal@example.com.',
      commentText: 'Confirm notice addresses.',
      reply: 'Updated notice block is attached.',
    })
    const pkg = await readDocx(source)
    const commentsXml = (getText(pkg, 'word/comments.xml') ?? '').replace(/\s+w14:paraId="[^"]*"/g, '')
    setText(pkg, 'word/comments.xml', commentsXml)
    pkg.files.delete('word/commentsExtended.xml')
    pkg.files.delete('word/commentsIds.xml')
    pkg.files.delete('word/commentsExtensible.xml')
    const legacy = await writeDocx(pkg)

    const parsed = await parseComments(legacy)
    expect(parsed.comments).toHaveLength(2)
    expect(parsed.comments.every((comment) => comment.paraId === '')).toBe(true)
    expect(parsed.comments.every((comment) => !comment.durableId)).toBe(true)

    const generated = buildModernCommentParts(parsed)
    const generatedParaIds = [...generated['word/comments.xml'].matchAll(/w14:paraId="([^"]*)"/g)].map(
      (match) => match[1],
    )
    const generatedDurableIds = [...generated['word/commentsIds.xml'].matchAll(/w16cid:durableId="([^"]*)"/g)].map(
      (match) => match[1],
    )
    expect(generatedParaIds).toHaveLength(2)
    expect(generatedParaIds.every((paraId) => /^[0-9A-F]{8}$/.test(paraId))).toBe(true)
    expect(new Set(generatedParaIds).size).toBe(2)
    expect(generatedDurableIds).toHaveLength(2)
    expect(generatedDurableIds.every((durableId) => /^[0-9A-F]{8}$/.test(durableId))).toBe(true)
    for (const paraId of generatedParaIds) {
      expect(generated['word/commentsExtended.xml']).toContain(`w15:paraId="${paraId}"`)
      expect(generated['word/commentsIds.xml']).toContain(`w16cid:paraId="${paraId}"`)
    }
    for (const durableId of generatedDurableIds) {
      expect(generated['word/commentsExtensible.xml']).toContain(`w16cex:durableId="${durableId}"`)
    }
    expect(generated['word/commentsExtended.xml']).not.toMatch(/w15:paraId=""/)
    expect(generated['word/commentsIds.xml']).not.toMatch(/w16cid:(paraId|durableId)=""/)

    const reconciled = await reconcileComments(legacy, legacy, legacy)
    const restored = await readDocx(reconciled.bytes)
    const restoredComments = getText(restored, 'word/comments.xml') ?? ''
    const extended = getText(restored, 'word/commentsExtended.xml') ?? ''
    const ids = getText(restored, 'word/commentsIds.xml') ?? ''
    const extensible = getText(restored, 'word/commentsExtensible.xml') ?? ''
    const paraIds = [...restoredComments.matchAll(/w14:paraId="([^"]+)"/g)].map((match) => match[1])
    expect(paraIds).toHaveLength(2)
    expect(paraIds.every((paraId) => paraId.length > 0)).toBe(true)
    for (const paraId of paraIds) {
      expect(extended).toContain(`w15:paraId="${paraId}"`)
      expect(ids).toContain(`w16cid:paraId="${paraId}"`)
    }
    expect(extended).not.toMatch(/w15:paraId=""/)
    expect(ids).not.toMatch(/w16cid:(paraId|durableId)=""/)
    expect(extensible).not.toMatch(/w16cex:durableId=""/)
  })

  it('does not emit empty identifiers when building modern parts from a blank snapshot', () => {
    const snapshot: CommentSnapshot = {
      comments: [
        {
          id: '0',
          paraId: '',
          author: 'Ada Counsel',
          resolved: false,
          text: 'Legacy comment',
          richText: [{ text: 'Legacy comment' }],
          excerpt: 'clause',
        },
        {
          id: '1',
          paraId: '',
          author: 'Ben Client',
          resolved: false,
          text: 'Legacy reply',
          richText: [{ text: 'Legacy reply' }],
          excerpt: 'clause',
        },
      ],
      threads: [],
      hasCommentsPart: true,
      hasExtended: false,
      hasIds: false,
      hasExtensible: false,
    }
    const generated = buildModernCommentParts(snapshot)
    const paraIds = [...generated['word/comments.xml'].matchAll(/w14:paraId="([^"]*)"/g)].map((match) => match[1])
    expect(paraIds).toHaveLength(2)
    expect(paraIds.every((paraId) => /^[0-9A-F]{8}$/.test(paraId))).toBe(true)
    expect(new Set(paraIds).size).toBe(2)
    for (const paraId of paraIds) {
      expect(generated['word/commentsExtended.xml']).toContain(`w15:paraId="${paraId}"`)
      expect(generated['word/commentsIds.xml']).toContain(`w16cid:paraId="${paraId}"`)
    }
  })

  it('treats unrelated legacy comments numbered 0 as a deletion and an addition', async () => {
    const baseSource = await buildDocx({
      title: 'MSA',
      creator: 'Test',
      paragraphs: [{ text: 'The liability cap is six months of fees.', comments: [0] }],
      comments: [
        {
          id: 0,
          paraId: 'AAAABBBB',
          durableId: 'D0000001',
          author: 'Ada Counsel',
          initials: 'AC',
          date: '2026-01-10T12:00:00Z',
          text: 'Please confirm the cap.',
          anchorText: 'The liability cap is six months of fees.',
        },
      ],
    })
    const revisedSource = await buildDocx({
      title: 'MSA',
      creator: 'Test',
      paragraphs: [{ text: 'Notices go to legal@example.com.', comments: [0] }],
      comments: [
        {
          id: 0,
          paraId: 'CCCCDDDD',
          durableId: 'D0000002',
          author: 'Ben Client',
          initials: 'BC',
          date: '2026-02-02T09:00:00Z',
          text: 'Confirm notice addresses.',
          anchorText: 'Notices go to legal@example.com.',
        },
      ],
    })

    const toLegacy = async (bytes: Uint8Array) => {
      const pkg = await readDocx(bytes)
      const commentsXml = (getText(pkg, 'word/comments.xml') ?? '').replace(/\s+w14:paraId="[^"]*"/g, '')
      setText(pkg, 'word/comments.xml', commentsXml)
      pkg.files.delete('word/commentsExtended.xml')
      pkg.files.delete('word/commentsIds.xml')
      pkg.files.delete('word/commentsExtensible.xml')
      return writeDocx(pkg)
    }

    const baseLegacy = await toLegacy(baseSource)
    const revisedLegacy = await toLegacy(revisedSource)
    const base = await parseComments(baseLegacy)
    const revised = await parseComments(revisedLegacy)

    expect(base.comments).toHaveLength(1)
    expect(revised.comments).toHaveLength(1)
    expect(base.comments[0]?.id).toBe('0')
    expect(revised.comments[0]?.id).toBe('0')
    expect(base.comments[0]?.paraId).toBe('')
    expect(revised.comments[0]?.paraId).toBe('')
    expect(base.comments[0]?.durableId).toBeUndefined()
    expect(revised.comments[0]?.durableId).toBeUndefined()

    const report = diffComments(base, revised, { baseName: 'base.docx', revisedName: 'revised.docx' })
    expect(report.summary.deleted).toBe(1)
    expect(report.summary.added).toBe(1)
    expect(report.summary.edited).toBe(0)
    expect(report.changes.map((change) => change.kind).sort()).toEqual(['added', 'deleted'])
    expect(report.changes.find((change) => change.kind === 'deleted')?.text).toBe('Please confirm the cap.')
    expect(report.changes.find((change) => change.kind === 'added')?.text).toBe('Confirm notice addresses.')

    const reconciled = await reconcileComments(revisedLegacy, baseLegacy, revisedLegacy)
    const restored = await readDocx(reconciled.bytes)
    const restoredComments = getText(restored, 'word/comments.xml') ?? ''
    const extended = getText(restored, 'word/commentsExtended.xml') ?? ''
    const ids = getText(restored, 'word/commentsIds.xml') ?? ''
    const extensible = getText(restored, 'word/commentsExtensible.xml') ?? ''
    const paraIds = [...restoredComments.matchAll(/w14:paraId="([^"]+)"/g)].map((match) => match[1])
    const durableIds = [...ids.matchAll(/w16cid:durableId="([^"]+)"/g)].map((match) => match[1])
    expect(paraIds).toHaveLength(1)
    expect(paraIds[0]).toMatch(/^[0-9A-F]{8}$/)
    expect(durableIds).toHaveLength(1)
    expect(durableIds[0]).toMatch(/^[0-9A-F]{8}$/)
    expect(extended).toContain(`w15:paraId="${paraIds[0]}"`)
    expect(ids).toContain(`w16cid:paraId="${paraIds[0]}"`)
    expect(extensible).toContain(`w16cex:durableId="${durableIds[0]}"`)
    expect(extended).not.toMatch(/w15:paraId=""/)
    expect(ids).not.toMatch(/w16cid:(paraId|durableId)=""/)
    expect(extensible).not.toMatch(/w16cex:durableId=""/)
  })
})
