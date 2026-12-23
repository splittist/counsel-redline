import type { CommentRichRun, CommentSnapshot, CommentThread, ParsedComment } from '../types'
import { COMMENT_PARTS, ensureCommentPackageParts } from './relationships'
import {
  attr,
  childElements,
  descendants,
  localName,
  parseXml,
  textOf,
  type XmlElement,
} from './xml'
import { getText, readDocx, setText, writeDocx, type DocxPackage } from './zip'


function richRuns(commentEl: XmlElement): CommentRichRun[] {
  const runs: CommentRichRun[] = []
  for (const run of descendants(commentEl).filter((el) => localName(el) === 'r')) {
    const rPr = childElements(run).find((el) => localName(el) === 'rPr')
    const text = childElements(run)
      .filter((el) => localName(el) === 't' || localName(el) === 'delText')
      .map((el) => el.textContent ?? '')
      .join('')
    if (!text) continue
    const flags = rPr ? childElements(rPr).map((el) => localName(el)) : []
    runs.push({
      text,
      bold: flags.includes('b'),
      italic: flags.includes('i'),
      underline: flags.includes('u'),
    })
  }
  return runs
}

function firstParaId(commentEl: XmlElement): string {
  for (const p of descendants(commentEl)) {
    if (localName(p) !== 'p') continue
    const paraId = attr(p, 'paraId')
    if (paraId) return paraId.toUpperCase()
  }
  return ''
}

function excerptForComment(documentXml: string | null, commentId: string): string {
  if (!documentXml) return ''
  const doc = parseXml(documentXml)
  const root = doc.documentElement
  if (!root) return ''
  const nodes = descendants(root)
  let capturing = false
  let text = ''
  for (const el of nodes) {
    const name = localName(el)
    if (name === 'commentRangeStart' && attr(el, 'id') === commentId) {
      capturing = true
      continue
    }
    if (name === 'commentRangeEnd' && attr(el, 'id') === commentId) break
    if (capturing && (name === 't' || name === 'delText')) text += el.textContent ?? ''
  }
  return text.replace(/\s+/g, ' ').trim()
}

export function parseCommentsFromPackage(pkg: DocxPackage): CommentSnapshot {
  const commentsXml = getText(pkg, 'word/comments.xml')
  const extendedXml = getText(pkg, 'word/commentsExtended.xml')
  const idsXml = getText(pkg, 'word/commentsIds.xml')
  const extensibleXml = getText(pkg, 'word/commentsExtensible.xml')
  const documentXml = getText(pkg, 'word/document.xml')

  const extended = new Map<string, { parent?: string; done: boolean }>()
  if (extendedXml) {
    const doc = parseXml(extendedXml)
    if (doc.documentElement) {
      for (const el of descendants(doc.documentElement)) {
        if (localName(el) !== 'commentEx') continue
        const paraId = (attr(el, 'paraId') ?? '').toUpperCase()
        if (!paraId) continue
        const parent = attr(el, 'paraIdParent')
        const doneRaw = (attr(el, 'done') ?? '0').toLowerCase()
        extended.set(paraId, {
          parent: parent ? parent.toUpperCase() : undefined,
          done: doneRaw === '1' || doneRaw === 'true' || doneRaw === 'on',
        })
      }
    }
  }

  const durableByPara = new Map<string, string>()
  if (idsXml) {
    const doc = parseXml(idsXml)
    if (doc.documentElement) {
      for (const el of descendants(doc.documentElement)) {
        if (localName(el) !== 'commentId') continue
        const paraId = (attr(el, 'paraId') ?? '').toUpperCase()
        const durableId = attr(el, 'durableId')
        if (paraId && durableId) durableByPara.set(paraId, durableId.toUpperCase())
      }
    }
  }

  const dateByDurable = new Map<string, string>()
  if (extensibleXml) {
    const doc = parseXml(extensibleXml)
    if (doc.documentElement) {
      for (const el of descendants(doc.documentElement)) {
        if (localName(el) !== 'commentExtensible') continue
        const durableId = (attr(el, 'durableId') ?? '').toUpperCase()
        const dateUtc = attr(el, 'dateUtc')
        if (durableId && dateUtc) dateByDurable.set(durableId, dateUtc)
      }
    }
  }

  const comments: ParsedComment[] = []
  if (commentsXml) {
    const doc = parseXml(commentsXml)
    if (doc.documentElement) {
      for (const el of childElements(doc.documentElement)) {
        if (localName(el) !== 'comment') continue
        const id = attr(el, 'id') ?? ''
        const paraId = firstParaId(el)
        const durableId = paraId ? durableByPara.get(paraId) : undefined
        const ext = paraId ? extended.get(paraId) : undefined
        const richText = richRuns(el)
        comments.push({
          id,
          paraId,
          durableId,
          parentParaId: ext?.parent,
          author: attr(el, 'author') ?? 'Unknown',
          initials: attr(el, 'initials') ?? undefined,
          date: attr(el, 'date') ?? undefined,
          dateUtc: durableId ? dateByDurable.get(durableId) : undefined,
          resolved: ext?.done ?? false,
          text: richText.map((run) => run.text).join('') || textOf(el).trim(),
          richText,
          excerpt: excerptForComment(documentXml, id),
        })
      }
    }
  }

  const byPara = new Map(comments.map((comment) => [comment.paraId, comment]))
  const threads: CommentThread[] = []
  const repliesByParent = new Map<string, ParsedComment[]>()
  for (const comment of comments) {
    if (comment.parentParaId && byPara.has(comment.parentParaId)) {
      const list = repliesByParent.get(comment.parentParaId) ?? []
      list.push(comment)
      repliesByParent.set(comment.parentParaId, list)
    }
  }
  for (const comment of comments) {
    if (comment.parentParaId && byPara.has(comment.parentParaId)) continue
    threads.push({ root: comment, replies: repliesByParent.get(comment.paraId) ?? [] })
  }

  return {
    comments,
    threads,
    hasCommentsPart: !!commentsXml,
    hasExtended: !!extendedXml,
    hasIds: !!idsXml,
    hasExtensible: !!extensibleXml,
  }
}

export async function parseComments(bytes: Uint8Array): Promise<CommentSnapshot> {
  return parseCommentsFromPackage(await readDocx(bytes))
}

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

export function buildModernCommentParts(snapshot: CommentSnapshot): Record<string, string> {
  const comments = snapshot.comments
  const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
${comments
  .map((comment) => {
    const paraId = comment.paraId || comment.id.padStart(8, '0')
    const runs = (comment.richText.length ? comment.richText : [{ text: comment.text }])
      .map((run) => {
        const rPr = [
          run.bold ? '<w:b/>' : '',
          run.italic ? '<w:i/>' : '',
          run.underline ? '<w:u w:val="single"/>' : '',
        ].join('')
        return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${escapeXml(run.text)}</w:t></w:r>`
      })
      .join('')
    return `  <w:comment w:id="${escapeXml(comment.id)}" w:author="${escapeXml(comment.author)}" w:date="${escapeXml(comment.date ?? '')}" w:initials="${escapeXml(comment.initials ?? '')}"><w:p w14:paraId="${escapeXml(paraId)}">${runs}</w:p></w:comment>`
  })
  .join('\n')}
</w:comments>`

  const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
${comments
  .map((comment) => {
    const parent = comment.parentParaId ? ` w15:paraIdParent="${escapeXml(comment.parentParaId)}"` : ''
    return `  <w15:commentEx w15:paraId="${escapeXml(comment.paraId)}"${parent} w15:done="${comment.resolved ? '1' : '0'}"/>`
  })
  .join('\n')}
</w15:commentsEx>`

  const idsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">
${comments
  .map((comment) => {
    const durable = comment.durableId || comment.paraId
    return `  <w16cid:commentId w16cid:paraId="${escapeXml(comment.paraId)}" w16cid:durableId="${escapeXml(durable)}"/>`
  })
  .join('\n')}
</w16cid:commentsIds>`

  const extensibleXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">
${comments
  .map((comment) => {
    const durable = comment.durableId || comment.paraId
    const date = comment.dateUtc || comment.date || ''
    return `  <w16cex:commentExtensible w16cex:durableId="${escapeXml(durable)}" w16cex:dateUtc="${escapeXml(date)}"/>`
  })
  .join('\n')}
</w16cex:commentsExtensible>`

  return {
    'word/comments.xml': commentsXml,
    'word/commentsExtended.xml': extendedXml,
    'word/commentsIds.xml': idsXml,
    'word/commentsExtensible.xml': extensibleXml,
  }
}

export async function writeModernCommentParts(
  bytes: Uint8Array,
  snapshot: CommentSnapshot,
): Promise<Uint8Array> {
  const pkg = await readDocx(bytes)
  const parts = buildModernCommentParts(snapshot)
  for (const [path, xml] of Object.entries(parts)) setText(pkg, path, xml)
  ensureCommentPackageParts(pkg)
  return writeDocx(pkg)
}

export function commentPartsPresent(pkg: DocxPackage): string[] {
  return COMMENT_PARTS.filter((part) => pkg.files.has(part.path)).map((part) => part.path)
}

