import type { CommentRichRun, CommentSnapshot, CommentThread, ParsedComment } from '../types'
import { COMMENT_PARTS, ensureCommentPackageParts } from './relationships'
import {
  attr,
  childElements,
  descendants,
  localName,
  parseXml,
  serializeXml,
  textOf,
  type XmlElement,
} from './xml'

const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml'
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

  // Leave missing paraId / durableId empty. Synthetic values are allocated only
  // when writing or reconciling modern comment parts, so document-local legacy
  // comment numbers cannot be treated as cross-document identities.
  return {
    comments,
    threads: buildCommentThreads(comments),
    hasCommentsPart: !!commentsXml,
    hasExtended: !!extendedXml,
    hasIds: !!idsXml,
    hasExtensible: !!extensibleXml,
  }
}

function buildCommentThreads(comments: ParsedComment[]): CommentThread[] {
  const byPara = new Map(comments.filter((comment) => comment.paraId).map((comment) => [comment.paraId, comment]))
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
  return threads
}

function normalizeHexId(value: string | undefined): string {
  return (value ?? '').trim().toUpperCase()
}

function nextHexId(used: Set<string>, seed?: string): string {
  let n = 1
  const raw = (seed ?? '').trim()
  if (/^[0-9]+$/.test(raw)) {
    const parsed = Number.parseInt(raw, 10)
    if (!Number.isNaN(parsed) && parsed > 0) n = parsed
  } else {
    const digits = raw.replace(/[^0-9A-Fa-f]/g, '')
    if (digits) {
      const parsed = Number.parseInt(digits.slice(-8), 16)
      if (!Number.isNaN(parsed) && parsed > 0) n = parsed
    }
  }
  let candidate = n.toString(16).toUpperCase().padStart(8, '0')
  while (used.has(candidate) || candidate === '00000000') {
    n = (n + 1) >>> 0
    if (n === 0) n = 1
    candidate = n.toString(16).toUpperCase().padStart(8, '0')
  }
  used.add(candidate)
  return candidate
}

export function assignCommentIdentifiers(comments: ParsedComment[]): ParsedComment[] {
  const usedPara = new Set<string>()
  const usedDurable = new Set<string>()
  for (const comment of comments) {
    const paraId = normalizeHexId(comment.paraId)
    if (paraId) usedPara.add(paraId)
    const durableId = normalizeHexId(comment.durableId)
    if (durableId) usedDurable.add(durableId)
  }

  return comments.map((comment) => {
    const existingPara = normalizeHexId(comment.paraId)
    const paraId = existingPara || nextHexId(usedPara, comment.id)
    const existingDurable = normalizeHexId(comment.durableId)
    let durableId = existingDurable
    if (!durableId) {
      durableId = usedDurable.has(paraId) ? nextHexId(usedDurable, paraId) : paraId
      usedDurable.add(durableId)
    }
    return {
      ...comment,
      paraId,
      durableId,
      parentParaId: comment.parentParaId ? normalizeHexId(comment.parentParaId) : comment.parentParaId,
    }
  })
}

export function stampCommentParaIds(commentsXml: string, comments: ParsedComment[]): string {
  const identified = assignCommentIdentifiers(comments)
  const byId = new Map(identified.map((comment) => [comment.id, comment]))
  const doc = parseXml(commentsXml)
  const root = doc.documentElement
  if (!root) return commentsXml
  if (!root.getAttribute('xmlns:w14')) root.setAttribute('xmlns:w14', W14_NS)

  for (const el of childElements(root)) {
    if (localName(el) !== 'comment') continue
    const comment = byId.get(attr(el, 'id') ?? '')
    if (!comment?.paraId) continue
    const paragraphs = descendants(el).filter((node) => localName(node) === 'p')
    const target = paragraphs[0]
    if (!target || attr(target, 'paraId')) continue
    target.setAttribute('w14:paraId', comment.paraId)
  }
  return serializeXml(doc)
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
  const comments = assignCommentIdentifiers(snapshot.comments)
  const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
${comments
  .map((comment) => {
    const paraId = comment.paraId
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
    return `  <w16cid:commentId w16cid:paraId="${escapeXml(comment.paraId)}" w16cid:durableId="${escapeXml(durable ?? '')}"/>`
  })
  .join('\n')}
</w16cid:commentsIds>`

  const extensibleXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">
${comments
  .map((comment) => {
    const durable = comment.durableId || comment.paraId
    const date = comment.dateUtc || comment.date || ''
    return `  <w16cex:commentExtensible w16cex:durableId="${escapeXml(durable ?? '')}" w16cex:dateUtc="${escapeXml(date)}"/>`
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

