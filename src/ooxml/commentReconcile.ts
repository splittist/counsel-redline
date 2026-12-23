import type { CommentSnapshot, ParsedComment } from '../types'
import {
  assignCommentIdentifiers,
  buildModernCommentParts,
  parseCommentsFromPackage,
  stampCommentParaIds,
} from './comments'
import { ensureCommentPackageParts } from './relationships'
import {
  attr,
  descendants,
  localName,
  parseXml,
  serializeXml,
  type XmlElement,
} from './xml'
import { getText, readDocx, setText, writeDocx, type DocxPackage } from './zip'

function commentIdsInDocument(documentXml: string): Set<string> {
  const ids = new Set<string>()
  const doc = parseXml(documentXml)
  if (!doc.documentElement) return ids
  for (const el of descendants(doc.documentElement)) {
    const name = localName(el)
    if (name === 'commentRangeStart' || name === 'commentRangeEnd' || name === 'commentReference') {
      const id = attr(el, 'id')
      if (id) ids.add(id)
    }
  }
  return ids
}

function findParagraphContaining(root: XmlElement, excerpt: string): XmlElement | null {
  const needle = excerpt.replace(/\s+/g, ' ').trim()
  if (!needle) return null
  for (const paragraph of descendants(root).filter((el) => localName(el) === 'p')) {
    const text = (paragraph.textContent ?? '').replace(/\s+/g, ' ')
    if (text.includes(needle)) return paragraph
  }
  return null
}

function reanchorComment(documentXml: string, comment: ParsedComment): string {
  const doc = parseXml(documentXml)
  const root = doc.documentElement
  if (!root) return documentXml
  const paragraph =
    findParagraphContaining(root, comment.excerpt) ??
    descendants(root).find((el) => localName(el) === 'p')
  if (!paragraph) return documentXml

  const start = doc.createElement('w:commentRangeStart')
  start.setAttribute('w:id', comment.id)
  const end = doc.createElement('w:commentRangeEnd')
  end.setAttribute('w:id', comment.id)
  const refRun = doc.createElement('w:r')
  const ref = doc.createElement('w:commentReference')
  ref.setAttribute('w:id', comment.id)
  refRun.appendChild(ref)

  const firstContent = [...paragraph.childNodes].find((node) => {
    return node.nodeType === 1 && localName(node as XmlElement) !== 'pPr'
  })
  if (firstContent) paragraph.insertBefore(start, firstContent)
  else paragraph.appendChild(start)
  paragraph.appendChild(end)
  paragraph.appendChild(refRun)
  return serializeXml(doc)
}

function sourceMatch(comment: ParsedComment, sources: ParsedComment[]): ParsedComment | undefined {
  return (
    sources.find((source) => source.durableId && source.durableId === comment.durableId) ??
    sources.find((source) => source.paraId && source.paraId === comment.paraId) ??
    sources.find((source) => source.author === comment.author && source.text === comment.text)
  )
}

function enrich(output: CommentSnapshot, sources: CommentSnapshot[]): CommentSnapshot {
  const sourceComments = sources.flatMap((snapshot) => snapshot.comments)
  return {
    ...output,
    comments: output.comments.map((comment) => {
      const match = sourceMatch(comment, sourceComments)
      if (!match) return comment
      return {
        ...comment,
        durableId: comment.durableId || match.durableId,
        parentParaId: comment.parentParaId || match.parentParaId,
        dateUtc: comment.dateUtc || match.dateUtc,
        excerpt: comment.excerpt || match.excerpt,
        richText: comment.richText.length ? comment.richText : match.richText,
        resolved: output.hasExtended ? comment.resolved : match.resolved,
      }
    }),
  }
}

function withAssignedIdentifiers(snapshot: CommentSnapshot): CommentSnapshot {
  return { ...snapshot, comments: assignCommentIdentifiers(snapshot.comments) }
}

function commentsXmlMissingParaIds(commentsXml: string): boolean {
  const doc = parseXml(commentsXml)
  if (!doc.documentElement) return false
  for (const el of descendants(doc.documentElement)) {
    if (localName(el) !== 'comment') continue
    const paragraphs = descendants(el).filter((node) => localName(node) === 'p')
    if (paragraphs[0] && !attr(paragraphs[0], 'paraId')) return true
  }
  return false
}

function stampRetainedCommentParaIds(pkg: DocxPackage, snapshot: CommentSnapshot): boolean {
  const commentsXml = getText(pkg, 'word/comments.xml')
  if (!commentsXml || !snapshot.comments.length) return false
  if (!commentsXmlMissingParaIds(commentsXml)) return false
  setText(pkg, 'word/comments.xml', stampCommentParaIds(commentsXml, snapshot.comments))
  return true
}

function fillMissingModernParts(pkg: DocxPackage, snapshot: CommentSnapshot): boolean {
  const identified = withAssignedIdentifiers(snapshot)
  const generated = buildModernCommentParts(identified)
  let filled = stampRetainedCommentParaIds(pkg, identified)
  if (!pkg.files.has('word/comments.xml') && identified.comments.length) {
    setText(pkg, 'word/comments.xml', generated['word/comments.xml'])
    filled = true
  }
  if (identified.comments.length && !pkg.files.has('word/commentsExtended.xml')) {
    setText(pkg, 'word/commentsExtended.xml', generated['word/commentsExtended.xml'])
    filled = true
  }
  if (identified.comments.length && !pkg.files.has('word/commentsIds.xml')) {
    setText(pkg, 'word/commentsIds.xml', generated['word/commentsIds.xml'])
    filled = true
  }
  if (identified.comments.length && !pkg.files.has('word/commentsExtensible.xml')) {
    setText(pkg, 'word/commentsExtensible.xml', generated['word/commentsExtensible.xml'])
    filled = true
  }
  return filled
}

function restoreFromSources(pkg: DocxPackage, revised: CommentSnapshot, base: CommentSnapshot): CommentSnapshot {
  const source = withAssignedIdentifiers(revised.comments.length ? revised : base)
  const generated = buildModernCommentParts(source)
  for (const [path, xml] of Object.entries(generated)) setText(pkg, path, xml)
  return source
}

export async function reconcileComments(
  redline: Uint8Array,
  baseBytes: Uint8Array,
  revisedBytes: Uint8Array,
): Promise<{ bytes: Uint8Array; warnings: string[] }> {
  const warnings: string[] = []
  const outputPkg = await readDocx(redline)
  const baseSnap = parseCommentsFromPackage(await readDocx(baseBytes))
  const revisedSnap = parseCommentsFromPackage(await readDocx(revisedBytes))
  let outputSnap = parseCommentsFromPackage(outputPkg)

  const sourceHasComments = baseSnap.comments.length + revisedSnap.comments.length > 0
  if (!sourceHasComments && outputSnap.comments.length === 0) {
    return { bytes: redline, warnings }
  }

  if (outputSnap.comments.length === 0 && sourceHasComments) {
    warnings.push('Comparison output dropped comments; restored them from the source documents.')
    outputSnap = restoreFromSources(outputPkg, revisedSnap, baseSnap)
  } else {
    outputSnap = withAssignedIdentifiers(enrich(outputSnap, [revisedSnap, baseSnap]))
  }

  let documentXml = getText(outputPkg, 'word/document.xml') ?? ''
  const anchored = commentIdsInDocument(documentXml)
  let reanchored = 0
  for (const comment of outputSnap.comments) {
    if (!anchored.has(comment.id)) {
      documentXml = reanchorComment(documentXml, comment)
      anchored.add(comment.id)
      reanchored += 1
    }
  }
  if (reanchored > 0) {
    warnings.push(`Re-anchored ${reanchored} comment${reanchored === 1 ? '' : 's'} in the redline.`)
    setText(outputPkg, 'word/document.xml', documentXml)
  }

  if (fillMissingModernParts(outputPkg, outputSnap)) {
    warnings.push('Restored modern comment parts so threads and resolved status remain valid in Word.')
  }
  if (outputSnap.comments.length) ensureCommentPackageParts(outputPkg)
  return { bytes: await writeDocx(outputPkg), warnings }
}
