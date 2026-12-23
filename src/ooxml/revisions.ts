import type { PreCleanMode } from '../types'
import {
  attr,
  childElements,
  descendants,
  isElement,
  localName,
  parseXml,
  removeNode,
  serializeXml,
  unwrap,
  type XmlElement,
  type XmlNode,
} from './xml'
import { getText, listStoryParts, readDocx, setText, writeDocx, type DocxPackage } from './zip'

const DELETE_ON_ACCEPT = new Set(['del', 'moveFrom'])
const DELETE_ON_REJECT = new Set(['ins', 'moveTo'])
const UNWRAP_ON_ACCEPT = new Set(['ins', 'moveTo'])
const UNWRAP_ON_REJECT = new Set(['del', 'moveFrom'])
const RANGE_MARKERS = new Set([
  'moveFromRangeStart',
  'moveFromRangeEnd',
  'moveToRangeStart',
  'moveToRangeEnd',
  'customXmlInsRangeStart',
  'customXmlInsRangeEnd',
  'customXmlDelRangeStart',
  'customXmlDelRangeEnd',
  'customXmlMoveFromRangeStart',
  'customXmlMoveFromRangeEnd',
  'customXmlMoveToRangeStart',
  'customXmlMoveToRangeEnd',
])
const PROPERTY_CHANGES = new Set([
  'rPrChange',
  'pPrChange',
  'sectPrChange',
  'tblPrChange',
  'tblGridChange',
  'trPrChange',
  'tcPrChange',
  'tblPrExChange',
  'numberingChange',
])

function convertDeletedText(node: XmlNode): void {
  if (!isElement(node)) return
  if (localName(node) === 'delText') {
    const replacement = node.ownerDocument!.createElement('w:t')
    const space = attr(node, 'space')
    if (space) replacement.setAttribute('xml:space', space)
    else if ((node.textContent ?? '').startsWith(' ') || (node.textContent ?? '').endsWith(' ')) {
      replacement.setAttribute('xml:space', 'preserve')
    }
    while (node.firstChild) replacement.appendChild(node.firstChild)
    node.parentNode?.replaceChild(replacement, node)
    return
  }
  if (localName(node) === 'delInstrText') {
    const replacement = node.ownerDocument!.createElement('w:instrText')
    while (node.firstChild) replacement.appendChild(node.firstChild)
    node.parentNode?.replaceChild(replacement, node)
    return
  }
  for (const child of [...childElements(node)]) convertDeletedText(child)
}

function paragraphMarkElement(paragraph: XmlElement): XmlElement | null {
  const pPr = childElements(paragraph).find((el) => localName(el) === 'pPr')
  if (!pPr) return null
  const rPr = childElements(pPr).find((el) => localName(el) === 'rPr')
  if (!rPr) return null
  return childElements(rPr).find((el) => localName(el) === 'ins' || localName(el) === 'del') ?? null
}

function shouldConsumeParagraphMark(kind: string, mode: 'accept' | 'reject'): boolean {
  return (mode === 'accept' && kind === 'del') || (mode === 'reject' && kind === 'ins')
}

function stripParagraphMarkRevisions(paragraph: XmlElement): void {
  const pPr = childElements(paragraph).find((el) => localName(el) === 'pPr')
  const rPr = pPr ? childElements(pPr).find((el) => localName(el) === 'rPr') : undefined
  if (!rPr) return
  for (const mark of childElements(rPr)) {
    if (localName(mark) === 'ins' || localName(mark) === 'del') removeNode(mark)
  }
}

function nextParagraphSibling(paragraph: XmlElement): XmlElement | null {
  let next = paragraph.nextSibling
  while (next && !isElement(next)) next = next.nextSibling
  if (!next || !isElement(next) || localName(next) !== 'p') return null
  return next
}

function mergeWithNextParagraph(paragraph: XmlElement): boolean {
  const next = nextParagraphSibling(paragraph)
  if (!next) {
    stripParagraphMarkRevisions(paragraph)
    return false
  }
  const currentPPr = childElements(paragraph).find((el) => localName(el) === 'pPr')
  const nextPPr = childElements(next).find((el) => localName(el) === 'pPr')
  if (currentPPr) removeNode(currentPPr)
  if (nextPPr) paragraph.insertBefore(nextPPr, paragraph.firstChild)
  for (const child of [...childElements(next)]) {
    if (localName(child) === 'pPr') continue
    paragraph.appendChild(child)
  }
  removeNode(next)
  return true
}

function isDeferredRevisionMarker(node: XmlElement): boolean {
  const parent = node.parentNode
  if (!isElement(parent)) return false
  const parentName = localName(parent)
  // Paragraph-mark revisions live under pPr/rPr; row revisions live under trPr.
  return parentName === 'rPr' || parentName === 'trPr'
}

function resolveContent(node: XmlNode, mode: 'accept' | 'reject'): void {
  for (const child of [...childElements(node)]) resolveContent(child, mode)
  if (!isElement(node) || node === node.ownerDocument?.documentElement) return
  const name = localName(node)

  if (RANGE_MARKERS.has(name)) {
    removeNode(node)
    return
  }

  if (name === 'cellIns' || name === 'cellDel') {
    const cell = node.parentNode?.parentNode
    const dropCell =
      isElement(cell) &&
      localName(cell) === 'tc' &&
      ((mode === 'accept' && name === 'cellDel') || (mode === 'reject' && name === 'cellIns'))
    if (dropCell && isElement(cell)) removeNode(cell)
    else removeNode(node)
    return
  }

  if ((mode === 'accept' && DELETE_ON_ACCEPT.has(name)) || (mode === 'reject' && DELETE_ON_REJECT.has(name))) {
    if (isDeferredRevisionMarker(node)) return
    removeNode(node)
    return
  }

  if ((mode === 'accept' && UNWRAP_ON_ACCEPT.has(name)) || (mode === 'reject' && UNWRAP_ON_REJECT.has(name))) {
    if (isDeferredRevisionMarker(node)) return
    if (mode === 'reject') convertDeletedText(node)
    unwrap(node)
  }
}

function resolvePropertyChanges(root: XmlElement, mode: 'accept' | 'reject'): void {
  for (const change of descendants(root).filter((el) => PROPERTY_CHANGES.has(localName(el)))) {
    const parent = change.parentNode
    if (!isElement(parent)) {
      removeNode(change)
      continue
    }
    if (mode === 'accept' || localName(change) === 'numberingChange') {
      removeNode(change)
      continue
    }
    const previous = childElements(change)[0]
    if (!previous) {
      removeNode(change)
      continue
    }
    const restored = previous.cloneNode(true)
    const grand = parent.parentNode
    if (grand) grand.replaceChild(restored, parent)
  }
}

function resolveRowRevisions(root: XmlElement, mode: 'accept' | 'reject'): void {
  for (const row of descendants(root).filter((el) => localName(el) === 'tr')) {
    const trPr = childElements(row).find((el) => localName(el) === 'trPr')
    if (!trPr) continue
    const mark = childElements(trPr).find((el) => localName(el) === 'ins' || localName(el) === 'del')
    if (!mark) continue
    const kind = localName(mark)
    const drop =
      (mode === 'accept' && kind === 'del') || (mode === 'reject' && kind === 'ins')
    if (drop) removeNode(row)
    else removeNode(mark)
  }
}

function resolveParagraphMarks(root: XmlElement, mode: 'accept' | 'reject'): void {
  const paragraphs = descendants(root).filter((el) => localName(el) === 'p')
  for (const paragraph of paragraphs) {
    if (!paragraph.parentNode) continue
    while (paragraph.parentNode) {
      const mark = paragraphMarkElement(paragraph)
      if (!mark) break
      const kind = localName(mark)
      if (!shouldConsumeParagraphMark(kind, mode)) {
        removeNode(mark)
        break
      }
      if (!mergeWithNextParagraph(paragraph)) break
    }
  }
}

export function resolveRevisionsInXml(xml: string, mode: 'accept' | 'reject'): string {
  const doc = parseXml(xml)
  const root = doc.documentElement
  if (!root) return xml
  resolveRowRevisions(root, mode)
  resolveContent(root, mode)
  resolveParagraphMarks(root, mode)
  resolvePropertyChanges(root, mode)
  return serializeXml(doc)
}

export function documentHasTrackedChanges(pkg: DocxPackage): boolean {
  for (const part of listStoryParts(pkg)) {
    const xml = getText(pkg, part)
    if (!xml) continue
    if (/<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b/.test(xml)) return true
  }
  return false
}

export async function preCleanDocx(bytes: Uint8Array, mode: PreCleanMode): Promise<Uint8Array> {
  if (mode === 'none') return bytes
  const pkg = await readDocx(bytes)
  for (const part of listStoryParts(pkg)) {
    const xml = getText(pkg, part)
    if (!xml) continue
    setText(pkg, part, resolveRevisionsInXml(xml, mode))
  }
  return writeDocx(pkg)
}

export function stripFormattingRevisionsXml(xml: string): string {
  const doc = parseXml(xml)
  const root = doc.documentElement
  if (!root) return xml
  for (const change of descendants(root).filter((el) => PROPERTY_CHANGES.has(localName(el)))) {
    removeNode(change)
  }
  return serializeXml(doc)
}

export async function stripFormattingRevisions(bytes: Uint8Array): Promise<Uint8Array> {
  const pkg = await readDocx(bytes)
  for (const part of listStoryParts(pkg)) {
    const xml = getText(pkg, part)
    if (!xml) continue
    setText(pkg, part, stripFormattingRevisionsXml(xml))
  }
  return writeDocx(pkg)
}

export function countRevisionMetrics(xml: string): {
  insertions: number
  deletions: number
  moves: number
  formatChanges: number
} {
  const doc = parseXml(xml)
  const root = doc.documentElement
  if (!root) return { insertions: 0, deletions: 0, moves: 0, formatChanges: 0 }
  let insertions = 0
  let deletions = 0
  let moves = 0
  let formatChanges = 0
  for (const el of descendants(root)) {
    const name = localName(el)
    const parent = el.parentNode
    const inMark = isElement(parent) && localName(parent) === 'rPr'
    if (name === 'ins' && !inMark) insertions += 1
    if (name === 'del' && !inMark) deletions += 1
    if (name === 'moveFrom') moves += 1
    if (PROPERTY_CHANGES.has(name)) formatChanges += 1
  }
  return { insertions, deletions, moves, formatChanges }
}
