import { parseXml, serializeXml, descendants, attr, localName } from './xml'
import { getText, setText, type DocxPackage } from './zip'

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'

export const COMMENT_PARTS = [
  {
    path: 'word/comments.xml',
    relType: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
    target: 'comments.xml',
  },
  {
    path: 'word/commentsExtended.xml',
    relType: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
    target: 'commentsExtended.xml',
  },
  {
    path: 'word/commentsIds.xml',
    relType: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml',
    target: 'commentsIds.xml',
  },
  {
    path: 'word/commentsExtensible.xml',
    relType: 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml',
    target: 'commentsExtensible.xml',
  },
] as const

function nextRelId(existing: Set<string>): string {
  let i = 1
  while (existing.has(`rId${i}`)) i += 1
  return `rId${i}`
}

export function ensureCommentPackageParts(pkg: DocxPackage): void {
  const relsPath = 'word/_rels/document.xml.rels'
  const relsXml =
    getText(pkg, relsPath) ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${REL_NS}"></Relationships>`
  const relsDoc = parseXml(relsXml)
  const relsRoot = relsDoc.documentElement
  if (!relsRoot) throw new Error('document.xml.rels is missing a root element')

  const existingIds = new Set<string>()
  const existingTypes = new Set<string>()
  for (const rel of descendants(relsRoot)) {
    if (localName(rel) !== 'Relationship') continue
    const id = attr(rel, 'Id')
    const type = attr(rel, 'Type')
    if (id) existingIds.add(id)
    if (type) existingTypes.add(type)
  }

  for (const part of COMMENT_PARTS) {
    if (!pkg.files.has(part.path)) continue
    if (existingTypes.has(part.relType)) continue
    const rel = relsDoc.createElementNS(REL_NS, 'Relationship')
    const id = nextRelId(existingIds)
    existingIds.add(id)
    existingTypes.add(part.relType)
    rel.setAttribute('Id', id)
    rel.setAttribute('Type', part.relType)
    rel.setAttribute('Target', part.target)
    relsRoot.appendChild(rel)
  }
  setText(pkg, relsPath, serializeXml(relsDoc))

  const ctPath = '[Content_Types].xml'
  const ctXml = getText(pkg, ctPath)
  if (!ctXml) throw new Error('DOCX is missing [Content_Types].xml')
  const ctDoc = parseXml(ctXml)
  const ctRoot = ctDoc.documentElement
  if (!ctRoot) throw new Error('[Content_Types].xml is missing a root element')
  const existingOverrides = new Set<string>()
  for (const node of descendants(ctRoot)) {
    if (localName(node) !== 'Override') continue
    const partName = attr(node, 'PartName')
    if (partName) existingOverrides.add(partName)
  }
  for (const part of COMMENT_PARTS) {
    if (!pkg.files.has(part.path)) continue
    const partName = `/${part.path}`
    if (existingOverrides.has(partName)) continue
    const override = ctDoc.createElementNS(CT_NS, 'Override')
    override.setAttribute('PartName', partName)
    override.setAttribute('ContentType', part.contentType)
    ctRoot.appendChild(override)
    existingOverrides.add(partName)
  }
  setText(pkg, ctPath, serializeXml(ctDoc))
}

export function removeMissingCommentDeclarations(pkg: DocxPackage): void {
  const present = new Set(COMMENT_PARTS.filter((part) => pkg.files.has(part.path)).map((part) => part.relType))
  const relsPath = 'word/_rels/document.xml.rels'
  const relsXml = getText(pkg, relsPath)
  if (relsXml) {
    const relsDoc = parseXml(relsXml)
    const relsRoot = relsDoc.documentElement
    if (relsRoot) {
      for (const rel of [...descendants(relsRoot)]) {
        if (localName(rel) !== 'Relationship') continue
        const type = attr(rel, 'Type')
        if (type && COMMENT_PARTS.some((part) => part.relType === type) && !present.has(type as (typeof COMMENT_PARTS)[number]['relType'])) {
          rel.parentNode?.removeChild(rel)
        }
      }
      setText(pkg, relsPath, serializeXml(relsDoc))
    }
  }
}
