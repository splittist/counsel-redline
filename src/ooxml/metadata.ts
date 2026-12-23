import { descendants, localName, parseXml, textOf } from './xml'
import { getText, readDocx } from './zip'

export interface DocMetadata {
  title?: string
  author?: string
  firstHeading?: string
}

function coreValue(xml: string, names: string[]): string | undefined {
  const doc = parseXml(xml)
  if (!doc.documentElement) return undefined
  for (const el of descendants(doc.documentElement)) {
    if (names.includes(localName(el))) {
      const value = (el.textContent ?? '').trim()
      if (value) return value
    }
  }
  return undefined
}

function firstHeadingFromDocument(xml: string): string | undefined {
  const doc = parseXml(xml)
  if (!doc.documentElement) return undefined
  const paragraphs = descendants(doc.documentElement).filter((el) => localName(el) === 'p')
  for (const paragraph of paragraphs) {
    const style = descendants(paragraph).find((el) => localName(el) === 'pStyle')
    const styleVal = style?.getAttribute('w:val') || style?.getAttribute('val') || ''
    const text = textOf(paragraph).replace(/\s+/g, ' ').trim()
    if (!text) continue
    if (/heading|title/i.test(styleVal) || text.length <= 80) return text
  }
  return undefined
}

export async function extractMetadata(bytes: Uint8Array): Promise<DocMetadata> {
  const pkg = await readDocx(bytes)
  const core = getText(pkg, 'docProps/core.xml')
  const documentXml = getText(pkg, 'word/document.xml')
  return {
    title: core ? coreValue(core, ['title']) : undefined,
    author: core ? coreValue(core, ['creator']) : undefined,
    firstHeading: documentXml ? firstHeadingFromDocument(documentXml) : undefined,
  }
}
