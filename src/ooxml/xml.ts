import {
  DOMParser,
  XMLSerializer,
  type Document as XmlDocument,
  type Element as XmlElement,
  type Node as XmlNode,
} from '@xmldom/xmldom'

export type { XmlDocument, XmlElement, XmlNode }

const ELEMENT_NODE = 1

export function parseXml(xml: string): XmlDocument {
  const doc = new DOMParser().parseFromString(xml, 'application/xml')
  const parseError = doc.getElementsByTagName('parsererror')[0]
  if (parseError) {
    throw new Error(`Invalid OOXML: ${parseError.textContent ?? 'parse error'}`)
  }
  return doc
}

export function serializeXml(doc: XmlDocument): string {
  const serialized = new XMLSerializer().serializeToString(doc)
  if (serialized.startsWith('<?xml')) return serialized
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialized}`
}

export function isElement(node: XmlNode | null | undefined): node is XmlElement {
  return !!node && node.nodeType === ELEMENT_NODE
}

export function localName(node: XmlNode): string {
  const name = node.localName || node.nodeName
  const colon = name.indexOf(':')
  return colon >= 0 ? name.slice(colon + 1) : name
}

export function childElements(node: XmlNode): XmlElement[] {
  const out: XmlElement[] = []
  for (let child = node.firstChild; child; child = child.nextSibling) {
    if (isElement(child)) out.push(child)
  }
  return out
}

export function descendants(root: XmlNode): XmlElement[] {
  const out: XmlElement[] = []
  const visit = (node: XmlNode) => {
    for (const child of childElements(node)) {
      out.push(child)
      visit(child)
    }
  }
  visit(root)
  return out
}

export function attr(el: XmlElement, name: string): string | null {
  if (el.hasAttribute(name)) return el.getAttribute(name)
  const prefixed = el.getAttribute(`w:${name}`)
  if (prefixed != null) return prefixed
  for (let i = 0; i < el.attributes.length; i += 1) {
    const item = el.attributes.item(i)
    if (!item) continue
    const local = item.localName || item.name.split(':').pop()
    if (local === name) return item.value
  }
  return null
}

export function setAttr(el: XmlElement, qualifiedName: string, value: string): void {
  el.setAttribute(qualifiedName, value)
}

export function textOf(node: XmlNode): string {
  let text = ''
  const visit = (current: XmlNode) => {
    if (current.nodeType === 3 || current.nodeType === 4) {
      text += current.nodeValue ?? ''
      return
    }
    if (isElement(current)) {
      const name = localName(current)
      if (name === 'tab') text += '\t'
      if (name === 'br' || name === 'cr') text += '\n'
    }
    for (let child = current.firstChild; child; child = child.nextSibling) visit(child)
  }
  visit(node)
  return text
}

export function removeNode(node: XmlNode): void {
  node.parentNode?.removeChild(node)
}

export function unwrap(el: XmlElement): void {
  const parent = el.parentNode
  if (!parent) return
  while (el.firstChild) parent.insertBefore(el.firstChild, el)
  parent.removeChild(el)
}

export function insertAfter(reference: XmlNode, node: XmlNode): void {
  const parent = reference.parentNode
  if (!parent) return
  if (reference.nextSibling) parent.insertBefore(node, reference.nextSibling)
  else parent.appendChild(node)
}
