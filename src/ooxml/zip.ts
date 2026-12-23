import JSZip from 'jszip'

export interface DocxPackage {
  files: Map<string, Uint8Array>
}

function normalizePath(path: string): string {
  return path.replace(/\\/g, '/').replace(/^\.\//, '')
}

export async function readDocx(bytes: Uint8Array): Promise<DocxPackage> {
  const zip = await JSZip.loadAsync(bytes)
  const files = new Map<string, Uint8Array>()
  const entries = Object.values(zip.files)
  for (const entry of entries) {
    if (entry.dir) continue
    files.set(normalizePath(entry.name), await entry.async('uint8array'))
  }
  return { files }
}

export async function writeDocx(pkg: DocxPackage): Promise<Uint8Array> {
  const zip = new JSZip()
  const names = [...pkg.files.keys()].sort((a, b) => {
    if (a === '[Content_Types].xml') return -1
    if (b === '[Content_Types].xml') return 1
    return a.localeCompare(b)
  })
  for (const name of names) {
    zip.file(name, pkg.files.get(name)!)
  }
  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  })
}

export function getText(pkg: DocxPackage, path: string): string | null {
  const bytes = pkg.files.get(path)
  if (!bytes) return null
  return new TextDecoder('utf-8').decode(bytes)
}

export function setText(pkg: DocxPackage, path: string, text: string): void {
  pkg.files.set(path, new TextEncoder().encode(text))
}

export function listStoryParts(pkg: DocxPackage): string[] {
  return [...pkg.files.keys()].filter((name) => {
    if (name === 'word/document.xml') return true
    if (/^word\/header\d*\.xml$/i.test(name)) return true
    if (/^word\/footer\d*\.xml$/i.test(name)) return true
    if (name === 'word/footnotes.xml' || name === 'word/endnotes.xml') return true
    return false
  })
}

export function hasPart(pkg: DocxPackage, path: string): boolean {
  return pkg.files.has(path)
}
