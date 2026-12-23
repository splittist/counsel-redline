import type { UploadedDoc } from './types'
import { extractMetadata } from './ooxml/metadata'

function isDocx(file: File): boolean {
  return file.name.toLowerCase().endsWith('.docx')
}

async function toUploaded(file: File, relativePath: string): Promise<UploadedDoc | null> {
  if (!isDocx(file)) return null
  const bytes = new Uint8Array(await file.arrayBuffer())
  let meta = {}
  try {
    meta = await extractMetadata(bytes)
  } catch {
    meta = {}
  }
  return {
    id: crypto.randomUUID(),
    name: file.name,
    relativePath: relativePath || file.name,
    size: file.size,
    lastModified: file.lastModified,
    bytes,
    ...meta,
  }
}

export async function filesFromList(list: FileList | File[]): Promise<UploadedDoc[]> {
  const files = [...list]
  const uploaded: UploadedDoc[] = []
  for (const file of files) {
    const relativePath = (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name
    const doc = await toUploaded(file, relativePath)
    if (doc) uploaded.push(doc)
  }
  return uploaded
}

async function readEntry(entry: FileSystemEntry, prefix: string, out: UploadedDoc[]): Promise<void> {
  if (entry.isFile) {
    const file = await new Promise<File>((resolve, reject) => {
      ;(entry as FileSystemFileEntry).file(resolve, reject)
    })
    const doc = await toUploaded(file, `${prefix}${file.name}`)
    if (doc) out.push(doc)
    return
  }
  if (!entry.isDirectory) return
  const reader = (entry as FileSystemDirectoryEntry).createReader()
  const readBatch = (): Promise<FileSystemEntry[]> =>
    new Promise((resolve, reject) => reader.readEntries(resolve, reject))
  let batch = await readBatch()
  while (batch.length) {
    for (const child of batch) {
      await readEntry(child, `${prefix}${entry.name}/`, out)
    }
    batch = await readBatch()
  }
}

export async function filesFromDrop(event: DragEvent): Promise<UploadedDoc[]> {
  const items = event.dataTransfer?.items
  if (items && [...items].some((item) => typeof item.webkitGetAsEntry === 'function')) {
    const uploaded: UploadedDoc[] = []
    const entries = [...items]
      .map((item) => item.webkitGetAsEntry?.())
      .filter((entry): entry is FileSystemEntry => !!entry)
    for (const entry of entries) {
      if (entry.isDirectory) await readEntry(entry, '', uploaded)
      else await readEntry(entry, '', uploaded)
    }
    if (uploaded.length) return uploaded
  }
  return filesFromList(event.dataTransfer?.files ?? [])
}

export async function sampleToUploaded(
  samples: Array<{ name: string; relativePath: string; bytes: Uint8Array }>,
): Promise<UploadedDoc[]> {
  const uploaded: UploadedDoc[] = []
  for (const sample of samples) {
    const meta = await extractMetadata(sample.bytes)
    uploaded.push({
      id: crypto.randomUUID(),
      name: sample.name,
      relativePath: sample.relativePath,
      size: sample.bytes.byteLength,
      lastModified: Date.now(),
      bytes: sample.bytes,
      ...meta,
    })
  }
  return uploaded
}
