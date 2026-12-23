import JSZip from 'jszip'
import type { PairResult } from '../types'
import { commentDiffToHtml, commentDiffToMarkdown } from '../ooxml/commentDiff'
import { duplicateOutputFilenameMessage } from './filenames'

export function downloadBlob(filename: string, blob: Blob): void {
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement('a')
  anchor.href = url
  anchor.download = filename
  anchor.click()
  URL.revokeObjectURL(url)
}

export function downloadBytes(filename: string, bytes: Uint8Array, type: string): void {
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  downloadBlob(filename, new Blob([copy.buffer], { type }))
}

export function downloadText(filename: string, text: string, type: string): void {
  downloadBlob(filename, new Blob([text], { type }))
}

export async function buildResultsZipBytes(
  results: PairResult[],
  includeReports: boolean,
): Promise<Uint8Array> {
  const duplicateMessage = duplicateOutputFilenameMessage(results.map((result) => result.outputFilename))
  if (duplicateMessage) throw new Error(duplicateMessage)

  const zip = new JSZip()
  for (const result of results) {
    zip.file(result.outputFilename, result.redline)
    if (!includeReports) continue
    const stem = result.outputFilename.replace(/\.docx$/i, '')
    zip.file(`${stem}.comments.json`, JSON.stringify(result.commentReport, null, 2))
    zip.file(`${stem}.comments.md`, commentDiffToMarkdown(result.commentReport))
    zip.file(`${stem}.comments.html`, commentDiffToHtml(result.commentReport))
  }
  return zip.generateAsync({ type: 'uint8array' })
}

export async function downloadResultsZip(
  results: PairResult[],
  includeReports: boolean,
): Promise<void> {
  const bytes = await buildResultsZipBytes(results, includeReports)
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  downloadBlob('counsel-redline-export.zip', new Blob([copy.buffer], { type: 'application/zip' }))
}
