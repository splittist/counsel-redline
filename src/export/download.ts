import JSZip from 'jszip'
import type { PairResult } from '../types'
import { commentDiffToHtml, commentDiffToMarkdown } from '../ooxml/commentDiff'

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

export async function downloadResultsZip(
  results: PairResult[],
  includeReports: boolean,
): Promise<void> {
  const zip = new JSZip()
  for (const result of results) {
    zip.file(result.outputFilename, result.redline)
    if (!includeReports) continue
    const stem = result.outputFilename.replace(/\.docx$/i, '')
    zip.file(`${stem}.comments.json`, JSON.stringify(result.commentReport, null, 2))
    zip.file(`${stem}.comments.md`, commentDiffToMarkdown(result.commentReport))
    zip.file(`${stem}.comments.html`, commentDiffToHtml(result.commentReport))
  }
  const blob = await zip.generateAsync({ type: 'blob' })
  downloadBlob('counsel-redline-export.zip', blob)
}
