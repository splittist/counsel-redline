export function normalizeOutputFilename(filename: string): string {
  return filename.trim().toLowerCase()
}

export function duplicateOutputFilenames(filenames: string[]): string[] {
  const counts = new Map<string, number>()
  const labels = new Map<string, string>()
  for (const filename of filenames) {
    const key = normalizeOutputFilename(filename)
    if (!key) continue
    counts.set(key, (counts.get(key) ?? 0) + 1)
    if (!labels.has(key)) labels.set(key, filename.trim())
  }
  return [...counts.entries()].filter(([, count]) => count > 1).map(([key]) => labels.get(key) ?? key)
}

export function disambiguateOutputFilename(desired: string, existing: Iterable<string>): string {
  const used = new Set([...existing].map((name) => normalizeOutputFilename(name)).filter(Boolean))
  const trimmed = desired.trim() || 'comparison_redline.docx'
  if (!used.has(normalizeOutputFilename(trimmed))) return trimmed
  const hasDocx = /\.docx$/i.test(trimmed)
  const stem = trimmed.replace(/\.docx$/i, '')
  let index = 2
  while (true) {
    const candidate = hasDocx ? `${stem}-${index}.docx` : `${trimmed}-${index}`
    if (!used.has(normalizeOutputFilename(candidate))) return candidate
    index += 1
  }
}

export function duplicateOutputFilenameMessage(filenames: string[]): string | null {
  const duplicates = duplicateOutputFilenames(filenames)
  if (!duplicates.length) return null
  const label = duplicates.length === 1 ? 'filename' : 'filenames'
  return `Duplicate output ${label}: ${duplicates.join(', ')}. Each comparison needs a unique export name.`
}
