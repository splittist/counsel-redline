import type {
  CommentChange,
  CommentDiffReport,
  CommentSnapshot,
  ParsedComment,
} from '../types'

function normalize(text: string): string {
  return text.replace(/\s+/g, ' ').trim().toLowerCase()
}

function matchComments(base: ParsedComment[], revised: ParsedComment[]): {
  pairs: Array<{ base: ParsedComment; revised: ParsedComment }>
  unmatchedBase: ParsedComment[]
  unmatchedRevised: ParsedComment[]
} {
  const usedRevised = new Set<ParsedComment>()
  const pairs: Array<{ base: ParsedComment; revised: ParsedComment }> = []

  const tryMatch = (predicate: (a: ParsedComment, b: ParsedComment) => boolean) => {
    for (const left of base) {
      if (pairs.some((pair) => pair.base === left)) continue
      const right = revised.find((candidate) => !usedRevised.has(candidate) && predicate(left, candidate))
      if (!right) continue
      usedRevised.add(right)
      pairs.push({ base: left, revised: right })
    }
  }

  // Match only persistent identities that were present in the source documents.
  // Empty IDs from legacy comments must not pair unrelated comments.
  tryMatch((a, b) => !!a.durableId && a.durableId === b.durableId)
  tryMatch((a, b) => !!a.paraId && a.paraId === b.paraId)
  tryMatch(
    (a, b) =>
      a.author === b.author &&
      normalize(a.text) === normalize(b.text) &&
      normalize(a.excerpt) === normalize(b.excerpt),
  )
  tryMatch(
    (a, b) =>
      a.author === b.author &&
      (a.date ?? '') === (b.date ?? '') &&
      normalize(a.excerpt) === normalize(b.excerpt),
  )

  return {
    pairs,
    unmatchedBase: base.filter((comment) => !pairs.some((pair) => pair.base === comment)),
    unmatchedRevised: revised.filter((comment) => !usedRevised.has(comment)),
  }
}

function changeFrom(comment: ParsedComment, kind: CommentChange['kind'], extra?: Partial<CommentChange>): CommentChange {
  return {
    kind,
    author: comment.author,
    timestamp: comment.dateUtc || comment.date,
    text: comment.text,
    richText: comment.richText,
    excerpt: comment.excerpt,
    resolved: comment.resolved,
    ...extra,
  }
}

export function diffComments(
  base: CommentSnapshot,
  revised: CommentSnapshot,
  names: { baseName: string; revisedName: string },
): CommentDiffReport {
  const { pairs, unmatchedBase, unmatchedRevised } = matchComments(base.comments, revised.comments)
  const changes: CommentChange[] = []
  let unchanged = 0

  const baseByPara = new Map(
    base.comments.filter((comment) => comment.paraId).map((comment) => [comment.paraId, comment]),
  )

  for (const pair of pairs) {
    const textChanged = normalize(pair.base.text) !== normalize(pair.revised.text)
    const resolvedChanged = pair.base.resolved !== pair.revised.resolved
    if (textChanged) {
      changes.push(
        changeFrom(pair.revised, 'edited', {
          previousText: pair.base.text,
        }),
      )
    }
    if (resolvedChanged) {
      changes.push(changeFrom(pair.revised, pair.revised.resolved ? 'resolved' : 'reopened'))
    }
    if (!textChanged && !resolvedChanged) unchanged += 1
  }

  for (const comment of unmatchedRevised) {
    const parent = comment.parentParaId ? baseByPara.get(comment.parentParaId) : undefined
    const parentSurvived = comment.parentParaId
      ? pairs.some((pair) => pair.base.paraId === comment.parentParaId || pair.revised.paraId === comment.parentParaId)
      : false
    if (comment.parentParaId && (parent || parentSurvived)) {
      changes.push(
        changeFrom(comment, 'reply-added', {
          threadAuthor: parent?.author ?? pairs.find((pair) => pair.revised.paraId === comment.parentParaId)?.revised.author,
        }),
      )
    } else {
      changes.push(changeFrom(comment, 'added'))
    }
  }

  for (const comment of unmatchedBase) {
    changes.push(changeFrom(comment, 'deleted'))
  }

  const summary = {
    added: changes.filter((change) => change.kind === 'added').length,
    deleted: changes.filter((change) => change.kind === 'deleted').length,
    edited: changes.filter((change) => change.kind === 'edited').length,
    repliesAdded: changes.filter((change) => change.kind === 'reply-added').length,
    resolved: changes.filter((change) => change.kind === 'resolved').length,
    reopened: changes.filter((change) => change.kind === 'reopened').length,
    unchanged,
  }

  return {
    baseName: names.baseName,
    revisedName: names.revisedName,
    generatedAt: new Date().toISOString(),
    summary,
    changes,
  }
}

export function commentDiffToMarkdown(report: CommentDiffReport): string {
  const lines = [
    `# Comment Diff Report`,
    ``,
    `- Base: ${report.baseName}`,
    `- Revised: ${report.revisedName}`,
    `- Generated: ${report.generatedAt}`,
    ``,
    `## Summary`,
    ``,
    `- Added: ${report.summary.added}`,
    `- Deleted: ${report.summary.deleted}`,
    `- Edited: ${report.summary.edited}`,
    `- New replies: ${report.summary.repliesAdded}`,
    `- Resolved: ${report.summary.resolved}`,
    `- Reopened: ${report.summary.reopened}`,
    `- Unchanged: ${report.summary.unchanged}`,
    ``,
    `## Changes`,
    ``,
  ]
  if (report.changes.length === 0) {
    lines.push('No comment changes.')
  }
  for (const change of report.changes) {
    lines.push(`### ${change.kind}`)
    lines.push(`- Author: ${change.author}`)
    if (change.timestamp) lines.push(`- Timestamp: ${change.timestamp}`)
    if (change.threadAuthor) lines.push(`- Thread: ${change.threadAuthor}`)
    if (change.previousText) lines.push(`- Previous: ${change.previousText}`)
    lines.push(`- Text: ${change.text}`)
    if (change.excerpt) lines.push(`- Anchor: ${change.excerpt}`)
    lines.push('')
  }
  return lines.join('\n')
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

export function commentDiffToHtml(report: CommentDiffReport): string {
  const rows = report.changes
    .map((change) => {
      const rich = change.richText
        .map((run) => {
          let text = escapeHtml(run.text)
          if (run.bold) text = `<strong>${text}</strong>`
          if (run.italic) text = `<em>${text}</em>`
          if (run.underline) text = `<u>${text}</u>`
          return text
        })
        .join('')
      return `<article class="change">
        <h3>${escapeHtml(change.kind)}</h3>
        <p><strong>${escapeHtml(change.author)}</strong> · ${escapeHtml(change.timestamp ?? 'undated')}</p>
        ${change.previousText ? `<p>Previous: ${escapeHtml(change.previousText)}</p>` : ''}
        <p>${rich || escapeHtml(change.text)}</p>
        ${change.excerpt ? `<blockquote>${escapeHtml(change.excerpt)}</blockquote>` : ''}
      </article>`
    })
    .join('\n')

  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8"/>
  <title>Comment Diff Report</title>
  <style>
    body { font-family: Georgia, serif; margin: 2rem; color: #1c2430; background: #f7f4ee; }
    h1 { font-weight: 500; }
    .change { background: white; border: 1px solid #ddd4c6; padding: 1rem 1.2rem; margin: 1rem 0; }
    blockquote { color: #4d5968; border-left: 3px solid #1f4d3a; margin: 0.6rem 0 0; padding-left: 0.8rem; }
  </style>
</head>
<body>
  <h1>Comment Diff Report</h1>
  <p>${escapeHtml(report.baseName)} → ${escapeHtml(report.revisedName)}</p>
  <p>Added ${report.summary.added} · Deleted ${report.summary.deleted} · Edited ${report.summary.edited} · Replies ${report.summary.repliesAdded} · Resolved ${report.summary.resolved} · Reopened ${report.summary.reopened}</p>
  ${rows || '<p>No comment changes.</p>'}
</body>
</html>`
}

