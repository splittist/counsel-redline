import type { ComparisonJob, PairResult, UploadedDoc } from '../types'
import { diffComments } from '../ooxml/commentDiff'
import { parseComments } from '../ooxml/comments'
import { reconcileComments } from '../ooxml/commentReconcile'
import { countRevisionMetrics, preCleanDocx, stripFormattingRevisions } from '../ooxml/revisions'
import { getText, readDocx } from '../ooxml/zip'
import type { CompareEngine } from './client'

export async function runComparisonJob(
  job: ComparisonJob,
  files: Map<string, UploadedDoc>,
  engine: CompareEngine,
  options: { suppressFormatting: boolean },
): Promise<PairResult> {
  const base = files.get(job.baseFileId)
  const revised = files.get(job.revisedFileId)
  if (!base || !revised) throw new Error('Comparison references a file that is no longer loaded.')

  const cleanedBase = await preCleanDocx(base.bytes, job.preCleanBase)
  const cleanedRevised = await preCleanDocx(revised.bytes, job.preCleanRevised)

  const baseComments = await parseComments(cleanedBase)
  const revisedComments = await parseComments(cleanedRevised)
  const commentReport = diffComments(baseComments, revisedComments, {
    baseName: base.relativePath || base.name,
    revisedName: revised.relativePath || revised.name,
  })

  let redline = await engine.compare(cleanedBase, cleanedRevised, {
    author: job.author,
    detectMoves: true,
    trackFormatting: !options.suppressFormatting,
  })

  if (options.suppressFormatting) {
    redline = await stripFormattingRevisions(redline)
  }

  const reconciled = await reconcileComments(redline, cleanedBase, cleanedRevised)
  redline = reconciled.bytes

  const pkg = await readDocx(redline)
  const documentXml = getText(pkg, 'word/document.xml') ?? ''
  const counts = countRevisionMetrics(documentXml)
  const commentChanges =
    commentReport.summary.added +
    commentReport.summary.deleted +
    commentReport.summary.edited +
    commentReport.summary.repliesAdded +
    commentReport.summary.resolved +
    commentReport.summary.reopened

  return {
    jobId: job.id,
    outputFilename: job.outputFilename,
    redline,
    metrics: {
      insertions: counts.insertions,
      deletions: counts.deletions,
      moves: counts.moves,
      formatChanges: counts.formatChanges,
      commentChanges,
    },
    commentReport,
    warnings: reconciled.warnings,
  }
}
