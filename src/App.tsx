import { useEffect, useMemo, useRef, useState } from 'react'
import { getBrowserEngine } from './engine/client'
import { runComparisonJob } from './engine/pipeline'
import { downloadBytes, downloadResultsZip, downloadText } from './export/download'
import { disambiguateOutputFilename, duplicateOutputFilenameMessage } from './export/filenames'
import { filesFromDrop, filesFromList, sampleToUploaded } from './files'
import {
  consecutiveAndCumulative,
  defaultOutputName,
  jobsFromSuggestions,
  suggestMatches,
} from './matching/heuristic'
import { commentDiffToHtml, commentDiffToMarkdown } from './ooxml/commentDiff'
import { buildManifest, buildRecipePrompt } from './recipe/manifest'
import { generateRecipeWithLlm, loadLlmSettings, saveLlmSettings } from './recipe/llm'
import { recipeFromJobs, validateRecipe } from './recipe/validate'
import { buildSampleDealSet } from './samples/dealSet'
import type {
  AppSettings,
  ComparisonJob,
  LlmSettings,
  PairResult,
  PreCleanMode,
  UploadedDoc,
} from './types'

const DEFAULT_SETTINGS: AppSettings = {
  author: 'Counsel',
  suppressFormatting: true,
  includeMetadataInManifest: true,
  includeCommentReportsInZip: true,
  defaultPreCleanBase: 'none',
  defaultPreCleanRevised: 'accept',
}

const PRESETS = [
  {
    label: 'Cumulative + incremental redlines',
    text: 'For each document family, create incremental redlines between consecutive versions and a cumulative redline from the earliest version to the latest. Accept existing tracked changes on markup drafts before comparing.',
  },
  {
    label: 'Clean vs latest markup',
    text: 'Compare each clean base agreement against the latest markup of the same agreement. Reject or accept prior tracked changes as needed so the redline shows only the current negotiation delta.',
  },
  {
    label: 'Counterparties vs one base',
    text: 'Treat the earliest clean agreement as the base and compare every counterparty markup against that same base.',
  },
]

function formatBytes(size: number): string {
  if (size < 1024) return `${size} B`
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`
  return `${(size / (1024 * 1024)).toFixed(1)} MB`
}

function countLabel(count: number, singular: string, plural: string): string {
  return `${count} ${count === 1 ? singular : plural}`
}

function fileLabel(files: UploadedDoc[], id: string): string {
  const file = files.find((item) => item.id === id)
  return file ? file.relativePath || file.name : 'Missing file'
}

export default function App() {
  const [files, setFiles] = useState<UploadedDoc[]>([])
  const [jobs, setJobs] = useState<ComparisonJob[]>([])
  const [results, setResults] = useState<PairResult[]>([])
  const [settings, setSettings] = useState<AppSettings>(DEFAULT_SETTINGS)
  const [llm, setLlm] = useState<LlmSettings>(() => loadLlmSettings())
  const [settingsOpen, setSettingsOpen] = useState(false)
  const [engineState, setEngineState] = useState<'warming' | 'ready' | 'error'>('warming')
  const [engineError, setEngineError] = useState('')
  const [busy, setBusy] = useState(false)
  const [progress, setProgress] = useState('')
  const [instructions, setInstructions] = useState(PRESETS[0].text)
  const [paste, setPaste] = useState('')
  const [recipeMessages, setRecipeMessages] = useState<{ errors: string[]; warnings: string[]; success: string }>({
    errors: [],
    warnings: [],
    success: '',
  })
  const [expanded, setExpanded] = useState<string | null>(null)
  const [dragOver, setDragOver] = useState(false)
  const fileInput = useRef<HTMLInputElement>(null)
  const folderInput = useRef<HTMLInputElement>(null)
  const recipeInput = useRef<HTMLInputElement>(null)

  const fileMap = useMemo(() => new Map(files.map((file) => [file.id, file])), [files])
  const duplicateJobOutputs = useMemo(
    () => duplicateOutputFilenameMessage(jobs.map((job) => job.outputFilename)),
    [jobs],
  )
  const duplicateResultOutputs = useMemo(
    () => duplicateOutputFilenameMessage(results.map((result) => result.outputFilename)),
    [results],
  )

  useEffect(() => {
    let cancelled = false
    getBrowserEngine()
      .prepare()
      .then(() => {
        if (!cancelled) setEngineState('ready')
      })
      .catch((error: unknown) => {
        if (!cancelled) {
          setEngineState('error')
          setEngineError(error instanceof Error ? error.message : String(error))
        }
      })
    return () => {
      cancelled = true
    }
  }, [])

  async function addFiles(incoming: UploadedDoc[]) {
    if (!incoming.length) return
    setFiles((current) => {
      const next = [...current, ...incoming]
      const suggestions = consecutiveAndCumulative(next)
      const fallback = suggestions.length ? suggestions : suggestMatches(next).slice(0, Math.max(1, next.length - 1))
      setJobs(
        jobsFromSuggestions(next, fallback, {
          author: settings.author,
          preCleanBase: settings.defaultPreCleanBase,
          preCleanRevised: settings.defaultPreCleanRevised,
        }),
      )
      return next
    })
    setResults([])
  }

  async function loadSamples() {
    const samples = await buildSampleDealSet()
    const uploaded = await sampleToUploaded(samples)
    setFiles(uploaded)
    const suggestions = consecutiveAndCumulative(uploaded)
    setJobs(
      jobsFromSuggestions(uploaded, suggestions, {
        author: settings.author,
        preCleanBase: 'none',
        preCleanRevised: 'accept',
      }).map((job) => {
        const revised = uploaded.find((file) => file.id === job.revisedFileId)
        if (revised?.name.includes('markup')) return { ...job, preCleanRevised: 'accept' }
        return job
      }),
    )
    setResults([])
  }

  function updateJob(id: string, patch: Partial<ComparisonJob>) {
    setJobs((current) => current.map((job) => (job.id === id ? { ...job, ...patch } : job)))
  }

  function updateJobFiles(id: string, patch: Pick<Partial<ComparisonJob>, 'baseFileId' | 'revisedFileId'>) {
    setJobs((current) =>
      current.map((job) => {
        if (job.id !== id) return job
        const next = { ...job, ...patch }
        const previousBase = files.find((file) => file.id === job.baseFileId)
        const previousRevised = files.find((file) => file.id === job.revisedFileId)
        const nextBase = files.find((file) => file.id === next.baseFileId)
        const nextRevised = files.find((file) => file.id === next.revisedFileId)
        if (
          previousBase &&
          previousRevised &&
          nextBase &&
          nextRevised &&
          job.outputFilename === defaultOutputName(previousBase, previousRevised)
        ) {
          next.outputFilename = disambiguateOutputFilename(
            defaultOutputName(nextBase, nextRevised),
            current.filter((item) => item.id !== id).map((item) => item.outputFilename),
          )
        }
        return next
      }),
    )
  }

  function addJob() {
    if (files.length < 2) return
    setJobs((current) => [
      ...current,
      {
        id: crypto.randomUUID(),
        baseFileId: files[0].id,
        revisedFileId: files[1].id,
        outputFilename: disambiguateOutputFilename(
          defaultOutputName(files[0], files[1]),
          current.map((job) => job.outputFilename),
        ),
        preCleanBase: settings.defaultPreCleanBase,
        preCleanRevised: settings.defaultPreCleanRevised,
        author: settings.author,
      },
    ])
  }

  async function runJobs() {
    if (!jobs.length) return
    if (duplicateJobOutputs) {
      setProgress(duplicateJobOutputs)
      return
    }
    setBusy(true)
    setResults([])
    const engine = getBrowserEngine()
    const nextResults: PairResult[] = []
    try {
      await engine.prepare()
      for (const [index, job] of jobs.entries()) {
        setProgress(`Comparing ${index + 1} of ${jobs.length}: ${job.outputFilename}`)
        const result = await runComparisonJob(job, fileMap, engine, {
          suppressFormatting: settings.suppressFormatting,
        })
        nextResults.push(result)
        setResults([...nextResults])
      }
      setProgress(`Finished ${nextResults.length} comparison${nextResults.length === 1 ? '' : 's'}.`)
    } catch (error) {
      setProgress(error instanceof Error ? error.message : String(error))
    } finally {
      setBusy(false)
    }
  }

  function applyRecipeText(text: string) {
    const validation = validateRecipe(text, files, settings.author)
    if (validation.ok) {
      setJobs(validation.jobs)
      setRecipeMessages({
        errors: [],
        warnings: validation.warnings,
        success: `Loaded ${countLabel(validation.jobs.length, 'comparison', 'comparisons')} from the recipe.`,
      })
      return
    }
    setRecipeMessages({ errors: validation.errors, warnings: validation.warnings, success: '' })
  }

  async function copyPrompt() {
    const manifest = buildManifest(files, settings.includeMetadataInManifest)
    const prompt = buildRecipePrompt(manifest, instructions)
    await navigator.clipboard.writeText(prompt)
    setProgress('Copied prompt and sanitized manifest. Document bodies were not included.')
  }

  async function generateRecipe() {
    setBusy(true)
    try {
      saveLlmSettings(llm)
      const manifest = buildManifest(files, settings.includeMetadataInManifest)
      const prompt = buildRecipePrompt(manifest, instructions)
      const text = await generateRecipeWithLlm(llm, prompt)
      setPaste(text)
      applyRecipeText(text)
    } catch (error) {
      setRecipeMessages({
        errors: [error instanceof Error ? error.message : String(error)],
        warnings: [],
        success: '',
      })
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="shell">
      <header className="topbar">
        <div>
          <p className="eyebrow">Local contract comparison</p>
          <h1>Counsel Redline</h1>
          <p className="lede">
            Compare Word contracts in the browser and download native tracked-change redlines with
            modern comment threads intact.
          </p>
        </div>
        <div className="top-actions">
          <span className="privacy-badge">100% Local — Files Never Leave Your Browser</span>
          <button className="ghost" onClick={() => setSettingsOpen(true)}>
            Settings
          </button>
        </div>
      </header>

      <section className="status-row">
        <span className={`pill ${engineState}`}>
          Engine {engineState === 'ready' ? 'ready' : engineState === 'warming' ? 'warming up' : engineState}
        </span>
        <span className="muted">docxodus 17.3.0 · DocxDiff · Web Worker</span>
        {engineError ? <span className="error-text">{engineError}</span> : null}
      </section>

      <section
        className={`dropzone ${dragOver ? 'over' : ''}`}
        onDragOver={(event) => {
          event.preventDefault()
          setDragOver(true)
        }}
        onDragLeave={() => setDragOver(false)}
        onDrop={(event) => {
          event.preventDefault()
          setDragOver(false)
          void filesFromDrop(event.nativeEvent).then(addFiles)
        }}
      >
        <div>
          <h2>Drop contracts or folders</h2>
          <p>Only .docx files are read. Relative folder paths are preserved when the browser provides them.</p>
        </div>
        <div className="drop-actions">
          <button onClick={() => fileInput.current?.click()}>Add files</button>
          <button className="ghost" onClick={() => folderInput.current?.click()}>
            Add folder
          </button>
          <button className="accent" onClick={() => void loadSamples()}>
            Load Sample Deal Set
          </button>
        </div>
        <input
          ref={fileInput}
          type="file"
          accept=".docx"
          multiple
          hidden
          onChange={(event) => {
            if (event.target.files) void filesFromList(event.target.files).then(addFiles)
            event.target.value = ''
          }}
        />
        <input
          ref={folderInput}
          type="file"
          multiple
          hidden
          {...({ webkitdirectory: '', directory: '' } as Record<string, string>)}
          onChange={(event) => {
            if (event.target.files) void filesFromList(event.target.files).then(addFiles)
            event.target.value = ''
          }}
        />
      </section>

      <section className="panel">
        <div className="panel-head">
          <h2>Document set</h2>
          <span className="muted">{files.length} file{files.length === 1 ? '' : 's'}</span>
        </div>
        {files.length === 0 ? (
          <p className="empty">Load the sample deal set or drop MSA and NDA drafts to begin.</p>
        ) : (
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>File</th>
                  <th>Path</th>
                  <th>Size</th>
                  <th>Title / heading</th>
                </tr>
              </thead>
              <tbody>
                {files.map((file) => (
                  <tr key={file.id}>
                    <td>{file.name}</td>
                    <td className="muted">{file.relativePath}</td>
                    <td>{formatBytes(file.size)}</td>
                    <td>{file.title || file.firstHeading || '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>

      <section className="panel">
        <div className="panel-head">
          <h2>Comparison matrix</h2>
          <div className="row-actions">
            <button className="ghost" onClick={addJob} disabled={files.length < 2}>
              Add pair
            </button>
            <button
              className="ghost"
              onClick={() => {
                const blob = JSON.stringify(recipeFromJobs(jobs), null, 2)
                downloadText('comparison.recipe.json', blob, 'application/json')
              }}
              disabled={!jobs.length}
            >
              Save recipe
            </button>
            <button className="ghost" onClick={() => recipeInput.current?.click()}>
              Load recipe
            </button>
            <button
              className="accent"
              onClick={() => void runJobs()}
              disabled={!jobs.length || busy || engineState !== 'ready' || !!duplicateJobOutputs}
            >
              {busy ? 'Running…' : 'Run comparisons'}
            </button>
          </div>
        </div>
        <input
          ref={recipeInput}
          type="file"
          accept=".json,application/json"
          hidden
          onChange={(event) => {
            const file = event.target.files?.[0]
            if (!file) return
            void file.text().then((text) => {
              setPaste(text)
              applyRecipeText(text)
            })
            event.target.value = ''
          }}
        />
        {jobs.length === 0 ? (
          <p className="empty">Auto-matched pairs appear here after files are loaded. You can edit every pair.</p>
        ) : (
          <div className="matrix">
            {jobs.map((job) => (
              <article className="job" key={job.id}>
                <div className="job-grid">
                  <label>
                    Base
                    <select
                      value={job.baseFileId}
                      onChange={(event) => updateJobFiles(job.id, { baseFileId: event.target.value })}
                    >
                      {files.map((file) => (
                        <option key={file.id} value={file.id}>
                          {file.relativePath || file.name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label>
                    Revised
                    <select
                      value={job.revisedFileId}
                      onChange={(event) => updateJobFiles(job.id, { revisedFileId: event.target.value })}
                    >
                      {files.map((file) => (
                        <option key={file.id} value={file.id}>
                          {file.relativePath || file.name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label>
                    Pre-clean base
                    <select
                      value={job.preCleanBase}
                      onChange={(event) => updateJob(job.id, { preCleanBase: event.target.value as PreCleanMode })}
                    >
                      <option value="none">none</option>
                      <option value="accept">accept</option>
                      <option value="reject">reject</option>
                    </select>
                  </label>
                  <label>
                    Pre-clean revised
                    <select
                      value={job.preCleanRevised}
                      onChange={(event) => updateJob(job.id, { preCleanRevised: event.target.value as PreCleanMode })}
                    >
                      <option value="none">none</option>
                      <option value="accept">accept</option>
                      <option value="reject">reject</option>
                    </select>
                  </label>
                  <label>
                    Output filename
                    <input
                      value={job.outputFilename}
                      onChange={(event) => updateJob(job.id, { outputFilename: event.target.value })}
                    />
                  </label>
                  <label>
                    Author
                    <input value={job.author} onChange={(event) => updateJob(job.id, { author: event.target.value })} />
                  </label>
                </div>
                <div className="job-meta">
                  {job.matchConfidence ? <span className={`badge ${job.matchConfidence}`}>{job.matchConfidence}</span> : null}
                  {job.matchReason ? <span className="muted">{job.matchReason}</span> : null}
                  {job.group ? <span className="muted">Group {job.group}</span> : null}
                  <button className="linkish" onClick={() => setJobs((current) => current.filter((item) => item.id !== job.id))}>
                    Remove
                  </button>
                </div>
              </article>
            ))}
          </div>
        )}
        {duplicateJobOutputs ? <p className="error-text">{duplicateJobOutputs}</p> : null}
        {progress ? <p className="progress">{progress}</p> : null}
      </section>

      <section className="panel">
        <div className="panel-head">
          <h2>Recipe assistant</h2>
          <span className="muted">Manifest only — never contract body text</span>
        </div>
        <div className="chips">
          {PRESETS.map((preset) => (
            <button key={preset.label} className="chip" onClick={() => setInstructions(preset.text)}>
              {preset.label}
            </button>
          ))}
        </div>
        <textarea
          value={instructions}
          onChange={(event) => setInstructions(event.target.value)}
          rows={4}
          placeholder="Describe the comparison graph in plain English."
        />
        <div className="row-actions">
          <button onClick={() => void copyPrompt()} disabled={!files.length}>
            Copy Prompt + Manifest
          </button>
          <button className="ghost" onClick={() => void generateRecipe()} disabled={!files.length || busy}>
            Generate Recipe
          </button>
        </div>
        <p className="muted">
          Optional API mode sends only the sanitized manifest to the endpoint you configure. Keys stay in this browser.
        </p>
        <textarea
          value={paste}
          onChange={(event) => setPaste(event.target.value)}
          rows={8}
          placeholder="Paste recipe JSON here, or import a .recipe.json file."
        />
        <div className="row-actions">
          <button onClick={() => applyRecipeText(paste)} disabled={!paste.trim() || !files.length}>
            Validate and load recipe
          </button>
        </div>
        {recipeMessages.success ? <p className="success-text">{recipeMessages.success}</p> : null}
        {recipeMessages.errors.map((error) => (
          <p className="error-text" key={error}>
            {error}
          </p>
        ))}
        {recipeMessages.warnings.map((warning) => (
          <p className="warn-text" key={warning}>
            {warning}
          </p>
        ))}
      </section>

      <section className="panel">
        <div className="panel-head">
          <h2>Results</h2>
          <button
            className="accent"
            disabled={!results.length || !!duplicateResultOutputs}
            onClick={() => {
              void downloadResultsZip(results, settings.includeCommentReportsInZip).catch((error: unknown) => {
                setProgress(error instanceof Error ? error.message : String(error))
              })
            }}
          >
            Download All as ZIP
          </button>
        </div>
        {duplicateResultOutputs ? <p className="error-text">{duplicateResultOutputs}</p> : null}
        {results.length === 0 ? (
          <p className="empty">Run the matrix to produce redlines, revision counts, and comment diff reports.</p>
        ) : (
          results.map((result) => (
            <article className="result" key={result.jobId}>
              <div className="result-head">
                <div>
                  <h3>{result.outputFilename}</h3>
                  <p className="muted">
                    {fileLabel(files, jobs.find((job) => job.id === result.jobId)?.baseFileId ?? '')} →{' '}
                    {fileLabel(files, jobs.find((job) => job.id === result.jobId)?.revisedFileId ?? '')}
                  </p>
                </div>
                <button
                  onClick={() =>
                    downloadBytes(
                      result.outputFilename.split('/').pop() || result.outputFilename,
                      result.redline,
                      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    )
                  }
                >
                  Download .docx
                </button>
              </div>
              <div className="metrics">
                <span>{countLabel(result.metrics.insertions, 'insertion', 'insertions')}</span>
                <span>{countLabel(result.metrics.deletions, 'deletion', 'deletions')}</span>
                <span>{countLabel(result.metrics.moves, 'move', 'moves')}</span>
                <span>{countLabel(result.metrics.commentChanges, 'comment change', 'comment changes')}</span>
              </div>
              {result.warnings.map((warning) => (
                <p className="warn-text" key={warning}>
                  {warning}
                </p>
              ))}
              <button className="linkish" onClick={() => setExpanded(expanded === result.jobId ? null : result.jobId)}>
                {expanded === result.jobId ? 'Hide comment diff report' : 'View comment diff report'}
              </button>
              {expanded === result.jobId ? (
                <div className="report">
                  <p>
                    Added {result.commentReport.summary.added} · Deleted {result.commentReport.summary.deleted} · Edited{' '}
                    {result.commentReport.summary.edited} · Replies {result.commentReport.summary.repliesAdded} · Resolved{' '}
                    {result.commentReport.summary.resolved} · Reopened {result.commentReport.summary.reopened}
                  </p>
                  {result.commentReport.changes.map((change, index) => (
                    <div className="change" key={`${change.kind}-${index}`}>
                      <strong>{change.kind}</strong> · {change.author} · {change.timestamp ?? 'undated'}
                      <p>
                        {change.richText.map((run, runIndex) => (
                          <span
                            key={runIndex}
                            style={{
                              fontWeight: run.bold ? 700 : 400,
                              fontStyle: run.italic ? 'italic' : 'normal',
                              textDecoration: run.underline ? 'underline' : 'none',
                            }}
                          >
                            {run.text}
                          </span>
                        ))}
                      </p>
                      {change.previousText ? <p className="muted">Previous: {change.previousText}</p> : null}
                      {change.excerpt ? <blockquote>{change.excerpt}</blockquote> : null}
                    </div>
                  ))}
                  <div className="row-actions">
                    <button
                      className="ghost"
                      onClick={() =>
                        downloadText(
                          `${result.outputFilename}.comments.json`,
                          JSON.stringify(result.commentReport, null, 2),
                          'application/json',
                        )
                      }
                    >
                      JSON
                    </button>
                    <button
                      className="ghost"
                      onClick={() =>
                        downloadText(
                          `${result.outputFilename}.comments.md`,
                          commentDiffToMarkdown(result.commentReport),
                          'text/markdown',
                        )
                      }
                    >
                      Markdown
                    </button>
                    <button
                      className="ghost"
                      onClick={() =>
                        downloadText(
                          `${result.outputFilename}.comments.html`,
                          commentDiffToHtml(result.commentReport),
                          'text/html',
                        )
                      }
                    >
                      HTML
                    </button>
                  </div>
                </div>
              ) : null}
            </article>
          ))
        )}
      </section>

      {settingsOpen ? (
        <aside className="drawer">
          <div className="drawer-card">
            <div className="panel-head">
              <h2>Settings</h2>
              <button className="ghost" onClick={() => setSettingsOpen(false)}>
                Close
              </button>
            </div>
            <label>
              Default author
              <input
                value={settings.author}
                onChange={(event) => setSettings({ ...settings, author: event.target.value })}
              />
            </label>
            <label className="check">
              <input
                type="checkbox"
                checked={settings.suppressFormatting}
                onChange={(event) => setSettings({ ...settings, suppressFormatting: event.target.checked })}
              />
              Suppress formatting-only diffs
            </label>
            <label className="check">
              <input
                type="checkbox"
                checked={settings.includeMetadataInManifest}
                onChange={(event) => setSettings({ ...settings, includeMetadataInManifest: event.target.checked })}
              />
              Include title, author, and first heading in the LLM manifest
            </label>
            <label className="check">
              <input
                type="checkbox"
                checked={settings.includeCommentReportsInZip}
                onChange={(event) => setSettings({ ...settings, includeCommentReportsInZip: event.target.checked })}
              />
              Include comment diff reports in ZIP export
            </label>
            <label>
              Default pre-clean base
              <select
                value={settings.defaultPreCleanBase}
                onChange={(event) =>
                  setSettings({ ...settings, defaultPreCleanBase: event.target.value as PreCleanMode })
                }
              >
                <option value="none">none</option>
                <option value="accept">accept</option>
                <option value="reject">reject</option>
              </select>
            </label>
            <label>
              Default pre-clean revised
              <select
                value={settings.defaultPreCleanRevised}
                onChange={(event) =>
                  setSettings({ ...settings, defaultPreCleanRevised: event.target.value as PreCleanMode })
                }
              >
                <option value="none">none</option>
                <option value="accept">accept</option>
                <option value="reject">reject</option>
              </select>
            </label>
            <h3>Optional in-browser LLM</h3>
            <p className="muted">Only the sanitized manifest is sent. Contract files stay in this browser.</p>
            <label>
              Provider
              <select
                value={llm.provider}
                onChange={(event) =>
                  setLlm({ ...llm, provider: event.target.value as LlmSettings['provider'] })
                }
              >
                <option value="openai-compatible">OpenAI-compatible / Ollama</option>
                <option value="anthropic">Anthropic</option>
              </select>
            </label>
            <label>
              Base URL
              <input value={llm.baseUrl} onChange={(event) => setLlm({ ...llm, baseUrl: event.target.value })} />
            </label>
            <label>
              Model
              <input value={llm.model} onChange={(event) => setLlm({ ...llm, model: event.target.value })} />
            </label>
            <label>
              API key
              <input
                type="password"
                value={llm.apiKey}
                onChange={(event) => setLlm({ ...llm, apiKey: event.target.value })}
              />
            </label>
            <label>
              Key storage
              <select
                value={llm.persist}
                onChange={(event) => setLlm({ ...llm, persist: event.target.value as LlmSettings['persist'] })}
              >
                <option value="session">Session only</option>
                <option value="local">This browser</option>
              </select>
            </label>
            <div className="row-actions">
              <button
                className="ghost"
                onClick={() =>
                  setLlm({
                    ...llm,
                    provider: 'openai-compatible',
                    baseUrl: 'http://localhost:11434/v1',
                    model: 'llama3.1',
                  })
                }
              >
                Use local Ollama
              </button>
              <button onClick={() => saveLlmSettings(llm)}>Save LLM settings</button>
            </div>
          </div>
        </aside>
      ) : null}
    </div>
  )
}
