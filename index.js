/**
 * Word Forge — a DeepSeek Harness Host plugin that gives the agent precise
 * control over Microsoft Word .docx documents and a PDF/page-screenshot
 * feedback loop for checking the result.
 *
 * The plugin is deliberately dependency-free: it spawns the Word Forge Python
 * engine (python-docx + lxml + Pillow) and PowerShell helpers that ship in this
 * package, then reports structured results.
 */

import { spawn, spawnSync } from 'node:child_process'
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const ENGINE_PATH = fileURLToPath(new URL('./engine/word_engine.py', import.meta.url))
const SKILL_DIR = fileURLToPath(new URL('./skill/', import.meta.url))
const SKILL_PATH = join(SKILL_DIR, 'SKILL.md')
const SKILL_NAME = 'wordx-docs'

const TOOL_PREFIX = 'wordx_'

/** Python interpreter chosen on first use. */
let pythonPromise = null
/** Resolved config from the Loader row. */
let settings = {}

function resolveSettings(config) {
  const value = config && typeof config === 'object' ? config : {}
  return {
    pythonPath: typeof value.pythonPath === 'string' && value.pythonPath.trim() !== '' ? value.pythonPath : undefined,
    previewWidth: Number.isSafeInteger(value.previewWidth) && value.previewWidth >= 200 ? value.previewWidth : 1240,
    createTimeoutMs: Number.isSafeInteger(value.createTimeoutMs) ? value.createTimeoutMs : 240000,
    editTimeoutMs: Number.isSafeInteger(value.editTimeoutMs) ? value.editTimeoutMs : 240000,
    previewTimeoutMs: Number.isSafeInteger(value.previewTimeoutMs) ? value.previewTimeoutMs : 300000,
    readTimeoutMs: Number.isSafeInteger(value.readTimeoutMs) ? value.readTimeoutMs : 90000,
    verifyTimeoutMs: Number.isSafeInteger(value.verifyTimeoutMs) ? value.verifyTimeoutMs : 120000,
  }
}

function pythonCandidates() {
  const candidates = []
  if (settings.pythonPath) candidates.push(settings.pythonPath)
  if (process.env.WORDX_PYTHON) candidates.push(process.env.WORDX_PYTHON)
  const dshHome = process.env.DSH_HOME || join(homedir(), '.dsh')
  const runtimesDir = join(dshHome, 'dsh-runtimes')
  try {
    for (const runtime of readdirSync(runtimesDir)) {
      const base = join(runtimesDir, runtime, 'dependencies', 'python')
      for (const exe of ['python.exe', join('bin', 'python3'), join('bin', 'python')]) {
        const candidate = join(base, exe)
        if (existsSync(candidate)) candidates.push(candidate)
      }
    }
  } catch {
    // No bundled runtime; fall through to PATH interpreters.
  }
  candidates.push('python', 'python3', 'py')
  return [...new Set(candidates)]
}

function probePython(candidate) {
  const result = spawnSync(candidate, ['-c', 'import docx, lxml, PIL'], {
    timeout: 20000,
    windowsHide: true,
    encoding: 'utf8',
  })
  return result.status === 0
}

async function resolvePython() {
  if (pythonPromise === null) {
    pythonPromise = (async () => {
      const failures = []
      for (const candidate of pythonCandidates()) {
        try {
          if (probePython(candidate)) return candidate
          failures.push(candidate)
        } catch {
          failures.push(candidate)
        }
      }
      throw new Error(
        'Word Forge cannot find a Python interpreter with python-docx, lxml and Pillow. '
        + `Tried: ${failures.join(', ')}. Set the plugin config "pythonPath" to a suitable python.exe.`,
      )
    })()
  }
  return pythonPromise
}

function engineError(command, output, stderr) {
  let detail = null
  try {
    const parsed = JSON.parse(output)
    if (parsed && parsed.error) detail = parsed.error
  } catch {
    // stdout was not JSON; fall back to stderr.
  }
  const message = detail?.message || stderr.trim() || output.trim() || `wordx ${command} failed`
  const code = detail?.code ? ` [${detail.code}]` : ''
  const hint = detail?.hint ? ` Hint: ${detail.hint}` : ''
  return new Error(`Word Forge ${command} failed${code}: ${message}${hint}`)
}

async function runEngine(command, request, timeoutMs, signal) {
  const python = await resolvePython()
  const env = {
    ...process.env,
    PYTHONUTF8: '1',
    PYTHONIOENCODING: 'utf-8',
    PYTHONLEGACYWINDOWSSTDIO: '0',
  }
  const child = spawn(python, [ENGINE_PATH, command], {
    cwd: request.baseDir || process.cwd(),
    env,
    windowsHide: true,
    stdio: ['pipe', 'pipe', 'pipe'],
  })
  let stdout = ''
  let stderr = ''
  child.stdout.setEncoding('utf8')
  child.stderr.setEncoding('utf8')
  child.stdout.on('data', chunk => { stdout += chunk })
  child.stderr.on('data', chunk => { stderr += chunk })
  let timedOut = false
  let aborted = false
  const cleanup = () => {
    clearTimeout(timer)
    if (signal) signal.removeEventListener('abort', onAbort)
  }
  const onAbort = () => {
    aborted = true
    try { child.kill('SIGKILL') } catch {}
  }
  const timer = setTimeout(() => {
    timedOut = true
    try { child.kill('SIGKILL') } catch {}
  }, timeoutMs)
  if (signal) {
    if (signal.aborted) onAbort()
    else signal.addEventListener('abort', onAbort, { once: true })
  }
  const finished = new Promise(resolve => {
    child.on('error', error => resolve({ error }))
    child.on('close', code => resolve({ code }))
  })
  try {
    child.stdin.write(JSON.stringify({ ...request, command }))
    child.stdin.end()
  } catch (error) {
    cleanup()
    throw new Error(`Word Forge could not send the request to the engine: ${error.message}`)
  }
  const outcome = await finished
  cleanup()
  if (aborted) throw new Error(`Word Forge ${command} was cancelled`)
  if (timedOut) {
    throw new Error(`Word Forge ${command} timed out after ${Math.round(timeoutMs / 1000)} seconds`)
  }
  if (outcome.error) throw outcome.error
  let parsed = null
  try {
    parsed = JSON.parse(stdout.trim())
  } catch {
    // Fall through to the structured error below.
  }
  // A verification command may legitimately return ok:false with failed checks
  // (the PDF was parsed fine); only an engine error carries an `error` object.
  if (outcome.code !== 0 || !parsed || (parsed.ok !== true && parsed.error !== undefined)) {
    throw engineError(command, stdout, stderr)
  }
  return parsed
}

async function workingDirectory(ctx, exec) {
  if (ctx && ctx.workingDirectory && exec.agent) {
    try {
      return await ctx.workingDirectory.ensure(exec.agent, exec.signal)
    } catch {
      // Fall back to the process directory below.
    }
  }
  return process.cwd()
}

function textResult(text) {
  return [{ type: 'text', text }]
}

function formatBytes(bytes) {
  if (typeof bytes !== 'number' || !Number.isFinite(bytes)) return 'unknown size'
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
}

function statsLine(stats) {
  if (!stats || typeof stats !== 'object') return ''
  const parts = []
  if (stats.paragraphs !== undefined) parts.push(`${stats.paragraphs} paragraphs`)
  if (stats.tables !== undefined) parts.push(`${stats.tables} tables`)
  if (stats.images !== undefined) parts.push(`${stats.images} images`)
  if (stats.formulas !== undefined) parts.push(`${stats.formulas} formulas`)
  if (stats.sections !== undefined) parts.push(`${stats.sections} sections`)
  return parts.length > 0 ? `Stats: ${parts.join(', ')}.` : ''
}

function warningsLine(warnings) {
  if (!Array.isArray(warnings) || warnings.length === 0) return ''
  return `Warnings:\n${warnings.map(warning => `- ${warning}`).join('\n')}`
}

function buildCreateSummary(result) {
  const lines = [
    `Created Word document: ${result.path}`,
    `${formatBytes(result.bytes)}. ${statsLine(result.stats)}`,
  ]
  const warnings = warningsLine(result.warnings)
  if (warnings) lines.push(warnings)
  lines.push('Next: call wordx_preview to export a PDF and page screenshots, then read_image each page to verify layout.')
  return lines.join('\n')
}

function buildReadSummary(result) {
  if (typeof result.content === 'string' && ['markdown', 'outline', 'text'].includes(result.format)) {
    const notes = []
    if (result.truncated) notes.push(`(truncated to ${result.content.length} characters)`)
    if (result.stats) notes.push(statsLine(result.stats))
    const header = notes.filter(Boolean).join(' ')
    return header ? `${header}\n\n${result.content}` : result.content
  }
  return JSON.stringify(result, null, 1)
}

function buildEditSummary(result) {
  const lines = [
    `Edited Word document: ${result.savedTo || result.path}`,
    result.inPlace ? 'Saved in place (source updated).' : `Saved to ${result.savedTo}.`,
    `Applied ${Array.isArray(result.applied) ? result.applied.length : 0} operation(s). ${statsLine(result.stats)}`,
  ]
  const warnings = warningsLine(result.warnings)
  if (warnings) lines.push(warnings)
  if (result.dryRun) lines.push('Dry run: nothing was written.')
  lines.push('Next: call wordx_preview if layout formatting changed.')
  return lines.join('\n')
}

function buildPreviewSummary(result) {
  const lines = [
    `PDF: ${result.pdf}`,
    `Pages: ${result.pageCount}${result.engine === 'word' ? ' (rendered by Microsoft Word)' : ' (rendered by LibreOffice; fidelity may differ from Word)'}.`,
  ]
  if (Array.isArray(result.images) && result.images.length > 0) {
    lines.push('Screenshots (read each page with read_image to inspect the real layout):')
    for (const image of result.images) {
      lines.push(`- page ${image.page}: ${image.path} (${image.width}x${image.height}px)`)
    }
  }
  const warnings = warningsLine(result.warnings)
  if (warnings) lines.push(warnings)
  return lines.join('\n')
}

function buildExportSummary(result) {
  const lines = [
    `PDF: ${result.pdf}`,
    `Pages: ${result.pageCount}${result.engine === 'word' ? ' (Microsoft Word)' : ' (LibreOffice)'}.`,
  ]
  const warnings = warningsLine(result.warnings)
  if (warnings) lines.push(warnings)
  return lines.join('\n')
}

function compactList(items, limit = 5) {
  if (!Array.isArray(items) || items.length === 0) return ''
  const shown = items.slice(0, limit).map(item => (typeof item === 'string' ? item : JSON.stringify(item)))
  return `${shown.join('; ')}${items.length > limit ? ` … (+${items.length - limit})` : ''}`
}

function buildVerifySummary(result) {
  const checks = result.checks && typeof result.checks === 'object' ? result.checks : {}
  const failed = Array.isArray(result.failedChecks) ? result.failedChecks : []
  const detail = Array.isArray(result.detailPages) ? result.detailPages : []
  const checked = Array.isArray(result.checkedPages) ? result.checkedPages : []
  const lines = [
    `PDF verification: ${result.ok ? 'PASSED' : `FAILED (${failed.join(', ')})`}`,
    `PDF: ${result.path}`,
    `Pages: ${result.pageCount}; details for page(s): ${detail.join(', ') || 'none'}; checks used ${checked.length} page(s).`,
  ]
  if (result.pageSizes && typeof result.pageSizes === 'object') {
    lines.push(`Page sizes: ${Object.entries(result.pageSizes).map(([size, pages]) => `${size} ×${pages.length}`).join(', ')}`)
  }
  const checkLines = []
  if (checks.pageCount) {
    checkLines.push(`page count ${checks.pageCount.ok ? 'OK' : 'MISMATCH'} (actual ${checks.pageCount.actual}, expected ${checks.pageCount.expected})`)
  }
  if (checks.expect) {
    const foundCount = Object.keys(checks.expect.found || {}).length
    const missingCount = Array.isArray(checks.expect.missing) ? checks.expect.missing.length : 0
    checkLines.push(`expected text ${checks.expect.ok ? 'OK' : 'MISSING'} (${foundCount} found${missingCount ? `, ${missingCount} missing` : ''}; scope ${checks.expect.scope})`)
  }
  if (checks.toc) {
    checkLines.push(`TOC page numbers ${checks.toc.ok ? 'OK' : 'MISMATCH'} (${(checks.toc.entries || []).length} entries)`)
  }
  if (checks.docxText) {
    const missingCount = checks.docxText.missingCount || 0
    checkLines.push(`DOCX text coverage ${checks.docxText.ok ? 'OK' : 'MISSING'} (${checks.docxText.comparedParagraphs} paragraphs${missingCount ? `, ${missingCount} missing` : ''})`)
  }
  if (checks.pageSizes) {
    checkLines.push(`section page sizes ${checks.pageSizes.ok ? 'OK' : 'MISMATCH'}`)
  }
  if (checks.layout) {
    const geometry = checks.layout.summary || {}
    const issueCount = Array.isArray(checks.layout.issues) ? checks.layout.issues.length : 0
    checkLines.push(
      `layout geometry ${checks.layout.ok ? 'OK' : 'FAILED'} (tables detected ${geometry.tablesDetected ?? '?'}, `
      + `images ${geometry.imagesDetected ?? '?'}, ${issueCount} issue(s))`,
    )
  }
  if (checkLines.length > 0) lines.push(`Checks: ${checkLines.join('; ')}`)
  const problems = []
  if (checks.expect?.missing?.length) problems.push(`expected text missing: ${compactList(checks.expect.missing)}`)
  if (checks.docxText?.missing?.length) problems.push(`DOCX text missing: ${compactList(checks.docxText.missing)}`)
  if (checks.toc?.mismatches?.length) problems.push(`TOC mismatches: ${compactList(checks.toc.mismatches)}`)
  if (Array.isArray(checks.layout?.issues) && checks.layout.issues.length > 0) {
    problems.push(`layout issues: ${compactList(checks.layout.issues.map(issue => `[${issue.severity}] p${issue.page} ${issue.kind}: ${issue.detail}`), 6)}`)
  }
  if (problems.length > 0) lines.push(...problems)
  const token = result.tokenEstimate
  if (token?.pdfText) {
    const screen = Array.isArray(token.screenshots) ? token.screenshots : []
    lines.push(
      `Token estimate: PDF text ≈${token.pdfText.estimatedTokensReturned} returned / ≈${token.pdfText.estimatedTokensAllPages} whole document`
      + `${screen[0] ? ` vs screenshots ≈${screen[0].tokensAllPages} @${screen[0].widthPx}px` : ''}`
      + `${screen[1] ? `, ≈${screen[1].tokensAllPages} @${screen[1].widthPx}px` : ''}.`,
    )
  }
  lines.push('Note: text + geometry checks are the primary layout gate. Use wordx_preview + read_image only for what geometry cannot judge: colours, glyph shapes, formula rendering, image content and overall visual quality.')
  return lines.join('\n')
}

const PATH_DESCRIPTION = 'Path of the .docx file, relative to the session working directory or absolute.'
const PREVIEW_PARAMETERS = {
  path: { type: 'string', description: PATH_DESCRIPTION },
  pages: {
    type: 'array', items: { type: 'integer' },
    description: 'One-based page numbers to render; omit for every page.',
  },
  width: { type: 'integer', description: 'Screenshot width in pixels (200-3000); default 1240.' },
  outDir: { type: 'string', description: 'Directory for the PDF and PNG files; defaults to a ".wordx-preview" folder beside the document.' },
  pdfPath: { type: 'string', description: 'Optional explicit PDF output path.' },
}

const READ_PARAMETERS = {
  path: { type: 'string', description: PATH_DESCRIPTION },
  format: {
    type: 'string', enum: ['json', 'markdown', 'outline', 'text'],
    description: 'json (default) returns structure with paragraph indices; the others return readable content.',
  },
  maxChars: { type: 'integer', description: 'Character budget for markdown/outline/text; default 40000.' },
  includeStyles: { type: 'boolean', description: 'Include style details for styles used by the document.' },
  includeRuns: { type: 'boolean', description: 'Include explicit run formatting in json mode; default true.' },
}

const CREATE_PARAMETERS = {
  path: { type: 'string', description: 'Output .docx path, relative to the session working directory or absolute.' },
  spec: {
    type: 'object', additionalProperties: true,
    description: 'Document specification: theme, page, styles, properties, header, footer, blocks. Load the wordx-docs skill for the complete field reference.',
  },
  overwrite: { type: 'boolean', description: 'Replace an existing file; default false.' },
}

const EDIT_PARAMETERS = {
  path: { type: 'string', description: 'Existing .docx path to edit.' },
  operations: {
    type: 'array',
    items: { type: 'object', additionalProperties: true },
    description: 'Ordered operations (set_text, replace, set_paragraph_format, set_run_format, insert_blocks, delete, set_cell, merge_cells, set_style, set_page, set_header, set_footer, set_properties). Load the wordx-docs skill for the exact shapes.',
  },
  outputPath: { type: 'string', description: 'Save as a different .docx instead of editing in place.' },
  dryRun: { type: 'boolean', description: 'Validate and apply in memory without writing the file.' },
}

const EXPORT_PARAMETERS = {
  path: { type: 'string', description: PATH_DESCRIPTION },
  pdfPath: { type: 'string', description: 'Optional explicit PDF output path; default is beside the document.' },
}

const PDF_PATH_DESCRIPTION = 'Path of the exported .pdf file, relative to the session working directory or absolute.'
const VERIFY_PARAMETERS = {
  path: { type: 'string', description: PDF_PATH_DESCRIPTION },
  docx: {
    type: 'string',
    description: 'Optional source .docx. Enables DOCX text coverage (detects a stale PDF), TOC page-number checks and section page-size comparison.',
  },
  pages: {
    type: 'array', items: { type: 'integer' },
    description: 'One-based pages whose details (text/fonts/images) are returned; omit for all. Page count, page sizes and DOCX cross-checks always cover the whole PDF.',
  },
  expect: {
    type: 'array', items: { type: 'string' },
    description: 'Strings that must occur; the result reports the pages where each was found.',
  },
  expectScope: {
    type: 'string', enum: ['selected', 'all'],
    description: 'Where expect is searched: the selected pages (default when pages is given) or the whole document.',
  },
  expectPageCount: { type: 'integer', description: 'Assert the total PDF page count.' },
  includeText: { type: 'boolean', description: 'Include per-page text previews; default true. Set false for a checks-only result.' },
  maxCharsPerPage: { type: 'integer', description: 'Text preview characters per page; default 800.' },
  layout: { type: 'boolean', description: 'Run geometry analysis (margins, alignment, line gaps, overflow, overlap, table grids, image boxes) together with text checks; default true. This is the primary layout gate.' },
  layoutTolerancePt: { type: 'number', description: 'Geometry tolerance in PDF points for margin/overflow checks; default 3.' },
}

/**
 * Register the Word Forge tools and the wordx-docs skill.
 * @param {import('@deepseek-ai/cordis').Context} ctx host plugin context
 * @param {object} config loader row configuration
 */
export function apply(ctx, config) {
  settings = resolveSettings(config)
  const baseDirFor = exec => workingDirectory(ctx, exec)

  ctx.tools.register({
    name: `${TOOL_PREFIX}create`,
    description: 'Create a Word .docx from a declarative JSON specification: document theme, page size/margins/columns, paragraph and heading styles, headers/footers with page numbers, and typed blocks (paragraph, heading, list, table with merges and shading, image, LaTeX/MathML formula, TOC, section, page break). '
      + 'Load the wordx-docs skill for every field. Returns the created path and an element summary.',
    parameters: { type: 'object', additionalProperties: false, properties: CREATE_PARAMETERS, required: ['path', 'spec'] },
    output: { schema: { type: 'string' }, render: (_args, value) => textResult(value) },
    async execute(args, exec) {
      const baseDir = await baseDirFor(exec)
      const result = await runEngine('create', { baseDir, ...args }, settings.createTimeoutMs, exec.signal)
      return buildCreateSummary(result)
    },
  })

  ctx.tools.register({
    name: `${TOOL_PREFIX}read`,
    description: 'Read a .docx into structured JSON (body paragraph indices with style, outline level and explicit run formatting; tables with merged cells, shading and alignment; sections/page setup; headers/footers; images; formula count), or into Markdown, an outline, or plain text. '
      + 'The paragraph indices are the targets wordx_edit uses. Load wordx-docs for output fields and the reading workflow.',
    parameters: { type: 'object', additionalProperties: false, properties: READ_PARAMETERS, required: ['path'] },
    output: { schema: { type: 'string' }, render: (_args, value) => textResult(value) },
    async execute(args, exec) {
      const baseDir = await baseDirFor(exec)
      const include = {
        runs: args.includeRuns !== false,
        styles: args.includeStyles === true,
      }
      const result = await runEngine('read', {
        baseDir,
        path: args.path,
        format: args.format || 'json',
        maxChars: args.maxChars,
        include,
      }, settings.readTimeoutMs, exec.signal)
      return buildReadSummary(result)
    },
  })

  ctx.tools.register({
    name: `${TOOL_PREFIX}edit`,
    description: 'Apply ordered edits to an existing .docx: replace or set paragraph text while preserving formatting, regex/text replace, paragraph and run formatting, style changes, insert blocks (headings, paragraphs, lists, tables, images, formulas, TOC) before/after a paragraph, delete content, edit table cells and merges, change page setup and headers/footers. '
      + 'Paragraph targets are the indices wordx_read reports. Saves in place unless outputPath is given; load wordx-docs for operation shapes and the edit workflow.',
    parameters: { type: 'object', additionalProperties: false, properties: EDIT_PARAMETERS, required: ['path', 'operations'] },
    output: { schema: { type: 'string' }, render: (_args, value) => textResult(value) },
    async execute(args, exec) {
      const baseDir = await baseDirFor(exec)
      const result = await runEngine('edit', { baseDir, ...args }, settings.editTimeoutMs, exec.signal)
      return buildEditSummary(result)
    },
  })

  ctx.tools.register({
    name: `${TOOL_PREFIX}preview`,
    description: 'Export a .docx with Microsoft Word (LibreOffice fallback) to PDF, refresh fields including the table of contents, then rasterize the requested pages to PNG screenshots. '
      + 'Returns the PDF path, page count and image paths; use read_image on each page path to inspect the actual layout and typography. Load wordx-docs for the verification workflow.',
    parameters: { type: 'object', additionalProperties: false, properties: PREVIEW_PARAMETERS, required: ['path'] },
    output: { schema: { type: 'string' }, render: (_args, value) => textResult(value) },
    async execute(args, exec) {
      const baseDir = await baseDirFor(exec)
      const result = await runEngine('preview', {
        baseDir,
        path: args.path,
        pages: args.pages,
        width: args.width || settings.previewWidth,
        outDir: args.outDir,
        pdfPath: args.pdfPath,
      }, settings.previewTimeoutMs, exec.signal)
      return buildPreviewSummary(result)
    },
  })

  ctx.tools.register({
    name: `${TOOL_PREFIX}export_pdf`,
    description: 'Export a .docx to PDF through Microsoft Word with refreshed fields and report the page count. Use wordx_preview instead when you also need layout screenshots.',
    parameters: { type: 'object', additionalProperties: false, properties: EXPORT_PARAMETERS, required: ['path'] },
    output: { schema: { type: 'string' }, render: (_args, value) => textResult(value) },
    async execute(args, exec) {
      const baseDir = await baseDirFor(exec)
      const result = await runEngine('export', { baseDir, ...args }, settings.previewTimeoutMs, exec.signal)
      return buildExportSummary(result)
    },
  })

  ctx.tools.register({
    name: `${TOOL_PREFIX}verify_pdf`,
    description: 'Verify an exported PDF directly without rasterizing it. Runs text checks (page count, text coverage, expected strings, TOC page numbers, stale PDF) and geometry checks (body margins, alignment, line gaps, text overlap/overflow, table grids, image boxes) together by default. '
      + 'Details can be limited to selected pages while cross-checks stay whole-document. Geometry+text is the primary layout gate; use screenshots only for what geometry cannot see (colours, glyph rendering, formula appearance, image content).',
    parameters: { type: 'object', additionalProperties: false, properties: VERIFY_PARAMETERS, required: ['path'] },
    output: { schema: { type: 'string' }, render: (_args, value) => textResult(value) },
    async execute(args, exec) {
      const baseDir = await baseDirFor(exec)
      const result = await runEngine('verify', { baseDir, ...args }, settings.verifyTimeoutMs, exec.signal)
      return buildVerifySummary(result)
    },
  })

  ctx.inject(['skills'], skillCtx => {
    try {
      const raw = readFileSync(SKILL_PATH, 'utf8')
      const match = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/u.exec(raw)
      let description = 'Author and edit Word .docx documents with Word Forge tools.'
      if (match) {
        for (const line of match[1].split(/\r?\n/)) {
          const field = /^description:\s*(.+)$/u.exec(line.trim())
          if (field) {
            description = field[1].replace(/^["']|["']$/g, '').trim()
            break
          }
        }
      }
      const content = match ? raw.slice(match[0].length).trim() : raw.trim()
      skillCtx.skills.register({
        name: SKILL_NAME,
        description,
        content,
        source: 'bundled',
        path: SKILL_PATH,
        resourceBase: { kind: 'directory', path: SKILL_DIR.replace(/\/$/, '') },
        invocation: { modelInvocable: true, userInvocable: true },
        metadata: { plugin: 'dsh-wordx', tools: ['wordx_create', 'wordx_read', 'wordx_edit', 'wordx_preview', 'wordx_export_pdf', 'wordx_verify_pdf'] },
      })
      skillCtx.logger.info(`wordx: registered skill ${SKILL_NAME}`)
    } catch (error) {
      skillCtx.logger.warn(`wordx: could not register the ${SKILL_NAME} skill: ${error.message}`)
    }
  })
}

/** Stable Loader identity. */
export const name = 'dsh-wordx'

/** Services read by this plugin; skills is optional and injected separately. */
export const inject = ['tools', 'workingDirectory']
