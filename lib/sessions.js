/**
 * The session catalogue: which workspaces exist, which sessions each one has,
 * and what a selected session contains.
 *
 * The index reads only each log's first zstd frame (the session header), so
 * opening the page does not decode megabytes of history; a full decode happens
 * when one session is selected, and its result is cached on disk fingerprint.
 *
 * @module dsh-data-export/sessions
 */

import { existsSync, mkdirSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { loadLedger, paths } from './ledger.js'
import { SESSION_FILE, listSessionFiles, readSessionHeader, readSessionRecords } from './session-log.js'
import { buildTurns, sessionBounds } from './turns.js'

let archivedCache = { stamp: '', ids: new Set() }

/**
 * Session ids the sidebar has archived. The workspace controller keeps them in
 * `~/.dsh/storages/workspace.json` under `global.archivedSessionIds`.
 * @returns {Set<string>}
 */
export function archivedSessionIds() {
  const file = join(paths().home, 'storages', 'workspace.json')
  let stamp = ''
  try {
    const stat = statSync(file)
    stamp = `${stat.size}:${Math.round(stat.mtimeMs)}`
  } catch {
    stamp = ''
  }
  if (stamp !== '' && stamp === archivedCache.stamp) return archivedCache.ids
  const ids = new Set()
  if (stamp !== '') {
    try {
      const parsed = JSON.parse(readFileSync(file, 'utf8'))
      const list = parsed?.global?.archivedSessionIds
      if (Array.isArray(list)) for (const id of list) if (typeof id === 'string') ids.add(id)
    } catch {
      // A corrupt workspace.json just means "nothing archived".
    }
  }
  archivedCache = { stamp, ids }
  return ids
}

/** Convert `YYYY-MM-DD` to the first millisecond of that day in Asia/Shanghai. */
export function dayStartMs(date) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(date ?? ''))
  if (match === null) return null
  const ms = Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])) - 8 * 3600 * 1000
  return Number.isFinite(ms) ? ms : null
}

/** Convert `YYYY-MM-DD` to the last millisecond of that day in Asia/Shanghai. */
export function dayEndMs(date) {
  const start = dayStartMs(date)
  return start === null ? null : start + 24 * 3600 * 1000 - 1
}

/** `YYYY-MM-DD` for a timestamp, in Asia/Shanghai. */
export function dateOf(atMs) {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit',
  }).formatToParts(new Date(atMs))
  const pick = type => parts.find(part => part.type === type)?.value ?? ''
  return `${pick('year')}-${pick('month')}-${pick('day')}`
}

/**
 * Fallback title for sessions the ledger never recorded: the first real user
 * message, flattened to one short line.
 * @param {any[]} records
 */
export function titleFrom(records) {
  for (const record of records) {
    if (!isUserInput(record)) continue
    const text = blockTexts(record?.data?.content)
      .join(' ')
      .replace(/```[\s\S]*?```/g, ' ')
      .replace(/[#>*_`~]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
    if (text === '' || BOILERPLATE.test(text)) continue
    return text.length > 60 ? `${text.slice(0, 60)}…` : text
  }
  return ''
}

/** Normalised key for comparing Windows paths. */
const pathKey = value => String(value ?? '').replace(/[\\/]+/g, '\\').replace(/\\+$/, '').toLowerCase()

let titleCache = { stamp: '', titles: new Map() }

/**
 * Workspace display names from DSH's workspace storage: a renamed workspace
 * keeps its alias here, so exports show the same name as the sidebar.
 * @returns {Map<string, string>}
 */
export function workspaceTitles() {
  const file = join(paths().home, 'storages', 'workspace.json')
  let stamp = ''
  try {
    const stat = statSync(file)
    stamp = `${stat.size}:${Math.round(stat.mtimeMs)}`
  } catch {
    stamp = ''
  }
  if (stamp !== '' && stamp === titleCache.stamp) return titleCache.titles
  const titles = new Map()
  if (stamp !== '') {
    try {
      const parsed = JSON.parse(readFileSync(file, 'utf8'))
      const tables = parsed?.tables ?? {}
      const table = tables.workspaces
      const environments = tables.environments !== null && typeof tables.environments === 'object'
        ? tables.environments
        : {}
      if (table !== null && typeof table === 'object') {
        for (const entry of Object.values(table)) {
          const title = String(entry?.title ?? '').trim()
          if (title === '') continue
          // Storage v2 keeps one directory on the workspace itself.
          const legacy = String(entry?.path ?? '')
          if (legacy !== '') titles.set(pathKey(legacy), title)
          // Storage v3 moves directories into the workspace's environment;
          // every directory in it belongs to the same workspace title.
          const environmentId = entry?.defaultEnvironmentId
          const resources = environmentId !== undefined && environmentId !== null
            ? environments[String(environmentId)]?.resources
            : null
          if (!Array.isArray(resources)) continue
          for (const resource of resources) {
            if (resource?.kind !== 'dir') continue
            const path = String(resource?.path ?? '')
            if (path !== '') titles.set(pathKey(path), title)
          }
        }
      }
    } catch {
      // A corrupt workspace.json just means "no aliases"; fall back to folder names.
    }
  }
  titleCache = { stamp, titles }
  return titles
}

/** Human label for a workspace directory: its DSH alias, else the folder name. */
function workspaceLabel(cwd, dirName, titles) {
  if (cwd !== '') {
    const alias = titles.get(pathKey(cwd))
    if (alias !== undefined && alias !== '') return alias
    return folderName(cwd) || cwd
  }
  const trimmed = dirName.replace(/^-+|-+$/g, '')
  return trimmed.replace(/-/g, '\\')
}

/** Last path segment of a workspace path, e.g. `XProject`. */
function folderName(path) {
  const parts = String(path ?? '').split(/[\\/]+/).filter(part => part !== '')
  return parts.length === 0 ? '' : parts[parts.length - 1]
}

/**
 * Keep labels unique: folders that share a name get their parent folder added,
 * so the dropdown never shows the same text twice.
 * @param {{label: string, cwd: string}[]} groups
 */
function disambiguateLabels(groups) {
  const counts = new Map()
  for (const group of groups) counts.set(group.label, (counts.get(group.label) ?? 0) + 1)
  const used = new Set()
  for (const group of groups) {
    if (counts.get(group.label) === 1) {
      used.add(group.label)
      continue
    }
    const parts = String(group.cwd ?? '').split(/[\\/]+/).filter(part => part !== '')
    const parent = parts.length >= 2 ? parts[parts.length - 2] : ''
    let label = parent === '' ? group.label : `${group.label} (${parent})`
    let serial = 2
    while (used.has(label)) {
      label = `${group.label} (${parent} ${serial})`
      serial += 1
    }
    used.add(label)
    group.label = label
  }
}

/**
 * Enumerate workspaces and their sessions.
 * @returns {{workspaces: any[]}}
 */
export function listIndex() {
  const root = paths().sessions
  const ledger = loadLedger()
  const titles = workspaceTitles()
  /** @type {Map<string, {key: string, cwd: string, label: string, sessions: any[]}>} */
  const groups = new Map()
  if (!existsSync(root)) return { workspaces: [] }
  for (const entry of readdirSync(root, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue
    const dir = join(root, entry.name)
    for (const file of listSessionFiles(dir)) {
      const header = readSessionHeader(file.file)
      const cwd = header?.cwd ?? ''
      const groupKey = cwd !== '' ? cwd.toLowerCase() : entry.name
      let group = groups.get(groupKey)
      if (group === undefined) {
        group = { key: entry.name, cwd, label: workspaceLabel(cwd, entry.name, titles), sessions: [] }
        groups.set(groupKey, group)
      }
      group.sessions.push({
        key: `${entry.name}/${file.id}`,
        id: header?.id ?? file.id,
        title: ledger.titles.get(header?.id ?? file.id) ?? '',
        createdAt: header?.createdAt ?? file.mtimeMs,
        size: file.size,
        mtimeMs: file.mtimeMs,
      })
    }
  }
  const workspaces = [...groups.values()]
    .filter(group => group.sessions.length > 0)
    .sort((a, b) => b.sessions.length - a.sessions.length || a.label.localeCompare(b.label))
  for (const group of workspaces) group.sessions.sort((a, b) => b.createdAt - a.createdAt)
  disambiguateLabels(workspaces)
  return { workspaces }
}

/**
 * Resolve a session key (`<workspace dir>/<session id>`) to its log path.
 * @param {string} key
 * @returns {string | null}
 */
export function resolveSessionFile(key) {
  if (typeof key !== 'string' || key.length === 0 || key.length > 512) return null
  const parts = key.split('/')
  if (parts.length !== 2) return null
  for (const part of parts) {
    if (part === '' || part === '.' || part === '..' || part.includes('\\') || part.includes(':')) return null
  }
  const file = join(paths().sessions, parts[0], parts[1], SESSION_FILE)
  try {
    return statSync(file).isFile() ? file : null
  } catch {
    return null
  }
}

/**
 * Everything the page needs after a session is selected: its date span, its
 * turn count and its billed totals.
 * @param {string} key
 * @returns {any}
 */
export function sessionInfo(key) {
  const file = resolveSessionFile(key)
  if (file === null) throw new Error('unknown session')
  const ledger = loadLedger()
  const records = readSessionRecords(file)
  const built = buildTurns(records, ledger.config)
  const bounds = sessionBounds(records)
  return {
    key,
    id: built.session.id,
    cwd: built.session.cwd,
    title: ledger.titles.get(built.session.id) ?? titleFrom(records) ?? '',
    createdAt: built.session.createdAt,
    firstDate: bounds.firstMs === null ? null : dateOf(bounds.firstMs),
    lastDate: bounds.lastMs === null ? null : dateOf(bounds.lastMs),
    turns: built.turns.length,
    calls: built.totals.calls,
    totals: built.totals,
    exchangeRate: built.exchangeRate,
  }
}

// ── Per-session summary table ─────────────────────────────────────────────

const CACHE_VERSION = 4
let cache = null
let cacheDirty = false

/** On-disk summary cache: decoding every log on each page load is too slow. */
function cacheFile() {
  return join(paths().home, 'cache', 'dsh-data-export', 'sessions.json')
}

function loadCache() {
  if (cache !== null) return cache
  cache = { version: CACHE_VERSION, rows: {} }
  try {
    const parsed = JSON.parse(readFileSync(cacheFile(), 'utf8'))
    if (parsed?.version === CACHE_VERSION && parsed.rows !== undefined && parsed.rows !== null) cache = parsed
  } catch {
    // Missing or unreadable cache starts empty; it is rewritten on the next scan.
  }
  return cache
}

function saveCache() {
  if (!cacheDirty || cache === null) return
  try {
    const file = cacheFile()
    mkdirSync(dirname(file), { recursive: true })
    writeFileSync(file, JSON.stringify(cache))
    cacheDirty = false
  } catch {
    // Caching is best-effort; a read-only home must not break the page.
  }
}

/**
 * One session's summary row: date span, turns, calls, tokens, AI time, cost.
 * @param {string} file
 */
function summariseFile(file) {
  const ledger = loadLedger()
  const records = readSessionRecords(file)
  const built = buildTurns(records, ledger.config)
  const bounds = sessionBounds(records)
  const totals = built.totals
  // Days that carry at least one turn: the dialog filters whole sessions by
  // their own conversation dates, so each row must expose them without
  // parsing the session again on the client.
  const dayKeys = new Set()
  const dayStats = {}
  let durationMs = 0
  for (const turn of built.turns) {
    const startMs = turn.startMs ?? 0
    const last = turn.calls.length === 0 ? null : turn.calls[turn.calls.length - 1]
    const endMs = turn.endMs !== undefined && turn.endMs !== null
      ? turn.endMs
      : (last === null ? startMs : last.atMs)
    const turnDuration = Math.max(0, endMs - startMs)
    durationMs += turnDuration
    const anchor = turn.startMs ?? (turn.calls.length > 0 ? turn.calls[0].atMs : 0) ?? 0
    const day = anchor > 0 ? dateOf(anchor) : ''
    if (anchor > 0) dayKeys.add(day)
    const stats = dayStats[day] ?? (dayStats[day] = {
      turns: 0,
      calls: 0,
      durationMs: 0,
      input: 0,
      cacheRead: 0,
      cacheWrite: 0,
      output: 0,
      totalTokens: 0,
      cost: 0,
      costCny: 0,
    })
    stats.turns += 1
    stats.calls += turn.calls.length
    stats.durationMs += turnDuration
    stats.input += turn.input
    stats.cacheRead += turn.cacheRead
    stats.cacheWrite += turn.cacheWrite
    stats.output += turn.output
    stats.totalTokens += turn.input + turn.output + turn.cacheRead + turn.cacheWrite
    stats.cost += turn.cost
    stats.costCny += turn.cost * built.exchangeRate
  }
  return {
    id: built.session.id,
    cwd: built.session.cwd,
    title: ledger.titles.get(built.session.id) ?? titleFrom(records) ?? '',
    createdAt: built.session.createdAt,
    firstDate: bounds.firstMs === null ? null : dateOf(bounds.firstMs),
    lastDate: bounds.lastMs === null ? null : dateOf(bounds.lastMs),
    days: [...dayKeys].sort(),
    turns: built.turns.length,
    calls: totals.calls,
    input: totals.input,
    cacheRead: totals.cacheRead,
    cacheWrite: totals.cacheWrite,
    output: totals.output,
    reasoning: totals.reasoning,
    totalTokens: totals.input + totals.output + totals.cacheRead + totals.cacheWrite,
    durationMs,
    cost: totals.cost,
    costCny: totals.costCny,
    dayStats,
  }
}

/**
 * The content-date window carried by `/sessions` and `/refresh`. An empty
 * range means "no content filter"; otherwise each side is inclusive and a
 * missing side is unbounded.
 * @param {any} options
 * @returns {{from: string, to: string} | null}
 */
function contentWindow(options) {
  const fromDate = typeof options?.from === 'string' ? options.from : ''
  const toDate = typeof options?.to === 'string' ? options.to : ''
  if (fromDate === '' && toDate === '') return null
  return { from: fromDate, to: toDate }
}

function inContentWindow(day, window) {
  if (window === null) return true
  // Turns with no start time have no day bucket and are always kept, matching
  // how the detail rows treat `turn.startMs <= 0`.
  if (day === '') return true
  if (window.from !== '' && day < window.from) return false
  if (window.to !== '' && day > window.to) return false
  return true
}

/**
 * Public view of a summary row: the server-side cache keeps `dayStats`, while
 * the table only receives totals. With a content window, totals are summed
 * from the per-day buckets so session-level numbers match the filtered
 * detail rows instead of the unfiltered session.
 * @param {any} row
 * @param {{from: string, to: string} | null} window
 */
function publicRow(row, window) {
  if (row === null || typeof row !== 'object') return row
  const { dayStats, ...base } = row
  if (window === null || dayStats === undefined || dayStats === null) return base
  const totals = {
    turns: 0,
    calls: 0,
    durationMs: 0,
    input: 0,
    cacheRead: 0,
    cacheWrite: 0,
    output: 0,
    totalTokens: 0,
    cost: 0,
    costCny: 0,
  }
  for (const [day, stats] of Object.entries(dayStats)) {
    if (!inContentWindow(day, window) || stats === null || typeof stats !== 'object') continue
    totals.turns += stats.turns ?? 0
    totals.calls += stats.calls ?? 0
    totals.durationMs += stats.durationMs ?? 0
    totals.input += stats.input ?? 0
    totals.cacheRead += stats.cacheRead ?? 0
    totals.cacheWrite += stats.cacheWrite ?? 0
    totals.output += stats.output ?? 0
    totals.totalTokens += stats.totalTokens ?? 0
    totals.cost += stats.cost ?? 0
    totals.costCny += stats.costCny ?? 0
  }
  return {
    ...base,
    turns: totals.turns,
    calls: totals.calls,
    durationMs: totals.durationMs,
    input: totals.input,
    cacheRead: totals.cacheRead,
    cacheWrite: totals.cacheWrite,
    output: totals.output,
    totalTokens: totals.totalTokens,
    cost: totals.cost,
    costCny: totals.costCny,
  }
}

/**
 * Summary rows of every session under one workspace.
 * @param {string} workspaceKey - the workspace key from {@link listIndex}.
 * @param {{from?: string, to?: string}} [options] - content-date window.
 * @returns {{workspace: {key: string, cwd: string, label: string}, sessions: any[]}}
 */
export function sessionRows(workspaceKey, options = {}) {
  const window = contentWindow(options)
  const index = listIndex()
  const all = workspaceKey === '' || workspaceKey === 'all'
  const wanted = all ? index.workspaces : index.workspaces.filter(item => item.key === workspaceKey)
  if (wanted.length === 0) throw new Error('unknown workspace')
  const store = loadCache()
  const archived = archivedSessionIds()
  const rows = []
  for (const group of wanted) {
    for (const session of group.sessions) {
      const file = resolveSessionFile(session.key)
      if (file === null) continue
      let stat
      try {
        stat = statSync(file)
      } catch {
        continue
      }
      const stamp = `${stat.size}:${Math.round(stat.mtimeMs)}`
      const cached = store.rows[file]
      let row
      if (cached !== undefined && cached.stamp === stamp) {
        row = cached.row
      } else {
        try {
          row = summariseFile(file)
        } catch {
          continue
        }
        store.rows[file] = { stamp, row }
        cacheDirty = true
      }
      rows.push(publicRow({
        key: session.key,
        workspaceKey: group.key,
        workspace: group.label,
        workspaceCwd: group.cwd,
        archived: archived.has(session.id) || archived.has(`session-${session.id}`),
        ...row,
      }, window))
    }
  }
  saveCache()
  rows.sort((a, b) => String(b.firstDate ?? '').localeCompare(String(a.firstDate ?? '')) || String(a.title).localeCompare(String(b.title)))
  const meta = all
    ? { key: 'all', cwd: '', label: '全部工作区' }
    : { key: wanted[0].key, cwd: wanted[0].cwd, label: wanted[0].label }
  return { workspace: meta, workspaces: wanted.map(group => ({ key: group.key, cwd: group.cwd, label: group.label })), sessions: rows }
}

/**
 * Re-summarises only the given sessions, bypassing their cached rows.
 * @param {string[]} keys
 * @param {{from?: string, to?: string}} [options] - content-date window.
 * @returns {any[]} refreshed rows (same shape as {@link sessionRows}.sessions)
 */
export function refreshRows(keys, options = {}) {
  const window = contentWindow(options)
  const wanted = new Set(keys)
  if (wanted.size === 0) return []
  const index = listIndex()
  const store = loadCache()
  const archived = archivedSessionIds()
  const rows = []
  for (const group of index.workspaces) {
    for (const session of group.sessions) {
      if (!wanted.has(session.key)) continue
      const file = resolveSessionFile(session.key)
      if (file === null) continue
      let stat
      try {
        stat = statSync(file)
      } catch {
        continue
      }
      delete store.rows[file]
      try {
        store.rows[file] = { stamp: `${stat.size}:${Math.round(stat.mtimeMs)}`, row: summariseFile(file) }
      } catch {
        continue
      }
      cacheDirty = true
      rows.push(publicRow({
        key: session.key,
        workspaceKey: group.key,
        workspace: group.label,
        workspaceCwd: group.cwd,
        archived: archived.has(session.id) || archived.has(`session-${session.id}`),
        ...store.rows[file].row,
      }, window))
    }
  }
  saveCache()
  return rows
}

/**
 * Warms the summary cache in the background, one session file at a time and
 * yielding between files so the host event loop stays responsive. Opening the
 * panel afterwards is a cache read instead of a full decode of every log.
 * @returns {Promise<{cached: number, decoded: number}>}
 */
export async function prewarmSessionRows() {
  const index = listIndex()
  const store = loadCache()
  let cached = 0
  let decoded = 0
  for (const group of index.workspaces) {
    for (const session of group.sessions) {
      const file = resolveSessionFile(session.key)
      if (file === null) continue
      let stat
      try {
        stat = statSync(file)
      } catch {
        continue
      }
      const stamp = `${stat.size}:${Math.round(stat.mtimeMs)}`
      const entry = store.rows[file]
      if (entry !== undefined && entry.stamp === stamp) {
        cached += 1
        continue
      }
      try {
        store.rows[file] = { stamp, row: summariseFile(file) }
        cacheDirty = true
        decoded += 1
      } catch {
        continue
      }
      saveCache()
      // Yield so timers, sockets and the UI thread are not starved.
      await new Promise(resolve => setTimeout(resolve, 0))
    }
  }
  saveCache()
  return { cached, decoded }
}

/**
 * Turns of one session inside an inclusive date range.
 * @param {string} key
 * @param {string} fromDate - `YYYY-MM-DD`.
 * @param {string} toDate - `YYYY-MM-DD`.
 * @param {{turns?: number[]}} [options] - when `turns` is non-empty, exactly
 *   those turn numbers are returned. They come from the dialog's date-filtered
 *   detail list, so the dialog already applied the content window.
 * @returns {{info: any, turns: any[], totals: any, range: {from: string, to: string, fromMs: number, toMs: number}}}
 */
export function exportRange(key, fromDate, toDate, options = {}) {
  const file = resolveSessionFile(key)
  if (file === null) throw new Error('unknown session')
  // Empty dates mean "no bound on that side", so the dialog can search freely
  // and leave either pair untouched.
  const fromMs = fromDate === '' ? -Infinity : dayStartMs(fromDate)
  const toMs = toDate === '' ? Infinity : dayEndMs(toDate)
  if (fromMs === null || toMs === null) throw new Error('invalid date')
  if (toMs < fromMs) throw new Error('invalid range')
  // Two independent windows. The session window decides whether the session is
  // part of the result at all; the content window filters its turns. Callers
  // that omit the session window keep the old single-range behaviour.
  const sessionFrom = typeof options.sessionFrom === 'string' ? options.sessionFrom : fromDate
  const sessionTo = typeof options.sessionTo === 'string' ? options.sessionTo : toDate
  const sessionFromMs = sessionFrom === '' ? -Infinity : dayStartMs(sessionFrom)
  const sessionToMs = sessionTo === '' ? Infinity : dayEndMs(sessionTo)
  if (sessionFromMs === null || sessionToMs === null) throw new Error('invalid date')
  if (sessionToMs < sessionFromMs) throw new Error('invalid range')
  const records = readSessionRecords(file)
  const bounds = sessionBounds(records)
  const ledger = loadLedger()
  const built = buildTurns(records, ledger.config, options)
  const forced = new Set(
    (Array.isArray(options.turns) ? options.turns : []).map(Number).filter(Number.isInteger),
  )
  // The session window is an overlap test, matching the list: a session whose
  // conversation span touches the picked days is included, even when it starts
  // before or finishes after the window.
  const firstMs = bounds.firstMs ?? bounds.lastMs
  const lastMs = bounds.lastMs ?? bounds.firstMs
  const sessionHit = firstMs === null || lastMs === null
    || (lastMs >= sessionFromMs && firstMs <= sessionToMs)
  const turns = sessionHit ? built.turns.filter(turn => {
    // Ticked detail rows are exactly what the dialog's date-filtered detail
    // list shows; re-applying the window here would drop rows the user can see.
    if (forced.size > 0) return forced.has(turn.turn)
    const anchor = turn.startMs !== 0 ? turn.startMs : turn.calls[0]?.atMs ?? 0
    return anchor >= fromMs && anchor <= toMs
  }) : []
  const totals = { calls: 0, input: 0, output: 0, cacheRead: 0, cacheWrite: 0, reasoning: 0, cost: 0, costCny: 0 }
  for (const turn of turns) {
    totals.calls += turn.calls.length
    for (const field of ['input', 'output', 'cacheRead', 'cacheWrite', 'reasoning', 'cost']) totals[field] += turn[field]
  }
  totals.costCny = totals.cost * built.exchangeRate
  const archived = archivedSessionIds()
  const sessionId = built.session.id
  return {
    info: {
      key,
      id: sessionId,
      cwd: built.session.cwd,
      workspace: workspaceLabel(built.session.cwd, '', workspaceTitles()),
      title: ledger.titles.get(sessionId) ?? titleFrom(records) ?? '',
      createdAt: built.session.createdAt,
      firstDate: bounds.firstMs === null ? null : dateOf(bounds.firstMs),
      lastDate: bounds.lastMs === null ? null : dateOf(bounds.lastMs),
      exchangeRate: built.exchangeRate,
      archived: archived.has(sessionId) || archived.has(`session-${sessionId}`),
    },
    turns,
    totals,
    range: {
      from: fromDate,
      to: toDate,
      fromMs,
      toMs,
      sessionFrom,
      sessionTo,
      sessionFromMs,
      sessionToMs,
      sessionHit,
    },
  }
}

const emptyTotals = () => ({ calls: 0, input: 0, output: 0, cacheRead: 0, cacheWrite: 0, reasoning: 0, cost: 0, costCny: 0 })

/**
 * Turns of several sessions inside one inclusive date range.
 * @param {string[]} keys
 * @param {string} fromDate - `YYYY-MM-DD`.
 * @param {string} toDate - `YYYY-MM-DD`.
 * @param {{turnsByKey?: Record<string, number[]>, sessionFrom?: string, sessionTo?: string}} [options] -
 *   keys present in `turnsByKey` export only their listed turns, ignoring the
 *   date range; `sessionFrom`/`sessionTo` gate whole sessions by their own
 *   first/last record instead of by the content range.
 */
export function exportMany(keys, fromDate, toDate, options = {}) {
  if (!Array.isArray(keys) || keys.length === 0) throw new Error('unknown session')
  if (keys.length > 500) throw new Error('invalid range')
  const unique = [...new Set(keys)]
  const sessions = []
  const totals = emptyTotals()
  let rangeFrom = null
  let rangeTo = null
  let sessionMisses = 0
  for (const key of unique) {
    const part = exportRange(key, fromDate, toDate, {
      turns: options.turnsByKey?.[key],
      sessionFrom: options.sessionFrom,
      sessionTo: options.sessionTo,
      answers: options.answers === true,
    })
    if (part.range?.sessionHit === false) {
      sessionMisses += 1
      continue
    }
    if (part.turns.length === 0) continue
    sessions.push({ info: part.info, turns: part.turns, totals: part.totals })
    totals.calls += part.totals.calls
    for (const field of ['input', 'output', 'cacheRead', 'cacheWrite', 'reasoning', 'cost', 'costCny']) totals[field] += part.totals[field]
    const firstDate = part.info.firstDate
    const lastDate = part.info.lastDate
    if (firstDate !== null && (rangeFrom === null || firstDate < rangeFrom)) rangeFrom = firstDate
    if (lastDate !== null && (rangeTo === null || lastDate > rangeTo)) rangeTo = lastDate
  }
  if (sessions.length === 0) {
    // Tell "no session in the session window" from "no turns in the content
    // window" so the dialog can point at the right pair of fields.
    throw new Error(sessionMisses === unique.length ? 'no session in range' : 'no turns in range')
  }
  return {
    sessions,
    totals,
    range: {
      from: fromDate,
      to: toDate,
      fromMs: fromDate === '' ? -Infinity : dayStartMs(fromDate),
      toMs: toDate === '' ? Infinity : dayEndMs(toDate),
      sessionFrom: typeof options.sessionFrom === 'string' ? options.sessionFrom : fromDate,
      sessionTo: typeof options.sessionTo === 'string' ? options.sessionTo : toDate,
      firstDate: rangeFrom,
      lastDate: rangeTo,
    },
  }
}

const blockTexts = content => {
  const parts = []
  if (typeof content === 'string') parts.push(content)
  else if (Array.isArray(content)) {
    for (const block of content) {
      if (block === null || typeof block !== 'object') {
        if (typeof block === 'string') parts.push(block)
        continue
      }
      if (typeof block.text === 'string') parts.push(block.text)
      else if (typeof block.content === 'string') parts.push(block.content)
    }
  }
  return parts
}

// Older logs wrap every user turn in `user-approval`; tooling events carry
// their own kinds and must not be treated as user text.
const NOT_USER_TEXT = new Set(['system-reminder', 'time-context', 'approval-request'])
const BOILERPLATE = /^(The user changed the approval policy|Current time|Time sampled while preparing)/i

const isUserInput = record => {
  if (record?.type !== 'user/message') return false
  const kind = record?.data?.source?.kind
  if (typeof kind !== 'string' || kind === '') return true
  return !NOT_USER_TEXT.has(kind)
}

const snippetAt = (text, index) => {
  const from = Math.max(0, index - 30)
  const to = Math.min(text.length, index + 60)
  const prefix = from > 0 ? '…' : ''
  const suffix = to < text.length ? '…' : ''
  return `${prefix}${text.slice(from, to).replace(/\s+/g, ' ')}${suffix}`
}

/**
 * Searchable text of one record: the user's prompt and the assistant's visible
 * answer. Reasoning blocks and tool payloads are skipped — they are huge and
 * never what a human is looking for in a message search.
 * @param {any} record
 */
const searchableTexts = record => {
  if (record === null || typeof record !== 'object') return []
  if (record.type === 'user/message') {
    const text = blockTexts(record?.data?.content).join('\n').trim()
    return text === '' ? [] : [{ text, role: 'user' }]
  }
  if (record.type === 'assistant/message') {
    const content = record?.data?.message?.content
    if (!Array.isArray(content)) return []
    const text = content
      .filter(block => block !== null && typeof block === 'object' && block.type === 'text')
      .map(block => String(block.text ?? ''))
      .join('\n')
      .trim()
    return text === '' ? [] : [{ text, role: 'assistant' }]
  }
  return []
}

/**
 * Search session titles and, optionally, the user messages inside each log.
 * Content search decodes every log in scope, so it is bounded by `budgetMs`.
 * @param {{workspace?: string, query?: string, content?: boolean, limit?: number, budgetMs?: number}} options
 */
export function searchSessions(options = {}) {
  const query = String(options.query ?? '').trim()
  const needle = query.toLowerCase()
  const index = listIndex()
  const scope = options.workspace === undefined || options.workspace === ''
    ? index.workspaces
    : index.workspaces.filter(group => group.key === options.workspace)
  const limit = Number.isFinite(options.limit) ? Math.max(1, Math.min(500, options.limit)) : 200
  const budgetMs = Number.isFinite(options.budgetMs) ? Math.max(500, options.budgetMs) : 20000
  const wantContent = options.content === true && needle !== ''
  const started = Date.now()
  const results = []
  let scanned = 0
  let partial = false
  const total = scope.reduce((sum, group) => sum + group.sessions.length, 0)
  for (const group of scope) {
    for (const session of group.sessions) {
      if (results.length >= limit) {
        partial = true
        break
      }
      const title = session.title || ''
      const titleMatch = needle === '' || title.toLowerCase().includes(needle) || session.id.toLowerCase().includes(needle)
      let contentHits = 0
      let snippet = ''
      const matches = []
      if (wantContent && scanned < 400) {
        if (Date.now() - started > budgetMs) {
          partial = true
          break
        }
        scanned += 1
        const file = resolveSessionFile(session.key)
        if (file !== null) {
          let records = []
          try {
            records = readSessionRecords(file)
          } catch {
            records = []
          }
          for (const record of records) {
            const turn = typeof record?.data?.turn === 'number' ? record.data.turn : null
            for (const block of searchableTexts(record)) {
              const at = block.text.toLowerCase().indexOf(needle)
              if (at === -1) continue
              contentHits += 1
              if (snippet === '') snippet = snippetAt(block.text, at)
              if (matches.length < 40) {
                matches.push({ turn, role: block.role, snippet: snippetAt(block.text, at) })
              }
            }
            if (contentHits > 0 && matches.length >= 40) break
          }
        }
      }
      if (!titleMatch && contentHits === 0) continue
      results.push({
        key: session.key,
        id: session.id,
        title,
        createdAt: session.createdAt,
        cwd: group.cwd,
        workspace: group.key,
        titleMatch,
        contentHits,
        snippet,
        matches,
      })
    }
    if (results.length >= limit) break
  }
  return { query, content: wantContent, partial, scanned, total, sessions: results }
}

/**
 * Per-turn rows sharing the session row's field names, so the table columns
 * apply to both levels of the expandable tree.
 * @param {any} built
 */
function summariseTurns(built) {
  const rate = built.exchangeRate
  return built.turns.map(turn => {
    const last = turn.calls.length === 0 ? null : turn.calls[turn.calls.length - 1]
    const startMs = turn.startMs
    const endMs = turn.endMs ?? (last === null ? startMs : last.atMs)
    const models = [...new Set(turn.calls.map(call => call.model).filter(model => model !== ''))]
    return {
      turn: turn.turn,
      startMs,
      endMs,
      durationMs: Math.max(0, endMs - startMs),
      prompt: turn.prompt ?? '',
      calls: turn.calls.length,
      input: turn.input,
      cacheRead: turn.cacheRead,
      cacheWrite: turn.cacheWrite,
      output: turn.output,
      reasoning: turn.reasoning,
      totalTokens: turn.input + turn.output + turn.cacheRead + turn.cacheWrite,
      cost: turn.cost,
      costCny: turn.cost * rate,
      models: models.join(', '),
      reason: turn.reason,
    }
  })
}

/**
 * Per-turn rows of one session.
 * @param {string} key
 */
export function sessionTurns(key) {
  const file = resolveSessionFile(key)
  if (file === null) throw new Error('unknown session')
  const ledger = loadLedger()
  const records = readSessionRecords(file)
  const built = buildTurns(records, ledger.config)
  return { key, exchangeRate: built.exchangeRate, turns: summariseTurns(built) }
}

/**
 * Session header plus its per-turn rows, decoded once.
 * @param {string} key
 */
export function sessionDetail(key) {
  const file = resolveSessionFile(key)
  if (file === null) throw new Error('unknown session')
  const ledger = loadLedger()
  const records = readSessionRecords(file)
  const built = buildTurns(records, ledger.config)
  const bounds = sessionBounds(records)
  const info = {
    key,
    id: built.session.id,
    cwd: built.session.cwd,
    title: ledger.titles.get(built.session.id) ?? titleFrom(records) ?? '',
    createdAt: built.session.createdAt,
    firstDate: bounds.firstMs === null ? null : dateOf(bounds.firstMs),
    lastDate: bounds.lastMs === null ? null : dateOf(bounds.lastMs),
    turns: built.turns.length,
    calls: built.totals.calls,
    totals: built.totals,
    exchangeRate: built.exchangeRate,
  }
  return { session: info, key, exchangeRate: built.exchangeRate, turns: summariseTurns(built) }
}
