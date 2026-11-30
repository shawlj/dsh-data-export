/**
 * JSON export: the complete session records behind one export request.
 *
 * Every number the dialog shows is derived from these records, so the JSON
 * keeps the raw prompt, answer, usage and tool-call payloads instead of the
 * flattened workbook cells. The document is deterministic in shape: keys are
 * always present, absent values are null or empty arrays.
 *
 * @module dsh-data-export/json
 */

import { readFileSync } from 'node:fs'

const readVersion = () => {
  try {
    return JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')).version ?? ''
  } catch {
    return ''
  }
}

const PLUGIN_VERSION = readVersion()

export const JSON_FORMAT = 'dsh-data-export'
export const JSON_FORMAT_VERSION = 1

const iso = atMs => (Number.isFinite(atMs) && atMs > 0 ? new Date(atMs).toISOString() : null)
const text = value => (typeof value === 'string' ? value : '')
const count = value => (Number.isFinite(value) ? value : 0)
const totalOf = buckets => count(buckets.input) + count(buckets.output)
  + count(buckets.cacheRead) + count(buckets.cacheWrite)

const usageOf = source => ({
  input: count(source.input),
  output: count(source.output),
  cacheRead: count(source.cacheRead),
  cacheWrite: count(source.cacheWrite),
  reasoning: count(source.reasoning),
  total: totalOf(source),
})

const toolDetailsOf = call => (Array.isArray(call.toolDetails) ? call.toolDetails : [])
  .map(detail => ({
    name: text(detail?.name),
    arguments: text(detail?.arguments),
    result: text(detail?.result),
  }))

const callJson = call => ({
  step: count(call.step),
  seq: count(call.seq),
  at: count(call.atMs),
  atIso: iso(call.atMs),
  provider: text(call.provider),
  model: text(call.model),
  usage: usageOf(call),
  costUsd: count(call.cost),
  tools: Array.isArray(call.tools) ? call.tools.map(text) : [],
  toolDetails: toolDetailsOf(call),
})

const turnJson = turn => ({
  ordinal: count(turn.index),
  turn: count(turn.turn),
  startedAt: count(turn.startMs),
  startedAtIso: iso(turn.startMs),
  endedAt: count(turn.endMs ?? 0),
  endedAtIso: iso(turn.endMs ?? 0),
  prompt: text(turn.prompt),
  answer: text(turn.answer),
  usage: usageOf(turn),
  costCny: count(turn.costCny),
  costUsd: count(turn.cost),
  calls: Array.isArray(turn.calls) ? turn.calls.map(callJson) : [],
})

const sessionJson = item => ({
  key: text(item.info?.key),
  id: text(item.info?.id),
  title: text(item.info?.title),
  workspace: text(item.info?.workspace),
  path: text(item.info?.cwd),
  createdAt: count(item.info?.createdAt),
  createdAtIso: iso(item.info?.createdAt),
  firstDate: item.info?.firstDate ?? null,
  lastDate: item.info?.lastDate ?? null,
  archived: item.info?.archived === true,
  exchangeRate: count(item.info?.exchangeRate),
  totals: usageOf(item.totals ?? {}),
  costCny: count(item.totals?.costCny),
  costUsd: count(item.totals?.cost),
  turns: Array.isArray(item.turns) ? item.turns.map(turnJson) : [],
})

const rangeJson = range => ({
  from: text(range?.from),
  to: text(range?.to),
  sessionFrom: text(range?.sessionFrom),
  sessionTo: text(range?.sessionTo),
  firstDate: range?.firstDate ?? null,
  lastDate: range?.lastDate ?? null,
})

const sessionsOf = data => (Array.isArray(data) ? data : (data?.sessions ?? [data]))

const mergeTotals = sessions => {
  const summed = { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, reasoning: 0 }
  for (const item of sessions) {
    for (const key of Object.keys(summed)) summed[key] += count(item.totals?.[key])
  }
  return { ...summed, total: totalOf(summed) }
}

/** Build the JSON document for one export request. */
export function buildJson(data) {
  const sessions = sessionsOf(data)
  const doc = {
    format: JSON_FORMAT,
    formatVersion: JSON_FORMAT_VERSION,
    generator: `dsh-data-export v${PLUGIN_VERSION}`,
    generatedAt: new Date().toISOString(),
    range: rangeJson(Array.isArray(data) ? undefined : data.range),
    totals: mergeTotals(sessions),
    sessions: sessions.map(sessionJson),
  }
  return `${JSON.stringify(doc, null, 2)}\n`
}

/** Suggested download name, mirroring the workbook naming rules. */
export function jsonName(data, options = {}) {
  if (typeof options.filename === 'string' && options.filename !== '') return options.filename
  const sessions = sessionsOf(data)
  const stamp = new Date()
  const pad = value => String(value).padStart(2, '0')
  const day = `${stamp.getFullYear()}-${pad(stamp.getMonth() + 1)}-${pad(stamp.getDate())}`
  const clock = `${pad(stamp.getHours())}${pad(stamp.getMinutes())}${pad(stamp.getSeconds())}`
  if (sessions.length === 1) {
    const id = text(sessions[0].info?.id).replace(/^session-/, '').slice(0, 8)
    return `${id === '' ? 'session' : id}-${day}-${clock}.json`
  }
  return `sessions-${day}-${clock}.json`
}
