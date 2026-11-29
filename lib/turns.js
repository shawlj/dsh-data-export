/**
 * Folding one session's event log into turns and assistant calls.
 *
 * Every `assistant/message` carrying `usage` is one billed call. A call is
 * attributed to the turn that contains it (`turn/start` … `turn/end`), and a
 * repeated event for the same turn+step (a retried attempt) replaces the
 * earlier one instead of being billed twice.
 *
 * @module dsh-data-export/turns
 */

import { costOfUsage, ratesAt, resolvePrice } from './pricing.js'
import { exchangeRate } from './ledger.js'

/** Token buckets kept per call. */
const bucketsOf = usage => ({
  input: Number(usage?.inputTokens) || 0,
  output: Number(usage?.outputTokens) || 0,
  cacheRead: Number(usage?.cacheReadTokens) || 0,
  cacheWrite: Number(usage?.cacheWriteTokens) || 0,
  reasoning: Number(usage?.reasoningTokens) || 0,
})

const PROMPT_KINDS = new Set(['system-reminder', 'time-context', 'approval-request', 'runtime-context', 'skill-catalog'])
const PROMPT_BOILERPLATE = /^(The user changed the approval policy|Current time|Time sampled while preparing)/i

/** Human text of one `user/message` record, or '' for reminders and boilerplate. */
const promptTextOf = record => {
  if (record?.type !== 'user/message') return ''
  const kind = record?.data?.source?.kind
  if (typeof kind === 'string' && PROMPT_KINDS.has(kind)) return ''
  const content = record?.data?.content
  const parts = []
  if (typeof content === 'string') parts.push(content)
  else if (Array.isArray(content)) {
    for (const block of content) {
      if (typeof block === 'string') parts.push(block)
      else if (block !== null && typeof block === 'object') {
        const text = block.text ?? block.content
        if (typeof text === 'string') parts.push(text)
      }
    }
  }
  return parts.join('\n').replace(/\s+/g, ' ').trim()
}

/** Assistant answer text of one `assistant/message`, flattened for export. */
const answerTextOf = record => {
  const content = record?.data?.message?.content
  if (typeof content === 'string') return content.trim()
  if (!Array.isArray(content)) return ''
  const parts = []
  for (const block of content) {
    if (typeof block === 'string') parts.push(block)
    else if (block !== null && typeof block === 'object' && typeof block.text === 'string') {
      const type = block.type
      if (type === undefined || type === 'text' || type === 'markdown') parts.push(block.text)
    }
  }
  return parts.join('\n').trim()
}

const PROVIDER_OF = record => {
  const source = record?.data?.message?.source
  return {
    provider: String(source?.provider ?? record?.data?.provider ?? ''),
    model: String(source?.model ?? record?.data?.model ?? ''),
  }
}

/**
 * Build the turn list of one session.
 * @param {any[]} records - decoded session events.
 * @param {any} config - ledger `config`.
 * @returns {{turns: any[], session: {id: string, cwd: string, createdAt: number}, totals: any}}
 */
export function buildTurns(records, config, options = {}) {
  const withAnswers = options?.answers === true
  const header = records.find(record => record?.type === 'session') ?? {}
  const session = { id: String(header.id ?? ''), cwd: String(header.cwd ?? ''), createdAt: Number(header.createdAt ?? 0) }
  let lastHeader = { provider: '', model: '' }
  /** @type {Map<number, any>} */
  const turns = new Map()
  let order = 0
  // The cost meter prices a call at the moment its step started, so a step that
  // began just before a peak boundary is billed at the old tier. Mirror that:
  // the timestamp of `step/start` (turn, step) is the pricing instant.
  /** @type {Map<string, number>} */
  const stepStarts = new Map()
  for (const record of records) {
    if (record?.type !== 'step/start') continue
    if (!Number.isFinite(record.time)) continue
    stepStarts.set(`${record.data?.turn ?? 0}:${record.data?.step ?? 0}`, record.time)
  }
  /** Tool names invoked during each turn+step, in log order. */
  /** @type {Map<string, string[]>} */
  const stepTools = new Map()
  for (const record of records) {
    if (record?.type !== 'tool/call') continue
    const name = String(record.data?.name ?? '')
    if (name === '') continue
    const key = `${record.data?.turn ?? 0}:${record.data?.step ?? 0}`
    const list = stepTools.get(key)
    if (list === undefined) stepTools.set(key, [name])
    else if (!list.includes(name)) list.push(name)
  }

  /** Full tool invocations per turn+step, completed by their `tool/result` record. */
  /** @type {Map<string, {name: string, arguments: string, result: string}[]>} */
  const stepToolDetails = new Map()
  /** @type {Map<string, {name: string, arguments: string, result: string}>} */
  const toolCallsById = new Map()
  const resultTextOf = record => {
    const content = record?.data?.message?.content
    if (typeof content === 'string') return content
    if (!Array.isArray(content)) return ''
    const parts = []
    for (const block of content) {
      if (typeof block === 'string') parts.push(block)
      else if (block !== null && typeof block === 'object' && typeof block.text === 'string') parts.push(block.text)
    }
    return parts.join('\n')
  }
  for (const record of records) {
    if (record?.type === 'tool/call') {
      const item = {
        name: String(record.data?.name ?? ''),
        arguments: String(record.data?.arguments ?? ''),
        result: '',
      }
      const callId = String(record.data?.callId ?? '')
      if (callId !== '') toolCallsById.set(callId, item)
      const key = `${record.data?.turn ?? 0}:${record.data?.step ?? 0}`
      const list = stepToolDetails.get(key)
      if (list === undefined) stepToolDetails.set(key, [item])
      else list.push(item)
    } else if (record?.type === 'tool/result') {
      const callId = String(record.data?.message?.toolCallId ?? record.data?.message?.source?.callId ?? '')
      const item = toolCallsById.get(callId)
      if (item !== undefined) item.result = resultTextOf(record)
    }
  }

  const open = number => {
    let turn = turns.get(number)
    if (turn === undefined) {
      turn = {
        index: ++order, turn: number, startSeq: null, endSeq: null,
        startMs: 0, endMs: null, reason: '', calls: [], lastStep: -1, prompt: '', steps: new Map(),
        input: 0, output: 0, cacheRead: 0, cacheWrite: 0, reasoning: 0, cost: 0,
      }
      turns.set(number, turn)
    }
    return turn
  }

  for (const record of records) {
    if (record === null || typeof record !== 'object') continue
    if (record.type === 'request/header') {
      const config2 = record?.data?.header?.config
      if (config2 !== null && typeof config2 === 'object') {
        lastHeader = { provider: String(config2.provider ?? ''), model: String(config2.model ?? '') }
      }
      continue
    }
    if (record.type === 'turn/start') {
      const turn = open(Number(record.data?.turn))
      turn.startSeq = record.seq
      turn.startMs = record.time
      continue
    }
    if (record.type === 'turn/end') {
      const turn = open(Number(record.data?.turn))
      turn.endSeq = record.seq
      turn.endMs = record.time
      turn.reason = String(record.data?.reason ?? '')
      continue
    }
    if (record.type !== 'assistant/message') continue
    const usage = record.data?.usage
    if (usage === null || typeof usage !== 'object') continue
    const turn = open(Number(record.data?.turn))
    const step = Number(record.data?.step ?? -1)
    const { provider, model } = PROVIDER_OF(record)
    const source = provider === '' ? lastHeader : { provider, model: model === '' ? lastHeader.model : model }
    const priced = resolvePrice(config, source.provider, source.model)
    const atMs = Number(record.time)
    const pricedAtMs = stepStarts.get(`${turn.turn}:${step}`) ?? atMs
    const rates = ratesAt(priced, config, pricedAtMs)
    const tokens = bucketsOf(usage)
    const cost = costOfUsage(tokens, rates)
    const call = {
      turn: turn.turn, step, seq: record.seq, atMs,
      provider: source.provider, model: source.model, ...tokens, cost,
      peak: rates?.peak === true, priced: priced !== null && priced !== undefined,
      tools: [...(stepTools.get(`${turn.turn}:${step}`) ?? [])],
      toolDetails: [...(stepToolDetails.get(`${turn.turn}:${step}`) ?? [])],
    }
    if (withAnswers) {
      const answer = answerTextOf(record)
      if (answer !== '') turn.steps.set(step, answer)
    }
    const duplicate = turn.calls.findIndex(existing => existing.step === call.step && existing.step >= 0)
    if (duplicate >= 0) turn.calls[duplicate] = call
    else turn.calls.push(call)
    turn.lastStep = Math.max(turn.lastStep, call.step)
  }

  const rate = exchangeRate(config)
  // Turns are shown in question order. `startMs` can be missing (0) on older
  // logs, so fall back to the first call's timestamp before the record order;
  // otherwise those turns would jump to the top of the list.
  const anchorOf = turn => turn.startMs || turn.calls?.[0]?.atMs || 0
  const list = [...turns.values()].sort((a, b) => anchorOf(a) - anchorOf(b) || a.index - b.index)
  for (const turn of list) {
    turn.calls.sort((a, b) => a.atMs - b.atMs)
    for (const call of turn.calls) {
      for (const key of ['input', 'output', 'cacheRead', 'cacheWrite', 'reasoning']) turn[key] += call[key]
      turn.cost += call.cost
    }
    turn.costCny = turn.cost * rate
    turn.endMs = turn.endMs ?? (turn.calls.length > 0 ? turn.calls[turn.calls.length - 1].atMs : null)
    if (withAnswers) {
      turn.answer = [...turn.steps.entries()]
        .sort((left, right) => left[0] - right[0])
        .map(entry => entry[1])
        .join('\n\n')
      delete turn.steps
    }
  }
  // User messages carry no turn number in older logs, so attribute each prompt
  // by sequence range: the first real user message inside a turn is its prompt.
  for (const record of records) {
    const text = promptTextOf(record)
    if (text === '' || PROMPT_BOILERPLATE.test(text)) continue
    const seq = Number(record.seq)
    if (!Number.isFinite(seq)) continue
    const owner = list.find(turn => turn.startSeq !== null
      && turn.startSeq <= seq
      && (turn.endSeq === null || seq <= turn.endSeq))
    if (owner !== undefined && owner.prompt === '') owner.prompt = text
  }

  const totals = { calls: 0, input: 0, output: 0, cacheRead: 0, cacheWrite: 0, reasoning: 0, cost: 0, costCny: 0 }
  for (const turn of list) {
    totals.calls += turn.calls.length
    for (const key of ['input', 'output', 'cacheRead', 'cacheWrite', 'reasoning', 'cost']) totals[key] += turn[key]
  }
  totals.costCny = totals.cost * rate
  return { turns: list, session, totals, exchangeRate: rate }
}

/** First and last activity timestamps of a session, in ms. */
export function sessionBounds(records) {
  let firstMs = null
  let lastMs = null
  for (const record of records) {
    if (typeof record?.time !== 'number') continue
    if (record.type === 'user/message' || record.type === 'turn/start') {
      if (firstMs === null || record.time < firstMs) firstMs = record.time
    }
    if (lastMs === null || record.time > lastMs) lastMs = record.time
  }
  return { firstMs: firstMs ?? lastMs, lastMs }
}
