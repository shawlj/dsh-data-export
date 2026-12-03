/**
 * Turns an export result (one or many sessions) into the workbook the user
 * downloads: an overview sheet, one row per session, one row per turn and one
 * row per billed call. The optional chart renders the per-session USD totals.
 *
 * @module dsh-data-export/report
 */

import { buildXlsx } from './xlsx.js'

const CST = 'Asia/Shanghai'

const timestamp = atMs => {
  if (typeof atMs !== 'number' || !Number.isFinite(atMs)) return ''
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: CST, year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false,
  }).formatToParts(new Date(atMs))
  const pick = type => parts.find(part => part.type === type)?.value ?? ''
  const hour = pick('hour') === '24' ? '00' : pick('hour')
  return `${pick('year')}-${pick('month')}-${pick('day')} ${hour}:${pick('minute')}:${pick('second')}`
}

const today = () => {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: CST, year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false,
  }).formatToParts(new Date())
  const pick = type => parts.find(part => part.type === type)?.value ?? ''
  const hour = pick('hour') === '24' ? '00' : pick('hour')
  return `${pick('year')}-${pick('month')}-${pick('day')}_${hour}${pick('minute')}${pick('second')}`
}

const duration = (startMs, endMs) => {
  if (typeof startMs !== 'number' || typeof endMs !== 'number') return ''
  const seconds = Math.max(0, Math.round((endMs - startMs) / 1000))
  const h = Math.floor(seconds / 3600)
  const m = Math.floor((seconds % 3600) / 60)
  const s = seconds % 60
  return `${h}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`
}

const tokensOf = totals => totals.input + totals.cacheRead + totals.cacheWrite + totals.output

/** Cache-read share of prompt tokens; the exported column is a 0–1 fraction. */
const hitRateOf = totals => {
  const prompt = totals.input + totals.cacheRead
  return prompt > 0 ? totals.cacheRead / prompt : ''
}

const statusOf = info => (info.archived === true ? '归档' : '活跃')

const turnDurationTotal = sessions => {
  let ms = 0
  for (const item of sessions) {
    for (const turn of item.turns) {
      if (Number.isFinite(turn.startMs) && Number.isFinite(turn.endMs) && turn.endMs > turn.startMs) {
        ms += turn.endMs - turn.startMs
      }
    }
  }
  return duration(0, ms)
}

const modelsOf = turn => {
  const seen = new Set()
  for (const call of turn.calls) if (call.model !== '') seen.add(call.model)
  return [...seen].join(', ')
}

const sessionLabel = info => info.title || info.id || info.key || '（无标题）'

/** Full user prompt for the `用户请求(摘要)` column (no truncation). */
const promptSummary = turn => String(turn.prompt ?? '')
  .replace(/\s+/g, ' ')
  .trim()

/** Excel caps one cell at 32,767 characters; keep a marker when clipping. */
const CELL_LIMIT = 32000
const clipCell = text => (text.length > CELL_LIMIT
  ? `${text.slice(0, CELL_LIMIT)}\n…（已截断：超出 Excel 单元格上限）`
  : text)

/** Column name for a zero-based index: 0 → A, 25 → Z, 26 → AA. */
const columnLetter = index => {
  let name = ''
  let n = index + 1
  while (n > 0) {
    const rem = (n - 1) % 26
    name = String.fromCharCode(65 + rem) + name
    n = Math.floor((n - 1) / 26)
  }
  return name
}

/** Every tool invocation of one step: name, full arguments and full result. */
const toolTextOf = call => {
  const items = Array.isArray(call.toolDetails) ? call.toolDetails : []
  if (items.length === 0) return (call.tools ?? []).join(', ')
  return items.map((item, index) => {
    const parts = [`${index + 1}. ${item.name}`]
    if (item.arguments !== '') parts.push(`参数: ${item.arguments}`)
    if (item.result !== '') parts.push(`结果:\n${item.result}`)
    return parts.join('\n')
  }).join('\n\n')
}

const folderName = value => String(value ?? '').split(/[\\/]+/).filter(Boolean).pop() ?? ''

/**
 * Human workspace label: the DSH workspace alias (rename) when one is set,
 * otherwise the project folder name. No "工作区 2"-style suffixes.
 */
const workspaceLabels = sessions => sessions.map(item => {
  const alias = String(item.info?.workspace ?? '').trim()
  if (alias !== '') return alias
  return folderName(item.info?.cwd) || '（未知工作区）'
})

/** Normalise both the single-session and the batch shapes into a session list. */
const sessionList = data => {
  if (Array.isArray(data.sessions)) return data.sessions
  if (data.info !== undefined) return [{ info: data.info, turns: data.turns, totals: data.totals }]
  return []
}

/**
 * Build the .xlsx bytes for one export.
 * @param {{sessions?: {info: any, turns: any[], totals: any}[], info?: any, turns?: any[], totals: any, range: {from: string, to: string}}} data
 * @param {{chart?: boolean}} [options]
 * @returns {Buffer}
 */
export function buildWorkbook(data, options = {}) {
  const sessions = sessionList(data)
  const totals = data.totals
  const range = data.range
  const rate = sessions[0]?.info.exchangeRate ?? 1
  const grandTokens = tokensOf(totals)

  const workspaces = workspaceLabels(sessions)

  /** First and last activity of one session, as UTC+8 timestamps. */
  const spanOf = item => {
    let start = Infinity
    let end = -Infinity
    for (const turn of item.turns) {
      if (Number.isFinite(turn.startMs) && turn.startMs > 0 && turn.startMs < start) start = turn.startMs
      const stop = turn.endMs ?? turn.startMs
      if (Number.isFinite(stop) && stop > end) end = stop
    }
    return {
      start: Number.isFinite(start) ? timestamp(start) : (item.info.firstDate ?? ''),
      end: Number.isFinite(end) ? timestamp(end) : (item.info.lastDate ?? ''),
    }
  }

  const providersOf = turn => {
    const seen = new Set()
    for (const call of turn.calls) if (call.provider !== '') seen.add(call.provider)
    return [...seen].join(', ')
  }

  const pricedOf = turn => (turn.calls.length === 0
    ? ''
    : turn.calls.every(call => call.priced) ? '是' : '否（含未定价调用）')

  const peakOf = turn => (turn.calls.some(call => call.peak)
    ? (turn.calls.every(call => call.peak) ? '是' : '部分')
    : '否')

  const sumOf = (columnIndex, count) => ({
    f: `SUM(${columnLetter(columnIndex)}2:${columnLetter(columnIndex)}${count + 1})`,
  })

  // One row per session with workspace and the session's own span.
  const summaryRows = sessions.map((item, index) => {
    const span = spanOf(item)
    return [
      index + 1,
      workspaces[index],
      statusOf(item.info),
      item.info.id ?? '',
      sessionLabel(item.info),
      timestamp(item.info.createdAt),
      span.start,
      span.end,
      item.turns.length,
      item.totals.calls,
      item.totals.input,
      item.totals.output,
      item.totals.cacheRead,
      hitRateOf(item.totals),
      tokensOf(item.totals),
      item.totals.costCny,
      item.totals.cost,
    ]
  })

  const turnRows = []
  /** @type {Map<string, any>} */
  const dayBuckets = new Map()
  sessions.forEach((item, sessionIndex) => {
    item.turns.forEach((turn, index) => {
      turnRows.push([
        turnRows.length + 1,
        workspaces[sessionIndex],
        sessionLabel(item.info),
        index + 1,
        clipCell(promptSummary(turn)),
        clipCell(turn.answer ?? ''),
        timestamp(turn.startMs),
        timestamp(turn.endMs),
        duration(turn.startMs, turn.endMs),
        providersOf(turn),
        modelsOf(turn),
        turn.input,
        turn.output,
        turn.cacheRead,
        hitRateOf(turn),
        tokensOf(turn),
        turn.cost * rate,
        turn.cost,
        peakOf(turn),
        pricedOf(turn),
      ])
      const day = typeof turn.startMs === 'number' && turn.startMs > 0 ? timestamp(turn.startMs).slice(0, 10) : ''
      if (day === '') return
      let bucket = dayBuckets.get(day)
      if (bucket === undefined) {
        bucket = { turns: 0, calls: 0, input: 0, output: 0, cacheRead: 0, cacheWrite: 0, cost: 0, peak: 0 }
        dayBuckets.set(day, bucket)
      }
      bucket.turns += 1
      bucket.calls += turn.calls.length
      bucket.input += turn.input
      bucket.output += turn.output
      bucket.cacheRead += turn.cacheRead
      bucket.cacheWrite += turn.cacheWrite
      bucket.cost += turn.cost
      bucket.peak += turn.calls.filter(call => call.peak).length
    })
  })

  const dayRows = [...dayBuckets.entries()]
    .sort((left, right) => left[0].localeCompare(right[0]))
    .map(([day, bucket], index) => [
      index + 1,
      day,
      bucket.turns,
      bucket.calls,
      bucket.input,
      bucket.output,
      bucket.cacheRead,
      hitRateOf(bucket),
      bucket.input + bucket.output + bucket.cacheRead + bucket.cacheWrite,
      bucket.cost,
      bucket.cost * rate,
      bucket.peak,
    ])

  const callRows = []
  sessions.forEach((item, sessionIndex) => {
    item.turns.forEach((turn, turnIndex) => {
      turn.calls.forEach(call => {
        callRows.push([
          callRows.length + 1,
          workspaces[sessionIndex],
          sessionLabel(item.info),
          timestamp(call.atMs),
          call.step,
          clipCell(promptSummary(turn)),
          turnIndex + 1,
          clipCell(toolTextOf(call)),
          call.provider,
          call.model,
          call.input,
          call.output,
          call.cacheRead,
          hitRateOf(call),
          tokensOf(call),
          call.cost * rate,
          call.cost,
          call.peak ? '是' : '否',
          call.priced ? '是' : '否（无单价，按 0 计）',
        ])
      })
    })
  })

  const turnsTotal = sessions.reduce((sum, item) => sum + item.turns.length, 0)
  const dayPeak = dayRows.reduce((sum, row) => sum + row[11], 0)

  // Column keys are stable so the client can store a per-sheet layout
  // (which fields to export and in which order) and have it applied here.
  const sheets = [
    {
      id: 'summary',
      name: '会话汇总',
      freezeKey: 'end',
      columns: [
        { key: 'index', label: '序号', width: 6, type: 'int' },
        { key: 'workspace', label: '工作区', width: 22 },
        { key: 'status', label: '状态', width: 9 },
        { key: 'sessionId', label: '会话 ID', width: 38 },
        { key: 'session', label: '会话', width: 36 },
        { key: 'created', label: '创建时间', width: 21 },
        { key: 'start', label: '开始时间', width: 21 },
        { key: 'end', label: '结束时间', width: 21 },
        { key: 'turns', label: '轮数', width: 8, type: 'int' },
        { key: 'calls', label: 'API 调用', width: 9, type: 'int' },
        { key: 'input', label: '输入toks', width: 15, type: 'token' },
        { key: 'output', label: '输出toks', width: 15, type: 'token' },
        { key: 'cacheRead', label: '缓存命中toks', width: 16, type: 'token' },
        { key: 'hitRate', label: '缓存命中率', width: 11, type: 'pct' },
        { key: 'total', label: '合计 toks', width: 15, type: 'token' },
        { key: 'costCny', label: '费用 CNY', width: 13, type: 'cny' },
        { key: 'costUsd', label: '费用 USD', width: 14, type: 'usd' },
      ],
      rows: summaryRows,
      totalSpec: {
        index: '合计',
        turns: 'sum', calls: 'sum', input: 'sum', output: 'sum', cacheRead: 'sum',
        hitRate: 'hit', total: 'sum', costCny: 'sum', costUsd: 'sum',
      },
    },
    {
      id: 'turn',
      name: '每轮汇总',
      freezeKey: 'prompt',
      columns: [
        { key: 'index', label: '序号', width: 6, type: 'int' },
        { key: 'workspace', label: '工作区', width: 22 },
        { key: 'session', label: '会话', width: 36 },
        { key: 'turn', label: '轮次', width: 8, type: 'int' },
        { key: 'prompt', label: '用户请求(摘要)', width: 60, type: 'longtext' },
        { key: 'answer', label: '本轮回答', width: 80, type: 'longtext' },
        { key: 'start', label: '开始时间', width: 21 },
        { key: 'end', label: '结束时间', width: 21 },
        { key: 'duration', label: '时长', width: 10 },
        { key: 'provider', label: '供应商', width: 20 },
        { key: 'model', label: '模型', width: 26 },
        { key: 'input', label: '输入toks', width: 15, type: 'token' },
        { key: 'output', label: '输出toks', width: 15, type: 'token' },
        { key: 'cacheRead', label: '缓存命中toks', width: 16, type: 'token' },
        { key: 'hitRate', label: '缓存命中率', width: 11, type: 'pct' },
        { key: 'total', label: '合计 toks', width: 15, type: 'token' },
        { key: 'costCny', label: '费用 CNY', width: 13, type: 'cny' },
        { key: 'costUsd', label: '费用 USD', width: 14, type: 'usd' },
        { key: 'peak', label: '峰时', width: 7 },
        { key: 'priced', label: '已定价', width: 18 },
      ],
      rows: turnRows,
      totalSpec: {
        index: '合计', duration: 'duration',
        input: 'sum', output: 'sum', cacheRead: 'sum',
        hitRate: 'hit', total: 'sum', costCny: 'sum', costUsd: 'sum',
      },
    },
    {
      id: 'daily',
      name: '按日汇总',
      columns: [
        { key: 'index', label: '序号', width: 6, type: 'int' },
        { key: 'date', label: '日期', width: 12 },
        { key: 'turns', label: '轮数', width: 8, type: 'int' },
        { key: 'calls', label: 'API调用', width: 9, type: 'int' },
        { key: 'input', label: '输入toks', width: 15, type: 'token' },
        { key: 'output', label: '输出toks', width: 15, type: 'token' },
        { key: 'cacheRead', label: '缓存命中toks', width: 16, type: 'token' },
        { key: 'hitRate', label: '缓存命中率', width: 11, type: 'pct' },
        { key: 'total', label: '总toks', width: 15, type: 'token' },
        { key: 'costUsd', label: '费用(USD)', width: 14, type: 'usd' },
        { key: 'costCny', label: '费用(CNY)', width: 13, type: 'cny' },
        { key: 'peak', label: '其中峰时调用', width: 15, type: 'int' },
      ],
      rows: dayRows,
      totalSpec: {
        index: '合计',
        turns: 'sum', calls: 'sum', input: 'sum', output: 'sum', cacheRead: 'sum',
        hitRate: 'hit', total: 'sum', costUsd: 'sum', costCny: 'sum', peak: 'peak',
      },
    },
    {
      id: 'call',
      name: '调用明细',
      freezeKey: 'prompt',
      columns: [
        { key: 'index', label: '序号', width: 6, type: 'int' },
        { key: 'workspace', label: '工作区', width: 22 },
        { key: 'session', label: '会话', width: 36 },
        { key: 'time', label: '时间', width: 21 },
        { key: 'step', label: '步骤', width: 8, type: 'int' },
        { key: 'prompt', label: '用户请求(摘要)', width: 60, type: 'longtext' },
        { key: 'turn', label: '轮次', width: 8, type: 'int' },
        { key: 'tools', label: '工具调用', width: 80, type: 'longtext' },
        { key: 'provider', label: '供应商', width: 20 },
        { key: 'model', label: '模型', width: 26 },
        { key: 'input', label: '输入 toks', width: 15, type: 'token' },
        { key: 'output', label: '输出 toks', width: 15, type: 'token' },
        { key: 'cacheRead', label: '缓存命中', width: 15, type: 'token' },
        { key: 'hitRate', label: '缓存命中率', width: 11, type: 'pct' },
        { key: 'total', label: '合计 toks', width: 15, type: 'token' },
        { key: 'costCny', label: '费用 CNY', width: 13, type: 'cny' },
        { key: 'costUsd', label: '费用 USD', width: 14, type: 'usd' },
        { key: 'peak', label: '峰时', width: 7 },
        { key: 'priced', label: '已定价', width: 18 },
      ],
      rows: callRows,
      totalSpec: {
        index: '合计',
        input: 'sum', output: 'sum', cacheRead: 'sum',
        hitRate: 'hit', total: 'sum', costCny: 'sum', costUsd: 'sum',
      },
    },
  ]

  const totalRowOf = (columns, rows, spec) => columns.map((column, index) => {
    const rule = spec[column.key]
    if (rule === undefined) return ''
    if (rule === 'sum') return sumOf(index, rows.length)
    if (rule === 'hit') return hitRateOf(totals)
    if (rule === 'duration') return turnDurationTotal(sessions)
    if (rule === 'peak') return dayPeak
    if (typeof rule === 'string') return rule
    return ''
  })

  // Layout entries are either a column key ("end") or an object with a custom
  // header label ({ key: 'costCny', label: '费用（人民币）' }). The client sends
  // the second form so renamed headers survive into the workbook.
  const project = (sheet, layout) => {
    const known = new Set(sheet.columns.map(column => column.key))
    const picked = []
    if (Array.isArray(layout)) {
      for (const entry of layout) {
        const key = typeof entry === 'string'
          ? entry
          : (entry !== null && typeof entry === 'object' ? entry.key : undefined)
        if (typeof key !== 'string' || !known.has(key) || picked.some(item => item.key === key)) continue
        // A layout may carry the full field list with an on-flag; unticked ones are skipped.
        if (entry !== null && typeof entry === 'object' && entry.on === false) continue
        const label = entry !== null && typeof entry === 'object' && typeof entry.label === 'string'
          ? entry.label.trim().slice(0, 120)
          : ''
        picked.push({ key, label })
      }
    }
    const keys = picked.length === 0 ? sheet.columns.map(column => column.key) : picked.map(item => item.key)
    const indexOf = new Map(sheet.columns.map((column, index) => [column.key, index]))
    const indexes = keys.map(key => indexOf.get(key))
    const labels = new Map(picked.filter(item => item.label !== '').map(item => [item.key, item.label]))
    const columns = keys.map(key => {
      const column = sheet.columns[indexOf.get(key)]
      return labels.has(key) ? { ...column, label: labels.get(key) } : column
    })
    const rows = sheet.rows.map(row => indexes.map(index => row[index]))
    let freeze = 0
    if (sheet.freezeKey !== undefined) {
      const at = keys.indexOf(sheet.freezeKey)
      if (at >= 0) freeze = at + 1
    }
    return {
      name: sheet.name,
      columns,
      rows,
      freeze,
      total: sheet.totalSpec === undefined ? null : totalRowOf(columns, rows, sheet.totalSpec),
    }
  }

  const fields = options?.fields
  // Callers may switch individual worksheets off from the export dialog. An
  // empty or fully filtered list falls back to every sheet so the workbook
  // always has at least one worksheet.
  const wanted = Array.isArray(options?.sheets)
    ? new Set(options.sheets.filter(id => typeof id === 'string'))
    : null
  const chosen = wanted === null ? sheets : sheets.filter(sheet => wanted.has(sheet.id))
  const kept = chosen.length === 0 ? sheets : chosen
  return buildXlsx(kept.map(sheet => project(sheet, fields?.[sheet.id])))

}

const safeName = value => String(value ?? '')
  .replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '-')
  .replace(/\s+/g, ' ')
  .replace(/-+/g, '-')
  .replace(/^[-\s]+|[-\s]+$/g, '')
  .slice(0, 80)

/**
 * Suggested download name for one export.
 * @param {{sessions?: any[], info?: any, range: {from: string}}} data
 * @param {{filename?: string}} [options]
 */
export function workbookName(data, options = {}) {
  const custom = safeName(options.filename)
  if (custom !== '') return custom.toLowerCase().endsWith('.xlsx') ? custom : `${custom}.xlsx`
  const sessions = sessionList(data)
  const day = today()
  if (sessions.length === 1) {
    return `${safeName(sessionLabel(sessions[0].info)) || 'session'}_${day}.xlsx`
  }
  return `批量导出-${sessions.length}个会话_${day}.xlsx`
}
