/**
 * Markdown transcript of the assistant answers, one section per turn.
 *
 * The export mirrors the archive format the team keeps in `docs/`:
 *
 * ```
 * ## 2026-11-15 00:08:48
 * ### 本轮回答消耗：第1轮 用时：2:27:16 调用：737 输入 token：2.57M ...
 * - 设计文件
 *     - 修改 `xxx`
 * ```
 *
 * Only the assistant text is emitted; prompts and tool traffic stay in the
 * Excel/JSON exports.
 *
 * @module dsh-data-export/markdown
 */

const CST_OFFSET_MS = 8 * 60 * 60 * 1000

const pad = (value, size = 2) => String(value).padStart(size, '0')

/** `YYYY-MM-DD HH:mm:ss` in Asia/Shanghai (DST free, so a fixed offset is exact). */
export function markdownStamp(ms) {
  const value = Number(ms)
  if (!Number.isFinite(value) || value <= 0) return ''
  const date = new Date(value + CST_OFFSET_MS)
  return `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())} `
    + `${pad(date.getUTCHours())}:${pad(date.getUTCMinutes())}:${pad(date.getUTCSeconds())}`
}

/** `H:mm:ss` for a duration in milliseconds. */
export function markdownDuration(ms) {
  const total = Math.max(0, Math.round((Number(ms) || 0) / 1000))
  const hours = Math.floor(total / 3600)
  const minutes = Math.floor((total % 3600) / 60)
  return `${hours}:${pad(minutes)}:${pad(total % 60)}`
}

const trimZeros = text => (text.includes('.') ? text.replace(/0+$/, '').replace(/\.$/, '') : text)

/** Token counts in the same K/M style as the table. */
export function markdownTokens(value) {
  const number = Number(value) || 0
  if (Math.abs(number) >= 1e6) return `${trimZeros((number / 1e6).toFixed(2))}M`
  if (Math.abs(number) >= 1e3) return `${trimZeros((number / 1e3).toFixed(1))}K`
  return number.toLocaleString('en-US')
}

const money = turn => `¥${(turn.costCny ?? 0).toFixed(2)} / $${(turn.cost ?? 0).toFixed(2)}`

/**
 * Answers are markdown too, and often carry their own `##` sections. Demote
 * them by two levels so the turn heading (`##` date) stays the outer level.
 */
const demoteHeadings = text => text.replace(/^(#{1,6})\s+/gm, (_match, hashes) => `${'#'.repeat(Math.min(6, hashes.length + 2))} `)

const totalTokensOf = turn => (turn.input ?? 0) + (turn.output ?? 0) + (turn.cacheRead ?? 0) + (turn.cacheWrite ?? 0)

/** One `##`/`###` block for a turn plus its assistant answer. */
function turnBlock(turn) {
  const lines = []
  const stamp = markdownStamp(turn.startMs ?? turn.calls?.[0]?.atMs ?? 0)
  if (stamp !== '') lines.push(`## ${stamp}`, '')
  const duration = markdownDuration((turn.endMs ?? 0) - (turn.startMs ?? 0))
  lines.push(
    `### 本轮回答消耗：第${turn.index}轮 用时：${duration} 调用：${turn.calls?.length ?? 0} `
    + `输入 token：${markdownTokens(turn.input)} 输出 token：${markdownTokens(turn.output)} `
    + `合计 token：${markdownTokens(totalTokensOf(turn))} 花费：${money(turn)}`,
    '',
  )
  const answer = typeof turn.answer === 'string' ? turn.answer.trim() : ''
  if (answer !== '') lines.push(demoteHeadings(answer), '')
  return lines.join('\n')
}

/**
 * Render selected sessions (as returned by `exportRange(..., { answers: true })`).
 * @param {any[]} sessions
 * @returns {string}
 */
export function buildMarkdown(sessions) {
  const list = Array.isArray(sessions) ? sessions.filter(Boolean) : []
  const chunks = []
  const many = list.length > 1
  for (const session of list) {
    const title = String(session?.info?.title ?? session?.info?.id ?? '会话')
    if (many) chunks.push(`# 会话：${title}`, '')
    const turns = Array.isArray(session?.turns) ? session.turns : []
    for (const turn of turns) chunks.push(turnBlock(turn))
  }
  return `${chunks.join('\n').trim()}\n`
}

/** Default file name: `yyyy-MM-dd_HHmmss.md`. */
export function markdownName(nowMs = Date.now()) {
  const stamp = markdownStamp(nowMs).replace(' ', '_').replace(/:/g, '')
  return `${stamp}.md`
}
