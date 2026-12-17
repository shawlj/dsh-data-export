/**
 * DSH 会话数据 导出 — host half.
 *
 * Serves the session catalogue, one session's date span, and the Excel
 * download over a local HTTP prefix, so the browser-side tab stays a thin
 * form and all log decoding stays in Node.
 *
 * @module dsh-data-export
 */

import { buildBundle, restoreBundle } from './lib/bundle.js'
import { fail, isLoopback, isSameOrigin, queryOf, readBody, readJson, sendDownload, sendJson } from './lib/http.js'
import { buildJson, jsonName } from './lib/json.js'
import { buildMarkdown, markdownName } from './lib/markdown.js'
import { buildWorkbook, workbookName } from './lib/report.js'
import { exportMany, exportRange, listIndex, prewarmSessionRows, refreshRows, searchSessions, sessionDetail, sessionRows } from './lib/sessions.js'

const PREFIX = '/dsh-data-export'
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
const ZIP_TYPE = 'application/zip'
const MD_TYPE = 'text/markdown; charset=utf-8'
const JSON_TYPE = 'application/json; charset=utf-8'
const DATE = /^\d{4}-\d{2}-\d{2}$/

export const inject = ['webServer']

export function apply(ctx) {
  const handle = async (req, res) => {
    try {
      if (!isLoopback(req)) return fail(res, 403, 'NOT_LOOPBACK', '仅允许本机访问')
      if (!isSameOrigin(req)) return fail(res, 403, 'BAD_ORIGIN', '跨站请求被拒绝')
      const url = new URL(req.url ?? '/', 'http://localhost')
      const pathname = url.pathname.startsWith(PREFIX) ? url.pathname.slice(PREFIX.length) || '/' : url.pathname
      const method = (req.method ?? 'GET').toUpperCase()
      const params = queryOf(req)

      if (pathname === '/' && method === 'GET') {
        return sendJson(res, 200, { ok: true, name: 'dsh-data-export' })
      }

      if (pathname === '/index' && method === 'GET') {
        return sendJson(res, 200, { ok: true, ...listIndex() })
      }

      if (pathname === '/refresh' && method === 'POST') {
        let body = null
        try {
          body = await readJson(req)
        } catch {
          return fail(res, 400, 'BAD_JSON', '请求体不是合法 JSON')
        }
        const keys = Array.isArray(body?.keys) ? body.keys.filter(item => typeof item === 'string' && item !== '') : []
        if (keys.length === 0) return fail(res, 400, 'BAD_REQUEST', '缺少要刷新的会话 key')
        const from = typeof body?.from === 'string' ? body.from : ''
        const to = typeof body?.to === 'string' ? body.to : ''
        if ((from !== '' && !DATE.test(from)) || (to !== '' && !DATE.test(to))) {
          return fail(res, 400, 'BAD_REQUEST', '内容日期格式不正确')
        }
        try {
          return sendJson(res, 200, { ok: true, rows: refreshRows(keys, { from, to }) })
        } catch (error) {
          return fail(res, 500, 'REFRESH_FAILED', String(error?.message ?? error))
        }
      }

      if (pathname === '/session' && method === 'GET') {
        const key = params.get('key') ?? ''
        if (key === '') return fail(res, 400, 'BAD_REQUEST', '缺少会话参数 key')
        try {
          return sendJson(res, 200, { ok: true, ...sessionDetail(key) })
        } catch (error) {
          return fail(res, 404, 'SESSION_NOT_FOUND', String(error?.message ?? error))
        }
      }

      if (pathname === '/sessions' && method === 'GET') {
        const workspace = params.get('workspace') ?? 'all'
        const from = params.get('from') ?? ''
        const to = params.get('to') ?? ''
        if ((from !== '' && !DATE.test(from)) || (to !== '' && !DATE.test(to))) {
          return fail(res, 400, 'BAD_REQUEST', '内容日期格式不正确')
        }
        try {
          return sendJson(res, 200, { ok: true, ...sessionRows(workspace, { from, to }) })
        } catch (error) {
          const message = String(error?.message ?? error)
          if (message === 'unknown workspace') return fail(res, 404, 'WORKSPACE_NOT_FOUND', '找不到该工作区')
          return fail(res, 500, 'INDEX_FAILED', message)
        }
      }

      if (pathname === '/search' && method === 'GET') {
        const workspace = params.get('workspace') ?? ''
        const query = params.get('q') ?? ''
        const content = params.get('content') === '1' || params.get('content') === 'true'
        try {
          return sendJson(res, 200, { ok: true, ...searchSessions({ workspace, query, content }) })
        } catch (error) {
          return fail(res, 400, 'SEARCH_FAILED', String(error?.message ?? error))
        }
      }

      if (pathname === '/export' && method === 'POST') {
        let body
        try {
          body = await readJson(req)
        } catch {
          return fail(res, 400, 'BAD_JSON', '请求体不是合法 JSON')
        }
        const keys = Array.isArray(body?.keys)
          ? body.keys.filter(item => typeof item === 'string' && item !== '')
          : (typeof body?.key === 'string' && body.key !== '' ? [body.key] : [])
        const from = typeof body?.from === 'string' ? body.from : ''
        const to = typeof body?.to === 'string' ? body.to : ''
        // Optional second window: sessions are gated by whether their first/last
        // record span overlaps the session range, turns by the content range. An empty string means
        // "unbounded" on that side; absent keeps the old single-range default.
        const sessionFrom = typeof body?.sessionFrom === 'string' ? body.sessionFrom : from
        const sessionTo = typeof body?.sessionTo === 'string' ? body.sessionTo : to
        const filename = typeof body?.filename === 'string' ? body.filename : ''
        const chart = body?.chart === true
        // Optional per-sheet field layout: { summary: [key...], turn: [...],
        // daily: [...], call: [...] }. Unknown keys are ignored by report.js.
        const fields = body?.fields !== null && typeof body?.fields === 'object' && !Array.isArray(body.fields)
          ? body.fields
          : undefined
        const format = body?.format === 'bundle'
          ? 'bundle'
          : body?.format === 'md'
            ? 'md'
            : body?.format === 'json'
              ? 'json'
              : 'xlsx'
        const turns = body?.turns !== null && typeof body?.turns === 'object' && !Array.isArray(body.turns)
          ? body.turns
          : {}
        const turnsOf = key => (Array.isArray(turns[key])
          ? turns[key].map(Number).filter(number => Number.isInteger(number) && number > 0)
          : [])
        if (keys.length === 0) return fail(res, 400, 'BAD_REQUEST', '请至少选择一个会话')
        if (format === 'bundle') {
          try {
            const bundle = buildBundle(keys)
            let name = filename !== '' ? filename : bundle.filename
            // Users often type a bare name in the dialog; keep the archive extension.
            if (!name.toLowerCase().endsWith('.zip')) name += '.zip'
            return sendDownload(res, bundle.buffer, name, ZIP_TYPE, 'sessions.zip')
          } catch (error) {
            const message = String(error?.message ?? error)
            if (message === 'unknown session') return fail(res, 404, 'SESSION_NOT_FOUND', '找不到该会话日志')
            return fail(res, 400, 'BUNDLE_FAILED', message)
          }
        }
        const dateOk = value => value === '' || DATE.test(value)
        if (!dateOk(from) || !dateOk(to) || !dateOk(sessionFrom) || !dateOk(sessionTo)) {
          return fail(res, 400, 'BAD_REQUEST', '日期需为 YYYY-MM-DD，留空表示不限；from/to 为内容范围，sessionFrom/sessionTo 为会话范围')
        }
        if (format === 'md') {
          try {
            const sessions = keys.map(key => exportRange(key, from, to, { answers: true, turns: turnsOf(key), sessionFrom, sessionTo }))
            const text = buildMarkdown(sessions)
            let name = filename !== '' ? filename : markdownName()
            if (!name.toLowerCase().endsWith('.md')) name += '.md'
            return sendDownload(res, Buffer.from(text, 'utf8'), name, MD_TYPE, 'transcript.md')
          } catch (error) {
            const message = String(error?.message ?? error)
            if (message === 'unknown session') return fail(res, 404, 'SESSION_NOT_FOUND', '找不到该会话日志')
            if (message === 'invalid date' || message === 'invalid range') {
              return fail(res, 400, 'BAD_RANGE', '日期范围无效、超出会话范围，或所选会话在该范围内没有对话')
            }
            return fail(res, 400, 'EXPORT_FAILED', message)
          }
        }
        // JSON carries the whole record set, so answers are always decoded there;
        // the workbook only decodes them when the turn sheet asks for「本轮回答」.
        const wantsAnswer = format === 'json' || (Array.isArray(fields?.turn) && fields.turn.some(entry => (
          typeof entry === 'string' ? entry : entry?.key
        ) === 'answer'))
        let data
        try {
          data = keys.length === 1
            ? exportRange(keys[0], from, to, { turns: turnsOf(keys[0]), sessionFrom, sessionTo, answers: wantsAnswer })
            : exportMany(keys, from, to, { turnsByKey: turns, sessionFrom, sessionTo, answers: wantsAnswer })
        } catch (error) {
          const message = String(error?.message ?? error)
          if (message === 'unknown session') return fail(res, 404, 'SESSION_NOT_FOUND', '找不到该会话日志')
          if (message === 'no session in range') {
            return fail(res, 400, 'BAD_RANGE', '所选会话的起止时间都不在会话时间范围内，请放宽会话时间。')
          }
          if (message === 'no turns in range') {
            return fail(res, 400, 'BAD_RANGE', '会话在范围内，但其内容没有落在内容时间范围内的轮次，请放宽内容时间。')
          }
          if (message === 'invalid date' || message === 'invalid range') {
            return fail(res, 400, 'BAD_RANGE', '日期范围无效或超出会话范围')
          }
          return fail(res, 400, 'EXPORT_FAILED', message)
        }
        if (format === 'json') {
          const payload = buildJson(data)
          const name = jsonName(data, { filename })
          return sendDownload(res, Buffer.from(payload, 'utf8'), name, JSON_TYPE, 'export.json')
        }
        const sheets = Array.isArray(body?.sheets)
          ? body.sheets.filter(id => typeof id === 'string')
          : undefined
        const buffer = buildWorkbook(data, { chart, fields, sheets })
        return sendDownload(res, buffer, workbookName(data, { filename }), XLSX_TYPE)
      }

      if (pathname === '/import' && method === 'POST') {
        let body
        try {
          body = await readBody(req, 256 * 1024 * 1024)
        } catch {
          return fail(res, 400, 'BAD_BODY', '读取上传内容失败')
        }
        if (body.length === 0) return fail(res, 400, 'BAD_BODY', '没有收到文件内容')
        try {
          const result = restoreBundle(body, { overwrite: url.searchParams.get('overwrite') === '1' })
          return sendJson(res, 200, { ok: true, ...result })
        } catch (error) {
          const message = String(error?.message ?? error)
          if (message === 'body too large') return fail(res, 413, 'TOO_LARGE', '文件过大')
          if (message === 'unknown session') return fail(res, 400, 'BAD_BODY', '会话包里的会话日志无法读取')
          // Malformed archives are the caller's mistake, not a server failure.
          if (message.startsWith('not a zip') || message.startsWith('zip ') || message.startsWith('corrupt ')
            || message.startsWith('unsupported zip') || message === 'zip64 archives are not supported') {
            return fail(res, 400, 'BAD_BODY', `不是有效的会话包：${message}`)
          }
          return fail(res, 500, 'IMPORT_FAILED', `导入失败：${message}`)
        }
      }

      return fail(res, 404, 'NOT_FOUND', `未知路径：${pathname}`)
    } catch (error) {
      return fail(res, 500, 'INTERNAL', String(error?.message ?? error))
    }
  }

  // Warm the summary cache in the background a few seconds after startup so
  // the first panel open is a cache read. The prewarm yields between files.
  ctx.effect(() => {
    const timer = setTimeout(() => {
      void prewarmSessionRows().catch(() => {})
    }, 4000)
    return () => clearTimeout(timer)
  }, 'dsh-data-export: prewarm')

  ctx.effect(() => {
    const dispose = ctx.webServer.register({ kind: 'prefix', path: PREFIX, handler: handle })
    return () => {
      if (typeof dispose === 'function') dispose()
    }
  }, 'dsh-data-export: routes')
}
