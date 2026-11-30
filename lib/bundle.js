/**
 * Session bundles: a ZIP that carries the untouched session logs plus a
 * manifest, so the same conversations can be restored on this machine or
 * handed to someone else.
 *
 * @module dsh-data-export/bundle
 */

import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { paths } from './ledger.js'
import { SESSION_FILE } from './session-log.js'
import { resolveSessionFile, sessionInfo } from './sessions.js'
import { unzipSync } from './unzip.js'
import { zipSync } from './xlsx.js'

const SAFE_PART = /^[A-Za-z0-9._-]+$/

const README = `# DSH 会话包

这个 ZIP 由 dsh-data-export 生成，包含若干会话的原始日志（session.v4.jsonl.zstd）
和一份 manifest.json。

## 在 DSH 里导入

在「工作区栏 → 导出」弹窗底部点「导入会话包」，选择本文件即可。日志会写回
~/.dsh/sessions/<工作区目录>/<会话 id>/session.v4.jsonl.zstd。

## 手动导入

把 sessions/ 下的每个子目录（<工作区目录>/<会话 id>/）复制到
~/.dsh/sessions/ 对应位置，刷新 DSH 的会话列表即可看到这些对话。

如果目标机器上不存在日志里记录的工作区路径（cwd），会话会出现在按该路径命名的
工作区分组下；添加同名工作区即可正常打开。
`

/** `2026-11-26` in Asia/Shanghai. */
function today() {
  return new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date())
}

/**
 * Build an archivable ZIP from the given session keys.
 * @param {string[]} keys
 * @returns {{buffer: Buffer, filename: string, count: number}}
 */
export function buildBundle(keys) {
  const unique = [...new Set(keys)]
  const manifest = {
    generator: 'dsh-data-export',
    format: 1,
    exportedAt: new Date().toISOString(),
    sessions: [],
  }
  const entries = []
  for (const key of unique) {
    const file = resolveSessionFile(key)
    if (file === null) throw new Error('unknown session')
    const info = sessionInfo(key)
    const [dir, id] = key.split('/')
    entries.push({ name: `sessions/${dir}/${id}/${SESSION_FILE}`, data: readFileSync(file) })
    manifest.sessions.push({
      dir,
      id,
      cwd: info.cwd,
      title: info.title,
      createdAt: info.createdAt,
      firstDate: info.firstDate,
      lastDate: info.lastDate,
      turns: info.turns,
      calls: info.calls,
      bytes: statSync(file).size,
    })
  }
  entries.push({ name: 'manifest.json', data: JSON.stringify(manifest, null, 2) })
  entries.push({ name: 'README.md', data: README })
  const count = manifest.sessions.length
  const label = count === 1 ? manifest.sessions[0].title || manifest.sessions[0].id : `${count}个会话`
  const filename = `DSH会话包-${label}_${today()}.zip`.replace(/[\\/:*?"<>|]+/g, '-').slice(0, 120)
  return { buffer: zipSync(entries), filename, count }
}

/**
 * Restore a session bundle into the local DSH home.
 * @param {Buffer} buffer - the uploaded ZIP.
 * @param {{overwrite?: boolean}} options
 * @returns {{restored: number, skipped: number, sessions: {dir: string, id: string, title: string}[]}}
 */
export function restoreBundle(buffer, options = {}) {
  const files = unzipSync(buffer)
  const manifestRaw = files.get('manifest.json')
  let manifest = null
  if (manifestRaw !== undefined) {
    try {
      manifest = JSON.parse(manifestRaw.toString('utf8'))
    } catch {
      manifest = null
    }
  }
  const root = resolve(paths().sessions)
  const titles = new Map()
  if (manifest !== null && Array.isArray(manifest.sessions)) {
    for (const session of manifest.sessions) {
      if (session !== null && typeof session === 'object') titles.set(`${session.dir}/${session.id}`, String(session.title ?? ''))
    }
  }
  const restored = []
  let skipped = 0
  for (const [name, data] of files) {
    const match = /^sessions\/([^/]+)\/([^/]+)\/session\.v4\.jsonl\.zstd$/.exec(name)
    if (match === null) continue
    const [, dir, id] = match
    if (!SAFE_PART.test(dir) || !SAFE_PART.test(id)) continue
    const targetDir = resolve(join(root, dir, id))
    if (!targetDir.startsWith(`${root}/`) && !targetDir.startsWith(`${root}\\`)) continue
    const target = join(targetDir, SESSION_FILE)
    if (existsSync(target) && options.overwrite !== true) {
      skipped += 1
      continue
    }
    mkdirSync(targetDir, { recursive: true })
    writeFileSync(target, data)
    restored.push({ dir, id, title: titles.get(`${dir}/${id}`) ?? '' })
  }
  return { restored: restored.length, skipped, sessions: restored }
}
