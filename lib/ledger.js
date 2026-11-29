/**
 * The cost-meter ledger: configuration (prices, exchange rate, peak windows)
 * and the per-session display titles the cost panel uses.
 *
 * Only read; the plugin never writes the ledger.
 *
 * @module dsh-data-export/ledger
 */

import { existsSync, readFileSync, statSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'

/** Resolve the DSH home directory the Host uses. */
export function dshHome() {
  const fromEnv = process.env.DSH_HOME
  if (typeof fromEnv === 'string' && fromEnv !== '') return fromEnv
  return join(homedir(), '.dsh')
}

/** Absolute paths this plugin reads. */
export function paths() {
  const home = dshHome()
  return {
    home,
    sessions: join(home, 'sessions'),
    ledger: join(home, 'storages', 'cost-meter', 'ledger.json'),
  }
}

/** Cached ledger read, invalidated by size+mtime. */
let cached = null

/**
 * Load the ledger document (or a minimal default when it is absent).
 * @returns {{config: any, titles: Map<string, string>, days: any[], raw: any}}
 */
export function loadLedger() {
  const { ledger } = paths()
  if (!existsSync(ledger)) return emptyLedger()
  let info
  try {
    info = statSync(ledger)
  } catch {
    return emptyLedger()
  }
  const stamp = `${info.size}:${info.mtimeMs}`
  if (cached !== null && cached.stamp === stamp) return cached.value
  let raw
  try {
    raw = JSON.parse(readFileSync(ledger, 'utf8'))
  } catch {
    return emptyLedger()
  }
  const value = indexLedger(raw)
  cached = { stamp, value }
  return value
}

/** Build the derived view: configuration, day list, session titles. */
function indexLedger(raw) {
  const config = raw?.config !== null && typeof raw?.config === 'object' ? raw.config : {}
  const titles = new Map()
  const days = []
  const dayTable = raw?.days !== null && typeof raw?.days === 'object' ? raw.days : {}
  for (const [date, day] of Object.entries(dayTable)) {
    const sessions = Array.isArray(day?.sessions) ? day.sessions : []
    days.push({ date, ...summarise(day), sessions: sessions.length })
    for (const session of sessions) {
      if (typeof session?.id !== 'string') continue
      if (typeof session.title === 'string' && session.title !== '') titles.set(session.id, session.title)
    }
  }
  days.sort((a, b) => a.date.localeCompare(b.date))
  return { config, titles, days, raw }
}

/** Keep the fields the export sheet needs from one ledger day. */
function summarise(day) {
  const pick = ['input', 'output', 'cacheRead', 'cacheWrite', 'calls', 'cost', 'costCny']
  const out = {}
  for (const key of pick) out[key] = Number(day?.[key]) || 0
  return out
}

/** A ledger object with no pricing opinion: every call becomes unpriced. */
function emptyLedger() {
  return { config: {}, titles: new Map(), days: [], raw: {} }
}

/** USD→CNY rate the in-app display uses. */
export function exchangeRate(config) {
  const rate = Number(config?.exchangeRate)
  return Number.isFinite(rate) && rate > 0 ? rate : 6.6645
}
