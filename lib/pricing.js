/**
 * Token pricing taken from the cost-meter ledger configuration.
 *
 * The ledger is the same file the in-app cost display bills from, so a price
 * the user accepted or synchronised there is what this plugin reports. When a
 * model has no entry, `prices.default` applies; when nothing matches at all the
 * call is reported unpriced with a zero cost rather than a guess.
 *
 * @module dsh-data-export/pricing
 */

/** Hours inside one UTC peak window list: `{start, end}` half-open ranges. */
function inWindow(config, hourUtc) {
  const windows = Array.isArray(config?.peakWindows) ? config.peakWindows : []
  for (const window of windows) {
    const start = Number(window?.start)
    const end = Number(window?.end)
    if (!Number.isFinite(start) || !Number.isFinite(end)) continue
    if (start <= end ? hourUtc >= start && hourUtc < end : hourUtc >= start || hourUtc < end) return true
  }
  return false
}

/**
 * Local date in Asia/Shanghai as `YYYY-MM-DD`.
 * Built from parts because some Node ICU builds render `en-CA` as MM/DD/YYYY.
 */
export function shanghaiDate(atMs) {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit',
  }).formatToParts(new Date(atMs))
  const pick = type => parts.find(part => part.type === type)?.value ?? ''
  return `${pick('year')}-${pick('month')}-${pick('day')}`
}

/** Weekend off-peak billing starts at this instant (Saturday 00:00 Asia/Shanghai). */
export const WEEKEND_OFFPEAK_EFFECTIVE_AT = '2026-08-22T16:00:00Z'

/**
 * Whether `atMs` falls in a Beijing-time weekend, where the whole Saturday and
 * Sunday are billed at the off-peak rate.
 * @param {number} atMs
 * @returns {boolean}
 */
export function isWeekendAt(atMs) {
  if (!Number.isFinite(atMs) || atMs < Date.parse(WEEKEND_OFFPEAK_EFFECTIVE_AT)) return false
  // Beijing day index; 1970-01-01 was a Thursday, so `(day + 4) % 7` is 0 = Sunday.
  const day = Math.floor((atMs + 8 * 3600000) / 86400000)
  const weekday = (day + 4) % 7
  return weekday === 6 || weekday === 0
}

/**
 * Whether `atMs` falls in a peak-priced window.
 *
 * Weekends and configured Chinese public holidays are billed entirely at the
 * off-peak rate, matching the in-app cost meter; only a weekday inside a peak
 * window is charged the peak tier.
 *
 * @param {any} config - ledger `config`.
 * @param {number} atMs
 * @returns {boolean}
 */
export function isPeakAt(config, atMs) {
  if (config?.peakEnabled !== true) return false
  const since = Date.parse(String(config?.peakEffectiveAt ?? ''))
  if (Number.isFinite(since) && atMs < since) return false
  const holidays = Array.isArray(config?.peakHolidays) ? config.peakHolidays : []
  if (holidays.includes(shanghaiDate(atMs))) return false
  if (isWeekendAt(atMs)) return false
  return inWindow(config, new Date(atMs).getUTCHours())
}

/** Normalise one ledger price record into the three rates this plugin bills. */
function normalisePrice(record) {
  if (record === null || typeof record !== 'object') return null
  const cacheHit = Number(record.cacheHit)
  const cacheMiss = Number(record.cacheMiss ?? record.input)
  const output = Number(record.output)
  if (!Number.isFinite(cacheHit) || !Number.isFinite(cacheMiss) || !Number.isFinite(output)) return null
  const price = { cacheHit, cacheMiss, output }
  if (Array.isArray(record.rateHistory) && record.rateHistory.length > 0) price.rateHistory = record.rateHistory
  const peak = normalisePeak(record.peak)
  if (peak !== null) price.peak = peak
  const offPeak = normalisePeak(record.offPeak)
  if (offPeak !== null) price.offPeak = offPeak
  return price
}

/** Peak/off-peak sub-record, without recursing into another level. */
function normalisePeak(record) {
  if (record === null || typeof record !== 'object') return null
  const cacheHit = Number(record.cacheHit)
  const cacheMiss = Number(record.cacheMiss ?? record.input)
  const output = Number(record.output)
  if (!Number.isFinite(cacheHit) || !Number.isFinite(cacheMiss) || !Number.isFinite(output)) return null
  return { cacheHit, cacheMiss, output }
}

/**
 * Resolve the price record for one provider/model pair.
 * @param {any} config - ledger `config`.
 * @param {string} provider
 * @param {string} model
 * @returns {any | null} a normalised record (`{cacheHit, cacheMiss, output, rateHistory?}`).
 */
export function resolvePrice(config, provider, model) {
  const prices = config?.prices
  const models = prices?.models ?? {}
  const candidates = [model, `${provider}/${model}`, `${provider}:${model}`]
  for (const key of candidates) {
    const found = normalisePrice(models[key])
    if (found !== null) return found
  }
  const providerTable = prices?.providers?.[provider]?.models
  if (providerTable !== null && typeof providerTable === 'object') {
    const found = normalisePrice(providerTable[model])
    if (found !== null) return found
    for (const [key, value] of Object.entries(providerTable)) {
      if (key.toLowerCase().endsWith(model.toLowerCase())) {
        const alias = normalisePrice(value)
        if (alias !== null) return alias
      }
    }
  }
  const fallback = normalisePrice(prices?.default)
  return fallback
}

/**
 * The effective rates for one call: off-peak or peak, honouring `rateHistory`.
 * @param {any} price - normalised record from {@link resolvePrice}.
 * @param {any} config - ledger `config`.
 * @param {number} atMs - call start, milliseconds.
 * @returns {{cacheHit: number, cacheMiss: number, output: number, peak: boolean} | null}
 */
export function ratesAt(price, config, atMs) {
  if (price === null || price === undefined) return null
  let record = price
  const history = Array.isArray(price.rateHistory) ? price.rateHistory : []
  // The cost meter bills the period with the earliest boundary still ahead of
  // the call, so pick the smallest `before` rather than the first array entry.
  let chosen = null
  let boundary = Infinity
  for (const older of history) {
    const before = Date.parse(String(older?.before ?? ''))
    if (!Number.isFinite(before) || atMs >= before || before >= boundary) continue
    chosen = older
    boundary = before
  }
  if (chosen !== null) record = { ...price, ...chosen }
  const peak = isPeakAt(config, atMs)
  const tier = peak ? normalisePeak(record.peak) : normalisePeak(record.offPeak)
  const rates = tier ?? record
  return {
    cacheHit: Number(rates.cacheHit) || 0,
    cacheMiss: Number(rates.cacheMiss) || 0,
    output: Number(rates.output) || 0,
    peak,
  }
}

/**
 * USD cost of one assistant call.
 * @param {{input: number, output: number, cacheRead: number, cacheWrite: number}} tokens
 * @param {{cacheHit: number, cacheMiss: number, output: number} | null} rates
 * @returns {number}
 */
export function costOfUsage(tokens, rates) {
  if (rates === null || rates === undefined) return 0
  const miss = (Number(tokens.input) || 0) * rates.cacheMiss
  const hit = ((Number(tokens.cacheRead) || 0) + (Number(tokens.cacheWrite) || 0)) * rates.cacheHit
  const out = (Number(tokens.output) || 0) * rates.output
  return (miss + hit + out) / 1e6
}
