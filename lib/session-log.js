/**
 * Reading a DSH session log (`session.v4.jsonl.zstd`).
 *
 * The file is a plain concatenation of independent zstd frames, each holding
 * some JSONL events. `fzstd` (vendored, MIT) decodes the whole concatenation in
 * one call; the frame scanner is kept as a fallback for a truncated tail, where
 * a single trailing frame is incomplete and the whole-buffer decode throws.
 *
 * @module dsh-data-export/session-log
 */

import { readFileSync, readdirSync, statSync } from 'node:fs'
import { join } from 'node:path'
import * as zlib from 'node:zlib'
import { decompress } from './fzstd.mjs'

/** Zstandard frame magic, little endian. */
const ZSTD_MAGIC = 0xfd2fb528
/** Session log file name inside one session directory. */
export const SESSION_FILE = 'session.v4.jsonl.zstd'
/** Per-file cache; keyed by absolute path, invalidated by size+mtime. */
const cache = new Map()
/** Largest log we are willing to decode into one string (defensive cap). */
const MAX_PLAIN_BYTES = 512 * 1024 * 1024

/**
 * Enumerate the frame boundaries of a concatenated zstd buffer.
 * Stops at the first structurally invalid frame, which is how a partially
 * written tail is reported.
 * @param {Buffer} buffer
 * @returns {{start: number, end: number}[]}
 */
export function scanZstdFrames(buffer) {
  const frames = []
  let offset = 0
  while (offset < buffer.length) {
    const start = offset
    if (buffer.length - offset < 4) return frames
    if (buffer.readUInt32LE(offset) !== ZSTD_MAGIC) return frames
    offset += 4
    if (offset === buffer.length) return frames
    const descriptor = buffer.readUInt8(offset)
    offset += 1
    if ((descriptor & 24) !== 0) return frames
    const contentSizeFlag = descriptor >>> 6
    const singleSegment = (descriptor & 32) !== 0
    const checksum = (descriptor & 4) !== 0
    const dictionaryFlag = descriptor & 3
    const dictionaryBytes = dictionaryFlag === 3 ? 4 : dictionaryFlag
    const contentSizeBytes = contentSizeFlag === 0 ? (singleSegment ? 1 : 0) : 1 << contentSizeFlag
    const remainingHeaderBytes = (singleSegment ? 0 : 1) + dictionaryBytes + contentSizeBytes
    if (buffer.length - offset < remainingHeaderBytes) return frames
    offset += remainingHeaderBytes
    for (;;) {
      if (buffer.length - offset < 3) return frames
      const blockHeader = buffer.readUIntLE(offset, 3)
      offset += 3
      const lastBlock = (blockHeader & 1) !== 0
      const blockType = (blockHeader >>> 1) & 3
      const blockSize = blockHeader >>> 3
      if (blockType === 3) return frames
      const payloadBytes = blockType === 1 ? 1 : blockSize
      if (buffer.length - offset < payloadBytes) return frames
      offset += payloadBytes
      if (lastBlock) break
    }
    if (checksum) {
      if (buffer.length - offset < 4) return frames
      offset += 4
    }
    frames.push({ start, end: offset })
  }
  return frames
}

/** Decode every complete frame, ignoring an incomplete trailing one. */
function decodeFrames(buffer) {
  const frames = scanZstdFrames(buffer)
  const parts = []
  let total = 0
  for (const frame of frames) {
    const plain = decompress(buffer.subarray(frame.start, frame.end))
    total += plain.length
    if (total > MAX_PLAIN_BYTES) throw new RangeError('session log is too large to decode')
    parts.push(Buffer.from(plain))
  }
  return Buffer.concat(parts)
}

/**
 * Decode a whole session log file into bytes.
 *
 * Node 22.15+/24 exposes `zlib.zstdDecompressSync`, which decodes one zstd
 * frame per call but is roughly ten times faster than the pure-JS decoder. A
 * session log is many frames concatenated, so split on the frame magic and
 * decode each frame natively; any surprise (older Node, a false magic inside
 * compressed bytes) falls back to the whole-buffer pure-JS path.
 */
export function decodeFileBuffer(buffer) {
  const native = decodeNativeFrames(buffer)
  if (native !== null) return native
  try {
    return Buffer.from(decompress(buffer))
  } catch {
    return decodeFrames(buffer)
  }
}

const ZSTD_MAGIC_BYTES = Buffer.from([0x28, 0xb5, 0x2f, 0xfd])

/** Decode every frame with `node:zlib`'s zstd support, or `null` when unusable. */
function decodeNativeFrames(buffer) {
  const decode = zlib.zstdDecompressSync
  if (typeof decode !== 'function') return null
  const offsets = []
  let index = buffer.indexOf(ZSTD_MAGIC_BYTES, 0)
  while (index >= 0) {
    offsets.push(index)
    index = buffer.indexOf(ZSTD_MAGIC_BYTES, index + 4)
  }
  if (offsets.length === 0) return null
  const parts = []
  for (let position = 0; position < offsets.length; position += 1) {
    const end = position + 1 < offsets.length ? offsets[position + 1] : buffer.length
    try {
      parts.push(decode(buffer.subarray(offsets[position], end)))
    } catch {
      return null
    }
  }
  return Buffer.concat(parts)
}

/** Parse JSONL text into records, skipping a torn last line. */
export function parseRecords(text) {
  const records = []
  for (const line of text.split('\n')) {
    if (line.length === 0) continue
    try {
      records.push(JSON.parse(line))
    } catch {
      break
    }
  }
  return records
}

/**
 * Read one session log with a size+mtime cache.
 * @param {string} file - absolute path of `session.v4.jsonl.zstd`.
 * @returns {any[]} the event records.
 */
export function readSessionRecords(file) {
  const info = statSync(file)
  const stamp = `${info.size}:${info.mtimeMs}`
  const hit = cache.get(file)
  if (hit !== undefined && hit.stamp === stamp) return hit.records
  const records = parseRecords(decodeFileBuffer(readFileSync(file)).toString('utf8'))
  cache.set(file, { stamp, records })
  return records
}

/**
 * Read the session header (first frame) only, which is enough for the index.
 * @param {string} file - absolute path of the session log.
 * @returns {{id: string, cwd: string, createdAt: number} | null}
 */
export function readSessionHeader(file) {
  try {
    const buffer = readFileSync(file)
    const frames = scanZstdFrames(buffer)
    const first = frames.length > 0 ? frames[0] : { start: 0, end: buffer.length }
    const text = Buffer.from(decompress(buffer.subarray(first.start, first.end))).toString('utf8')
    const header = parseRecords(text)[0]
    if (header === undefined || header.type !== 'session') return null
    return { id: String(header.id ?? ''), cwd: String(header.cwd ?? ''), createdAt: Number(header.createdAt ?? 0) }
  } catch {
    return null
  }
}

/**
 * List session log files under one workspace directory.
 * @param {string} workspaceDir
 * @returns {{id: string, file: string, size: number, mtimeMs: number}[]}
 */
export function listSessionFiles(workspaceDir) {
  const files = []
  for (const entry of readdirSync(workspaceDir, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue
    const file = join(workspaceDir, entry.name, SESSION_FILE)
    let info
    try {
      info = statSync(file)
    } catch {
      continue
    }
    files.push({ id: entry.name, file, size: info.size, mtimeMs: info.mtimeMs })
  }
  return files
}
