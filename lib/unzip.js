/**
 * Minimal ZIP reader for restored session bundles.
 *
 * Only the two methods `zipSync` writes are supported (stored and deflate),
 * which is also what every mainstream archiver produces for small text files.
 *
 * @module dsh-data-export/unzip
 */

import { inflateRawSync } from 'node:zlib'

const EOCD = 0x06054b50
const CENTRAL = 0x02014b50

function findEndOfCentralDirectory(buffer) {
  const floor = Math.max(0, buffer.length - 0x10000 - 22)
  for (let offset = buffer.length - 22; offset >= floor; offset -= 1) {
    if (buffer.readUInt32LE(offset) === EOCD) return offset
  }
  return -1
}

/**
 * Read every file of a ZIP archive.
 * @param {Buffer} buffer
 * @returns {Map<string, Buffer>} entry name → contents
 */
export function unzipSync(buffer) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 22) throw new Error('not a zip archive')
  const end = findEndOfCentralDirectory(buffer)
  if (end < 0) throw new Error('zip end record not found')
  const count = buffer.readUInt16LE(end + 10)
  let cursor = buffer.readUInt32LE(end + 16)
  if (cursor === 0xffffffff) throw new Error('zip64 archives are not supported')
  const files = new Map()
  for (let index = 0; index < count; index += 1) {
    if (cursor + 46 > buffer.length || buffer.readUInt32LE(cursor) !== CENTRAL) {
      throw new Error('corrupt central directory')
    }
    const method = buffer.readUInt16LE(cursor + 10)
    const compressedSize = buffer.readUInt32LE(cursor + 20)
    const nameLength = buffer.readUInt16LE(cursor + 28)
    const extraLength = buffer.readUInt16LE(cursor + 30)
    const commentLength = buffer.readUInt16LE(cursor + 32)
    const localOffset = buffer.readUInt32LE(cursor + 42)
    const name = buffer.subarray(cursor + 46, cursor + 46 + nameLength).toString('utf8')
    cursor += 46 + nameLength + extraLength + commentLength

    if (localOffset + 30 > buffer.length) throw new Error('corrupt local header')
    const localNameLength = buffer.readUInt16LE(localOffset + 26)
    const localExtraLength = buffer.readUInt16LE(localOffset + 28)
    const dataStart = localOffset + 30 + localNameLength + localExtraLength
    const body = buffer.subarray(dataStart, dataStart + compressedSize)
    if (method === 0) files.set(name, Buffer.from(body))
    else if (method === 8) files.set(name, inflateRawSync(body))
    else throw new Error(`unsupported zip compression method ${method}`)
  }
  return files
}
