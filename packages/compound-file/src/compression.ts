import pako from 'pako'

// Legacy metafiles and embedded Metro XML can be much larger than their
// compressed streams. Stop on output chunks before allocating the final copy.
function unpack(bytes: Uint8Array, raw: boolean): Uint8Array {
  const stream = new pako.Inflate({ raw })
  const parts: Uint8Array[] = []
  let total = 0
  stream.onData = (chunk) => {
    if (typeof chunk === 'string') throw new Error('Expected a binary stream')
    total += chunk.length
    if (total > 64 * 1024 * 1024) throw new Error('Office stream exceeds 64 MiB')
    parts.push(chunk instanceof Uint8Array ? chunk : new Uint8Array(chunk))
  }
  if (!stream.push(bytes, true) || stream.err) throw new Error('Invalid Office stream')
  const out = new Uint8Array(total)
  let offset = 0
  for (const part of parts) {
    out.set(part, offset)
    offset += part.length
  }
  return out
}
export const inflateSync = (bytes: Uint8Array) => unpack(bytes, false)
export const inflateRawSync = (bytes: Uint8Array) => unpack(bytes, true)
