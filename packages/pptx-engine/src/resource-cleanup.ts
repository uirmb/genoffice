import type { PackageArchive } from './zip'
import { encodeUtf8 } from './bytes'

const PART_NAME_ATTRIBUTE = /\bPartName\s*=\s*(["'])(.*?)\1/
const OVERRIDE_TAG = /<Override\b[^>]*\/\s*>/g

function safeDecodeURIComponent(value: string): string {
  try {
    return decodeURIComponent(value)
  } catch {
    return value
  }
}

/**
 * Remove dangling or duplicate `<Override PartName="..."/>` entries from
 * `[Content_Types].xml` before writing the package.
 *
 * Some third-party generators (e.g., multi-slide `pptxgenjs` exports) declare
 * overrides for parts never written into the ZIP (such as `slideMaster2.xml`).
 * PowerPoint rejects dangling OPC overrides with a repair prompt, so pruning
 * them on save keeps round-tripped decks valid while leaving clean decks
 * byte-identical.
 */
export function pruneDanglingContentTypeOverrides(archive: PackageArchive): number {
  const ctPath = '[Content_Types].xml'
  const xml = archive.readText(ctPath)
  if (!xml) return 0

  const existingEntries = new Set<string>()
  for (const entryPath of archive.entries.keys()) {
    const normalized = entryPath.replace(/^\/+/, '')
    existingEntries.add(normalized.toLowerCase())
    existingEntries.add(safeDecodeURIComponent(normalized).toLowerCase())
  }

  const seen = new Set<string>()
  let removed = 0
  const next = xml.replace(OVERRIDE_TAG, (tag) => {
    const rawPartName = PART_NAME_ATTRIBUTE.exec(tag)?.[2]
    if (!rawPartName) return tag
    const partName = rawPartName.replace(/^\/+/, '')
    const rawLower = partName.toLowerCase()
    const decodedLower = safeDecodeURIComponent(partName).toLowerCase()
    const exists = existingEntries.has(rawLower) || existingEntries.has(decodedLower)
    if (!exists || seen.has(decodedLower)) {
      removed++
      return ''
    }
    seen.add(decodedLower)
    return tag
  })

  if (removed > 0) {
    archive.entries.set(ctPath, encodeUtf8(next))
  }
  return removed
}
