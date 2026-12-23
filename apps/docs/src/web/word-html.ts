import type { TableCell, TableModel, TableParagraph } from '@genoffice/docx-engine'

// Look only at the header. A generic HTML response (e.g. a login page) is not
// a Word document, even if the server gave it a .doc filename.
export function wordHtmlEncoding(bytes: ArrayBuffer): string | undefined {
  const head = new Uint8Array(bytes, 0, Math.min(bytes.byteLength, 4096))
  const bom =
    head[0] === 0xff && head[1] === 0xfe
      ? 'utf-16le'
      : head[0] === 0xfe && head[1] === 0xff
        ? 'utf-16be'
        : head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf
          ? 'utf-8'
          : undefined
  const header = new TextDecoder(bom).decode(head).trimStart()
  if (!/^(?:<\?xml\b[^>]*>\s*)?(?:<!doctype\s+html\b[^>]*>\s*)?<html\b/i.test(header)) return
  if (
    !/<html\b[^>]*\sxmlns:w\s*=\s*["']?urn:schemas-microsoft-com:office:word\b/i.test(header) &&
    !/<meta\b[^>]*\bcontent\s*=\s*["']?(?:Microsoft Word\b|Word\.Document\b|WPS Office\b)/i.test(
      header,
    )
  )
    return
  if (bom) return bom
  const charset = /<meta\b[^>]*\bcharset\s*=\s*["']?([\w-]+)/i.exec(header)?.[1]
  return charset && /^(?:gb2312|gbk|gb18030|big5)$/i.test(charset) ? charset : 'utf-8'
}

// Word HTML omits cells covered by a rowspan. OOXML requires a continuation
// cell in every covered row. Fall back to text for nested or oversized grids.
export function wordHtmlTable(
  table: HTMLTableElement,
  readCell: (element: HTMLTableCellElement) => TableParagraph[],
): TableModel | undefined {
  if (!table.rows.length || table.rows.length > 500 || table.querySelector('table,caption')) return
  const rows: TableCell[][] = []
  const widths: number[] = []
  const merges = new Map<number, { span: number; remaining: number }>()
  let columns = 0
  for (const row of Array.from(table.rows)) {
    const cells: TableCell[] = []
    let col = 0
    let index = 0
    while (index < row.cells.length || merges.has(col)) {
      const merge = merges.get(col)
      if (merge) {
        cells.push({ paras: [''], colSpan: merge.span, vMerge: 'continue' })
        if (--merge.remaining === 0) merges.delete(col)
        col += merge.span
        continue
      }
      const source = row.cells[index++]
      const span = source.colSpan
      if (col + span > 64 || !source.rowSpan) return
      for (let j = 1; j < span; j++) if (merges.has(col + j)) return
      if (source.rowSpan > 1) merges.set(col, { span, remaining: source.rowSpan - 1 })
      const richParas = readCell(source)
      if (span === 1 && /^\d{1,5}$/.test(source.width)) {
        // External images are omitted. Keep the grid but give an otherwise
        // empty picture-only column's space back to the text columns.
        const imageOnly =
          source.rowSpan === table.rows.length && !richParas.length && source.querySelector('img')
        widths[col] = imageOnly ? Math.min(24, Number(source.width)) : Number(source.width)
      }
      const rgb = /^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/.exec(source.style.backgroundColor)
      cells.push({
        colSpan: span,
        ...(rgb
          ? {
              fill: rgb
                .slice(1)
                .map((value) => Number(value).toString(16).padStart(2, '0'))
                .join('')
                .toUpperCase(),
            }
          : {}),
        ...(source.rowSpan > 1 ? { vMerge: 'restart' } : {}),
        paras: richParas.map((p) => p.runs.map((run) => run.text).join('')),
        richParas,
      })
      col += span
    }
    columns = Math.max(columns, col)
    if (cells.length) rows.push(cells)
  }
  if (
    !columns ||
    merges.size ||
    !rows.some((row) => row.some((c) => c.paras.some((text) => text.trim())))
  )
    return
  const model: TableModel = { rows, widthPct: 100 }
  if (widths.length === columns && [...widths].every((n) => n > 0)) {
    const total = widths.reduce((a, b) => a + b, 0)
    model.colWidthsPct = widths.map((width) => (100 * width) / total)
  }
  if (table.getAttribute('border') === '0') {
    const none = { style: 'none' }
    model.borders = {
      top: none,
      bottom: none,
      left: none,
      right: none,
      insideH: none,
      insideV: none,
    }
  }
  return model
}
