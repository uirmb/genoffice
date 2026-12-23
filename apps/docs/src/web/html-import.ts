import {
  buildBlankDocx,
  generateTableModelXml,
  parseDocx,
  saveDocx,
  type Run,
  type SaveBlock,
  type TableParagraph,
} from '@genoffice/docx-engine'
import { wordHtmlTable } from './word-html'

// Template content stays inert. Only semantic text and the formatting below
// enter the document. Do not attach nodes, resolve links or load subresources.
export async function htmlToDocx(bytes: ArrayBuffer, wordEncoding?: string) {
  if (bytes.byteLength > 8 * 1024 * 1024) throw new Error('HTML exceeds 8 MiB.')
  const template = document.createElement('template')
  template.innerHTML = new TextDecoder(wordEncoding).decode(bytes)
  const blocks: SaveBlock[] = []
  let cell: TableParagraph[] | undefined
  let runs: Run[] = []
  let level = 0
  function flush() {
    if (runs.some((r) => r.text.trim())) {
      if (cell) cell.push({ runs })
      else
        blocks.push({
          kind: 'generated',
          block: level ? { type: 'heading', level, runs } : { type: 'paragraph', runs },
        })
    }
    runs = []
  }
  function visit(node: Node, format: Omit<Run, 'text'>, pre = false) {
    if (node.nodeType === Node.TEXT_NODE) {
      // Remove control codes forbidden in XML 1.0, keeping tabs and line breaks.
      // eslint-disable-next-line no-control-regex
      const text = (node.textContent ?? '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      if (text) runs.push({ ...format, text: pre ? text : text.replace(/[ \t\r\n]+/g, ' ') })
      return
    }
    const tag = node.nodeName
    if (/^(SCRIPT|STYLE|HEAD|TITLE|TEMPLATE|IFRAME|OBJECT|EMBED|NOSCRIPT|SVG|MATH|XML)$/i.test(tag))
      return
    if (wordEncoding && tag === 'TABLE' && !cell) {
      flush()
      const table = wordHtmlTable(node as HTMLTableElement, (element) => {
        const paragraphs: TableParagraph[] = []
        cell = paragraphs
        visit(element, format)
        flush()
        cell = undefined
        return paragraphs
      })
      if (table) {
        blocks.push({ kind: 'xml', xml: generateTableModelXml(table) })
        return
      }
    }
    const block = /^(P|DIV|H[1-6]|SECTION|ARTICLE|LI|BLOCKQUOTE|PRE|TR|BR|HR)$/.test(tag)
    if (block) flush()
    const saved = level
    if (/^H[1-6]$/.test(tag)) level = Number(tag[1])
    const next = { ...format }
    if (wordEncoding && tag === 'SPAN') {
      const size = /^(\d+(?:\.\d+)?)pt$/.exec((node as HTMLElement).style.fontSize)
      if (size && Number(size[1]) >= 6 && Number(size[1]) <= 96)
        next.sizeHalfPoints = Math.round(Number(size[1]) * 2)
    }
    if (tag === 'B' || tag === 'STRONG') next.bold = true
    if (tag === 'I' || tag === 'EM') next.italic = true
    if (tag === 'U') next.underline = true
    if (tag === 'S' || tag === 'DEL') next.strike = true
    if (tag === 'LI') runs.push({ text: '• ' })
    if ((tag === 'TD' || tag === 'TH') && runs.length) runs.push({ text: '\t' })
    if (tag === 'TH') next.bold = true
    if (tag === 'A') {
      const href = (node as Element).getAttribute('href')
      if (href && /^https?:\/\//i.test(href)) next.link = { href }
    }
    node.childNodes.forEach((child) => visit(child, next, pre || tag === 'PRE'))
    if (block) flush()
    level = saved
  }
  visit(template.content, {})
  flush()
  if (!blocks.length) throw new Error('No readable HTML text.')
  return saveDocx(await parseDocx(await buildBlankDocx()), blocks)
}
