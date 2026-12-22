import {
  buildBlankDocx,
  parseDocx,
  saveDocx,
  type Run,
  type SaveBlock,
} from '@genoffice/docx-engine'

// Template content stays inert. Only semantic text and the formatting below
// enter the document. Do not attach nodes, resolve links or load subresources.
export async function htmlToDocx(bytes: ArrayBuffer) {
  if (bytes.byteLength > 8 * 1024 * 1024) throw new Error('HTML exceeds 8 MiB.')
  const template = document.createElement('template')
  template.innerHTML = new TextDecoder().decode(bytes)
  const blocks: SaveBlock[] = []
  let runs: Run[] = []
  let level = 0
  function flush() {
    if (runs.some((r) => r.text.trim()))
      blocks.push({
        kind: 'generated',
        block: level ? { type: 'heading', level, runs } : { type: 'paragraph', runs },
      })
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
    if (/^(SCRIPT|STYLE|HEAD|TITLE|TEMPLATE|IFRAME|OBJECT|EMBED|NOSCRIPT|SVG|MATH)$/i.test(tag))
      return
    const block = /^(P|DIV|H[1-6]|SECTION|ARTICLE|LI|BLOCKQUOTE|PRE|TR|BR|HR)$/.test(tag)
    if (block) flush()
    const saved = level
    if (/^H[1-6]$/.test(tag)) level = Number(tag[1])
    const next = { ...format }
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
