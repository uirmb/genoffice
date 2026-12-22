import {
  readVsdx,
  type VisioPage,
  type VisioTextStyle,
  type VisioBox,
  type VisioConnector,
  type VisioPoint,
} from '@genoffice/vsdx-reader'
import { PDFDocument } from 'pdf-lib'

// Visio path coordinates already include the shape transform. Draw onto an
// isolated canvas, never interpreting embedded XML or hyperlinks as web content.
function drawText(
  ctx: CanvasRenderingContext2D,
  text: string,
  style: VisioTextStyle,
  box: VisioBox,
  rotation = 0,
) {
  if (!text) return
  ctx.save()
  ctx.translate(box.x + box.width / 2, box.y + box.height / 2)
  ctx.rotate((rotation * Math.PI) / 180)
  ctx.font = [
    style.italic ? 'italic' : '',
    style.bold ? 'bold' : '',
    style.size + 'px',
    'sans-serif',
  ]
    .join(' ')
    .trim()
  ctx.fillStyle = style.color
  ctx.textAlign = style.align === 'justify' ? 'left' : style.align
  ctx.textBaseline = 'middle'
  const lines = text.split(/\r?\n/)
  const height = style.size * 1.2
  const x =
    ctx.textAlign === 'center' ? 0 : ctx.textAlign === 'right' ? box.width / 2 : -box.width / 2
  const y =
    style.vertical === 'middle'
      ? (-lines.length * height) / 2
      : style.vertical === 'top'
        ? -box.height / 2
        : box.height / 2 - lines.length * height
  lines.forEach((line, i) => ctx.fillText(line, x, y + height * (i + 0.5), Math.max(1, box.width)))
  ctx.restore()
}

function drawConnector(ctx: CanvasRenderingContext2D, item: VisioConnector) {
  const points = item.points.length >= 2 ? item.points : [item.begin, item.end]
  ctx.beginPath()
  points.forEach((point, i) => (i ? ctx.lineTo(point.x, point.y) : ctx.moveTo(point.x, point.y)))
  if (item.line.color && item.line.dash !== 'none') {
    ctx.stroke()
    const arrow = (from: VisioPoint, to: VisioPoint) => {
      ctx.save()
      ctx.translate(to.x, to.y)
      ctx.rotate(Math.atan2(to.y - from.y, to.x - from.x))
      ctx.fillStyle = ctx.strokeStyle
      const size = Math.max(6, 3 * ctx.lineWidth)
      ctx.beginPath()
      ctx.moveTo(0, 0)
      ctx.lineTo(-size, -size / 2)
      ctx.lineTo(-size, size / 2)
      ctx.fill()
      ctx.restore()
    }
    if (item.beginArrow) arrow(points[1]!, points[0]!)
    if (item.endArrow) arrow(points.at(-2)!, points.at(-1)!)
  }
  drawText(ctx, item.text, item.textStyle, {
    x: (item.begin.x + item.end.x) / 2 - 80,
    y: (item.begin.y + item.end.y) / 2 - 15,
    width: 160,
    height: 30,
  })
}

async function drawPage(ctx: CanvasRenderingContext2D, page: VisioPage) {
  for (const item of [...page.shapes, ...page.connectors].sort(
    (a, b) => (a.order ?? 0) - (b.order ?? 0),
  )) {
    if (!item.visible) continue
    const line = item.line
    ctx.lineWidth = Math.max(0.5, line.weight)
    ctx.strokeStyle = line.color ?? 'transparent'
    ctx.setLineDash(
      line.dash === 'dash'
        ? [6, 4]
        : line.dash === 'dot'
          ? [2, 3]
          : line.dash === 'dashDot'
            ? [6, 3, 2, 3]
            : [],
    )
    if ('points' in item) {
      drawConnector(ctx, item)
      continue
    }
    ctx.fillStyle = item.fill.color ?? 'transparent'
    for (const path of item.paths) {
      ctx.beginPath()
      for (const seg of path.segments) {
        switch (seg[0]) {
          case 'M':
            ctx.moveTo(seg[1], seg[2])
            break
          case 'L':
            ctx.lineTo(seg[1], seg[2])
            break
          case 'C':
            ctx.bezierCurveTo(seg[1]!, seg[2]!, seg[3]!, seg[4]!, seg[5]!, seg[6]!)
            break
          case 'Z':
            ctx.closePath()
        }
      }
      if (path.filled) {
        ctx.globalAlpha = item.fill.opacity ?? 1
        ctx.fill()
        ctx.globalAlpha = 1
      }
      if (path.stroked && line.dash !== 'none') ctx.stroke()
    }
    const picture = item.image
    if (picture && /^image\/(png|jpeg|webp|gif)$/i.test(picture.mime)) {
      const bitmap = await createImageBitmap(
        new Blob([new Uint8Array(picture.bytes)], { type: picture.mime }),
      ).catch(() => null)
      if (bitmap) {
        const { x, y, width, height } = item.box
        ctx.drawImage(bitmap, x, y, width, height)
        bitmap.close()
      }
    }
    drawText(ctx, item.text, item.textStyle, item.textBox, item.textRotation ?? item.rotation)
  }
}

// Only the viewer gets this temporary presentation. The host keeps the VSDX.
export async function visioPreview(bytes: ArrayBuffer) {
  const { pages, warnings } = await readVsdx(new Uint8Array(bytes), { limits: { maxPages: 50 } })
  if (!pages.length || warnings.some((w) => w.code === 'pages-truncated'))
    throw new Error('Visio preview requires 1–50 pages.')
  const pdf = await PDFDocument.create()
  const canvas = document.createElement('canvas')
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('Canvas unavailable.')
  for (const page of pages) {
    const { width, height } = page
    if (!(width > 0 && height > 0 && Number.isFinite(width + height)))
      throw new Error('Invalid page size.')
    const scale = Math.min(
      2,
      3000 / Math.max(width, height),
      Math.sqrt(48e6 / pages.length / (width * height)),
    )
    canvas.width = Math.max(1, Math.ceil(width * scale))
    canvas.height = Math.max(1, Math.ceil(height * scale))
    ctx.fillStyle = 'white'
    ctx.fillRect(0, 0, canvas.width, canvas.height)
    ctx.scale(scale, scale)
    const background = pages.find((p) => p.id === page.backgroundPageId)
    if (background) await drawPage(ctx, background)
    await drawPage(ctx, page)
    const blob = await new Promise<Blob | null>((done) => canvas.toBlob(done, 'image/png'))
    if (!blob) throw new Error('Cannot render Visio page.')
    const img = await pdf.embedPng(await blob.arrayBuffer())
    const target = pdf.addPage([width * 0.75, height * 0.75])
    target.drawImage(img, { x: 0, y: 0, ...target.getSize() })
    await img.embed()
  }
  return new Uint8Array(await pdf.save()).buffer
}
