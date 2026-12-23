import { convertLegacyDocToDocx } from '@genoffice/doc2docx'
import { convertOdtToDocx } from '@genoffice/odf2ooxml'

async function convert(name: string, bytes: Uint8Array) {
  if (/\.doc$/i.test(name)) return (await convertLegacyDocToDocx(bytes)).docx
  if (/\.ott$/i.test(name) || /\.odt$/i.test(name)) return (await convertOdtToDocx(bytes)).docx
  const [{ init }, { default: url }, { convertPdfToDocx }] = await Promise.all([
    import('@embedpdf/pdfium'),
    import('@embedpdf/pdfium/pdfium.wasm?url'),
    import('@genoffice/pdf2docx'),
  ])
  const response = await fetch(url)
  if (!response.ok) throw new Error('PDF engine unavailable.')
  const wrapped = (await init({ wasmBinary: await response.arrayBuffer() })) as unknown as {
    pdfium?: unknown
  }
  const pdfium = (wrapped.pdfium ?? wrapped) as import('@genoffice/pdf2docx').PdfiumModule & {
    _PDFiumExt_Init(): void
  }
  pdfium._PDFiumExt_Init()
  return (await convertPdfToDocx(bytes, { pdfium, maxPages: 200 })).docx
}

self.onmessage = ({ data }: MessageEvent<{ name: string; bytes: ArrayBuffer }>) => {
  void convert(data.name, new Uint8Array(data.bytes))
    .then((bytes) => self.postMessage(bytes))
    .catch((error) => self.postMessage(String(error)))
}
