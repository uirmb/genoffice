import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { CSSProperties, ReactElement, RefObject } from 'react'
import { createI18n, htmlLang, normalizeLang, type Lang, type Params } from '@genoffice/i18n'
import { GlobalWorkerOptions, TextLayer, getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { PDFDocumentLoadingTask, PDFDocumentProxy, RenderTask } from 'pdfjs-dist'
import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url'
import type {
  OfficeDocumentKind,
  OfficeFile,
  OfficeFileDescriptor,
  OfficeHostApi,
} from '@genoffice/office-host-api'
import { OFFICE_PROTOCOL_VERSION } from '@genoffice/office-protocol'
import type { EditorIframeBridge, WebRuntimeMode } from '@genoffice/web-runtime'
import { OutlinePanel } from '../renderer/OutlinePanel'
import type { OutlineNode } from '../renderer/OutlinePanel'
import { strings } from '../renderer/i18n/strings'
import { buildSearchIndex, searchInIndex } from '../renderer/search'
import type { SearchIndex, SearchMatch } from '../renderer/search'
import { isPdfOfficeFile, PDF_WEB_ACCEPT } from './viewer-policy'

GlobalWorkerOptions.workerSrc = workerUrl

const translate = createI18n(strings)

const ASSET_BASE = new URL('pdfjs/', document.baseURI).href
const DOC_OPTS = {
  cMapUrl: `${ASSET_BASE}cmaps/`,
  cMapPacked: true,
  standardFontDataUrl: `${ASSET_BASE}standard_fonts/`,
  wasmUrl: `${ASSET_BASE}wasm/`,
}
const ZOOM_STEPS = [0.5, 0.67, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4]

interface PageMetric {
  width: number
  height: number
}

interface PreparedPdf {
  file: OfficeFile
  loadingTask: PDFDocumentLoadingTask
  doc: PDFDocumentProxy
  pageMetrics: PageMetric[]
  outline: OutlineNode[]
}

interface RawLinkAnnotation {
  subtype?: string
  rect?: number[]
  url?: string
  unsafeUrl?: string
  dest?: unknown
}

interface PdfWebAppProps {
  host: OfficeHostApi
  bridge: EditorIframeBridge | null
  runtimeMode: WebRuntimeMode
}

interface ViewportTransform {
  transform: number[]
}

function descriptorWithBytes(descriptor: OfficeFileDescriptor, source: OfficeFile): OfficeFile {
  return {
    ...source,
    ...descriptor,
    bytes: source.bytes,
    transport: 'buffer',
  }
}

function clampScale(scale: number): number {
  return Math.min(4, Math.max(0.25, scale))
}

function transformPoint(transform: number[], x: number, y: number): [number, number] {
  const [a = 1, b = 0, c = 0, d = 1, e = 0, f = 0] = transform
  return [a * x + c * y + e, b * x + d * y + f]
}

function viewportRect(
  viewport: ViewportTransform,
  rect: number[],
): { left: number; top: number; width: number; height: number } | null {
  if (rect.length < 4) return null
  const [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = rect
  const first = transformPoint(viewport.transform, x1, y1)
  const second = transformPoint(viewport.transform, x2, y2)
  const left = Math.min(first[0], second[0])
  const top = Math.min(first[1], second[1])
  return {
    left,
    top,
    width: Math.abs(second[0] - first[0]),
    height: Math.abs(second[1] - first[1]),
  }
}

function useVisibleSet(
  rootRef: RefObject<HTMLElement | null>,
  count: number,
  rootMargin: string,
): {
  visible: Set<number>
  setItemRef: (index: number) => (element: HTMLElement | null) => void
} {
  const [visible, setVisible] = useState<Set<number>>(new Set())
  const itemRefs = useRef<(HTMLElement | null)[]>([])

  useEffect(() => {
    const root = rootRef.current
    if (!root || count === 0) return
    const observer = new IntersectionObserver(
      (entries) => {
        setVisible((previous) => {
          const next = new Set(previous)
          for (const entry of entries) {
            const index = Number((entry.target as HTMLElement).dataset.index)
            if (entry.isIntersecting) next.add(index)
            else next.delete(index)
          }
          return next
        })
      },
      { root, rootMargin },
    )
    for (const element of itemRefs.current) if (element) observer.observe(element)
    return () => observer.disconnect()
  }, [count, rootMargin, rootRef])

  return {
    visible,
    setItemRef: (index) => (element) => {
      itemRefs.current[index] = element
    },
  }
}

function PdfPage({
  doc,
  pageNo,
  scale,
  visible,
  onGoToDest,
}: {
  doc: PDFDocumentProxy
  pageNo: number
  scale: number
  visible: boolean
  onGoToDest: (dest: unknown) => void
}): ReactElement {
  const holderRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const holder = holderRef.current
    if (!holder || !visible) return
    let cancelled = false
    let renderTask: RenderTask | null = null

    void (async () => {
      const page = await doc.getPage(pageNo)
      if (cancelled) return
      const viewport = page.getViewport({ scale })
      const dpr = Math.min(window.devicePixelRatio || 1, 2)
      const canvas = document.createElement('canvas')
      canvas.width = Math.max(1, Math.floor(viewport.width * dpr))
      canvas.height = Math.max(1, Math.floor(viewport.height * dpr))
      canvas.style.width = `${Math.floor(viewport.width)}px`
      canvas.style.height = `${Math.floor(viewport.height)}px`

      renderTask = page.render({
        canvas,
        viewport,
        transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
      })
      try {
        await renderTask.promise
      } catch {
        return
      }
      if (cancelled) return

      const textLayerElement = document.createElement('div')
      textLayerElement.className = 'textLayer'
      const linkLayerElement = document.createElement('div')
      linkLayerElement.className = 'pdf-web-link-layer'
      holder.replaceChildren(canvas, textLayerElement, linkLayerElement)

      const textLayer = new TextLayer({
        textContentSource: page.streamTextContent(),
        container: textLayerElement,
        viewport,
      })
      try {
        await textLayer.render()
      } catch {
        // The page may have left the viewport while the text layer was rendering.
      }
      if (cancelled) return

      const annotations = (await page.getAnnotations({
        intent: 'display',
      })) as RawLinkAnnotation[]
      if (cancelled) return
      for (const annotation of annotations) {
        if (annotation.subtype !== 'Link' || !annotation.rect) continue
        const url = annotation.url || annotation.unsafeUrl
        if (!url && annotation.dest == null) continue
        const box = viewportRect(viewport, annotation.rect)
        if (!box) continue

        const anchor = document.createElement('a')
        anchor.className = 'pdf-web-link'
        anchor.style.left = `${box.left}px`
        anchor.style.top = `${box.top}px`
        anchor.style.width = `${box.width}px`
        anchor.style.height = `${box.height}px`
        if (url) {
          anchor.href = url
          anchor.target = '_blank'
          anchor.rel = 'noreferrer'
          anchor.title = url
        } else {
          anchor.href = '#'
          anchor.addEventListener('click', (event) => {
            event.preventDefault()
            onGoToDest(annotation.dest)
          })
        }
        linkLayerElement.append(anchor)
      }
    })()

    return () => {
      cancelled = true
      renderTask?.cancel()
      holder.replaceChildren()
    }
  }, [doc, onGoToDest, pageNo, scale, visible])

  return <div ref={holderRef} className="pdf-web-page-content" />
}

function PdfThumbnail({
  doc,
  pageNo,
  visible,
}: {
  doc: PDFDocumentProxy
  pageNo: number
  visible: boolean
}): ReactElement {
  const canvasRef = useRef<HTMLCanvasElement>(null)

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas || !visible) return
    let cancelled = false
    let renderTask: RenderTask | null = null

    void (async () => {
      const page = await doc.getPage(pageNo)
      if (cancelled) return
      const base = page.getViewport({ scale: 1 })
      const scale = Math.min(1, 112 / base.width)
      const viewport = page.getViewport({ scale })
      const dpr = Math.min(window.devicePixelRatio || 1, 1.5)
      canvas.width = Math.max(1, Math.floor(viewport.width * dpr))
      canvas.height = Math.max(1, Math.floor(viewport.height * dpr))
      canvas.style.width = `${Math.floor(viewport.width)}px`
      canvas.style.height = `${Math.floor(viewport.height)}px`
      renderTask = page.render({
        canvas,
        viewport,
        transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
      })
      try {
        await renderTask.promise
      } catch {
        // cancelled
      }
    })()

    return () => {
      cancelled = true
      renderTask?.cancel()
    }
  }, [doc, pageNo, visible])

  return <canvas ref={canvasRef} />
}

export function PdfWebApp({ host, bridge, runtimeMode }: PdfWebAppProps): ReactElement {
  const [currentFile, setCurrentFile] = useState<OfficeFile | null>(null)
  const [language, setLanguage] = useState<Lang>('zh')
  const [pdfDocument, setPdfDocument] = useState<PDFDocumentProxy | null>(null)
  const [pageMetrics, setPageMetrics] = useState<PageMetric[]>([])
  const [outline, setOutline] = useState<OutlineNode[]>([])
  const [sidebar, setSidebar] = useState<'thumbs' | 'outline' | null>('thumbs')
  const [currentPage, setCurrentPage] = useState(1)
  const [scale, setScale] = useState(1)
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [query, setQuery] = useState('')
  const [searchMatches, setSearchMatches] = useState<SearchMatch[]>([])
  const [searchMatchIndex, setSearchMatchIndex] = useState(-1)
  const [searching, setSearching] = useState(false)
  const scrollRef = useRef<HTMLDivElement>(null)
  const thumbsRef = useRef<HTMLDivElement>(null)
  const searchIndexRef = useRef<SearchIndex | null>(null)
  const loadingTaskRef = useRef<PDFDocumentLoadingTask | null>(null)
  const prepareSequenceRef = useRef(0)

  const t = useCallback(
    (key: keyof typeof strings.zh, params?: Params) => translate(language, key, params),
    [language],
  )

  useEffect(() => {
    document.documentElement.lang = htmlLang(language)
  }, [language])

  const pageCount = pdfDocument?.numPages ?? 0
  const currentSearchPage =
    searchMatchIndex >= 0 ? (searchMatches[searchMatchIndex]?.pageIndex ?? -1) + 1 : -1
  const pages = useMemo(
    () => Array.from({ length: pageCount }, (_, index) => index + 1),
    [pageCount],
  )
  const pageVisibility = useVisibleSet(scrollRef, pageCount, '900px 0px')
  const thumbVisibility = useVisibleSet(
    thumbsRef,
    sidebar === 'thumbs' ? pageCount : 0,
    '500px 0px',
  )

  const preparePdf = useCallback(async (file: OfficeFile): Promise<PreparedPdf> => {
    const visio = /\.vsdx$/i.test(file.name)
    if (!visio && !isPdfOfficeFile(file)) throw new Error(`Unsupported file type: ${file.name}`)
    const loadingTask = getDocument({
      data: visio
        ? await (await import('./visio-preview')).visioPreview(file.bytes)
        : file.bytes.slice(0),
      ...DOC_OPTS,
    })
    try {
      const doc = await loadingTask.promise
      const metrics: PageMetric[] = []
      for (let pageNo = 1; pageNo <= doc.numPages; pageNo += 1) {
        const page = await doc.getPage(pageNo)
        const viewport = page.getViewport({ scale: 1 })
        metrics.push({ width: viewport.width, height: viewport.height })
      }
      const rawOutline = await doc.getOutline()
      return {
        file,
        loadingTask,
        doc,
        pageMetrics: metrics,
        outline: (rawOutline ?? []) as OutlineNode[],
      }
    } catch (prepareError) {
      await loadingTask.destroy()
      throw prepareError
    }
  }, [])

  const installPreparedPdf = useCallback(
    (prepared: PreparedPdf, authoritativeFile?: OfficeFileDescriptor): void => {
      const previousTask = loadingTaskRef.current
      loadingTaskRef.current = prepared.loadingTask
      const nextFile = authoritativeFile
        ? descriptorWithBytes(authoritativeFile, prepared.file)
        : prepared.file

      setPdfDocument(prepared.doc)
      setCurrentFile(nextFile)
      setPageMetrics(prepared.pageMetrics)
      setOutline(prepared.outline)
      setCurrentPage(1)
      setScale(1)
      setQuery('')
      setSearchMatches([])
      setSearchMatchIndex(-1)
      searchIndexRef.current = null
      setError(null)
      host.setDirty(false)
      host.setTitle(nextFile.name)

      if (previousTask && previousTask !== prepared.loadingTask) void previousTask.destroy()
    },
    [host],
  )

  const loadInitialFile = useCallback(
    async (file: OfficeFile): Promise<void> => {
      const sequence = ++prepareSequenceRef.current
      setLoading(true)
      setError(null)
      try {
        const prepared = await preparePdf(file)
        if (sequence !== prepareSequenceRef.current) {
          await prepared.loadingTask.destroy()
          return
        }
        installPreparedPdf(prepared)
      } catch (loadError) {
        if (sequence === prepareSequenceRef.current) {
          setError(loadError instanceof Error ? loadError.message : String(loadError))
        }
      } finally {
        if (sequence === prepareSequenceRef.current) setLoading(false)
      }
    },
    [installPreparedPdf, preparePdf],
  )

  const openPdf = useCallback(async (): Promise<void> => {
    if (loading) return
    setLoading(true)
    setError(null)
    try {
      if (host.pickDocument) {
        const selection = await host.pickDocument({
          accept: [...PDF_WEB_ACCEPT, '.vsdx'],
        })
        if (selection.status === 'cancelled') return
        if (selection.status === 'failed') throw new Error(selection.error)

        let prepared: PreparedPdf | null = null
        try {
          prepared = await preparePdf(selection.file)
          const bound = host.confirmDocumentOpened
            ? await host.confirmDocumentOpened(selection.selectionId)
            : { ok: true as const }
          if (!bound.ok) {
            throw new Error(bound.error || 'The selected PDF could not be bound as current.')
          }
          installPreparedPdf(prepared, bound.file)
          prepared = null
        } catch (openError) {
          if (prepared) await prepared.loadingTask.destroy()
          await host.releasePickedDocument?.(selection.selectionId)
          throw openError
        }
        return
      }

      const selected = await host.pickFile({
        accept: [...PDF_WEB_ACCEPT, '.vsdx'],
        multiple: false,
        mode: 'file',
      })
      const first = selected?.[0]
      if (!first) return
      const file =
        first.transport === 'buffer' && first.bytes
          ? ({
              ...first,
              bytes: first.bytes,
              transport: 'buffer',
            } as OfficeFile)
          : await host.readFile(first.id)
      const prepared = await preparePdf(file)
      installPreparedPdf(prepared)
    } catch (openError) {
      setError(openError instanceof Error ? openError.message : String(openError))
    } finally {
      setLoading(false)
    }
  }, [host, installPreparedPdf, loading, preparePdf])

  const scrollToPage = useCallback(
    (pageNo: number): void => {
      const normalized = Math.min(Math.max(pageNo, 1), pageCount || 1)
      document.getElementById(`pdf-web-page-${normalized}`)?.scrollIntoView({ block: 'start' })
      setCurrentPage(normalized)
    },
    [pageCount],
  )

  const goToDestination = useCallback(
    (dest: unknown): void => {
      if (!pdfDocument || dest == null) return
      void (async () => {
        try {
          const resolved = typeof dest === 'string' ? await pdfDocument.getDestination(dest) : dest
          if (!Array.isArray(resolved) || resolved.length === 0) return
          const ref = resolved[0]
          if (!ref || typeof ref !== 'object') return
          const pageIndex = await pdfDocument.getPageIndex(
            ref as Parameters<PDFDocumentProxy['getPageIndex']>[0],
          )
          scrollToPage(pageIndex + 1)
        } catch {
          // Invalid destinations are ignored, matching normal PDF viewer behavior.
        }
      })()
    },
    [pdfDocument, scrollToPage],
  )

  const fitWidth = useCallback((): void => {
    const container = scrollRef.current
    const metric = pageMetrics[currentPage - 1]
    if (!container || !metric) return
    setScale(clampScale((container.clientWidth - 48) / metric.width))
  }, [currentPage, pageMetrics])

  const fitPage = useCallback((): void => {
    const container = scrollRef.current
    const metric = pageMetrics[currentPage - 1]
    if (!container || !metric) return
    const widthScale = (container.clientWidth - 48) / metric.width
    const heightScale = (container.clientHeight - 32) / metric.height
    setScale(clampScale(Math.min(widthScale, heightScale)))
  }, [currentPage, pageMetrics])

  const changeZoom = useCallback((direction: -1 | 1): void => {
    setScale((current) => {
      const index = ZOOM_STEPS.findIndex((value) => value >= current - 0.001)
      const nextIndex = Math.min(
        ZOOM_STEPS.length - 1,
        Math.max(0, (index < 0 ? 4 : index) + direction),
      )
      return ZOOM_STEPS[nextIndex] ?? current
    })
  }, [])

  const runSearch = useCallback(async (): Promise<void> => {
    const normalized = query.trim()
    if (!pdfDocument || !normalized) {
      setSearchMatches([])
      setSearchMatchIndex(-1)
      return
    }
    setSearching(true)
    try {
      if (!searchIndexRef.current) searchIndexRef.current = await buildSearchIndex(pdfDocument)
      const matches = searchInIndex(searchIndexRef.current, normalized)
      setSearchMatches(matches)
      setSearchMatchIndex(matches.length ? 0 : -1)
      if (matches[0]) scrollToPage(matches[0].pageIndex + 1)
    } finally {
      setSearching(false)
    }
  }, [pdfDocument, query, scrollToPage])

  const stepSearch = useCallback(
    (direction: -1 | 1): void => {
      if (!searchMatches.length) return
      const next = (searchMatchIndex + direction + searchMatches.length) % searchMatches.length
      setSearchMatchIndex(next)
      const match = searchMatches[next]
      if (match) scrollToPage(match.pageIndex + 1)
    },
    [scrollToPage, searchMatchIndex, searchMatches],
  )

  const handleScroll = useCallback((): void => {
    const container = scrollRef.current
    if (!container) return
    const center = container.getBoundingClientRect().top + container.clientHeight / 2
    let bestPage = currentPage
    let bestDistance = Number.POSITIVE_INFINITY
    for (const element of container.querySelectorAll<HTMLElement>('[data-pdf-page]')) {
      const rect = element.getBoundingClientRect()
      const distance = Math.abs(rect.top + rect.height / 2 - center)
      if (distance < bestDistance) {
        bestDistance = distance
        bestPage = Number(element.dataset.pdfPage)
      }
    }
    if (Number.isFinite(bestPage) && bestPage !== currentPage) setCurrentPage(bestPage)
  }, [currentPage])

  useEffect(() => {
    if (!bridge) return
    const unsubscribe = bridge.subscribe((message) => {
      switch (message.type) {
        case 'office:init':
          if (message.payload.kind !== 'pdf') {
            bridge.send({
              protocol: OFFICE_PROTOCOL_VERSION,
              type: 'office:error',
              requestId: message.requestId,
              payload: {
                code: 'UNSUPPORTED_KIND',
                message: 'PDF Web only accepts PDF files.',
              },
            })
            return
          }
          if (message.payload.locale) setLanguage(normalizeLang(message.payload.locale))
          void loadInitialFile(message.payload.file)
          return
        case 'office:new':
          bridge.send({
            protocol: OFFICE_PROTOCOL_VERSION,
            type: 'office:error',
            requestId: message.requestId,
            payload: {
              code: 'READ_ONLY',
              message: 'PDF Web is viewer-only and cannot create PDFs.',
            },
          })
          return
        case 'office:set-mode':
          return
        case 'office:set-locale':
          setLanguage(normalizeLang(message.payload.locale))
          return
        case 'office:save':
          bridge.send({
            protocol: OFFICE_PROTOCOL_VERSION,
            type: 'office:save-result',
            requestId: message.requestId,
            payload: { ok: false, error: 'PDF Web is viewer-only.' },
          })
          return
        case 'office:query-state':
          bridge.send({
            protocol: OFFICE_PROTOCOL_VERSION,
            type: 'office:state-result',
            requestId: message.requestId,
            payload: {
              ready: true,
              dirty: false,
              saving: false,
              mode: 'view',
              title: currentFile?.name,
            },
          })
          return
        case 'office:request-close':
          void host.approveClose?.(message.requestId)
          return
        default:
          return
      }
    })

    bridge.send({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:ready',
      payload: { kind: 'pdf' as OfficeDocumentKind },
    })
    return unsubscribe
  }, [bridge, currentFile?.name, host, loadInitialFile])

  useEffect(() => {
    host.setDirty(false)
  }, [host])

  useEffect(
    () => () => {
      prepareSequenceRef.current += 1
      const loadingTask = loadingTaskRef.current
      loadingTaskRef.current = null
      if (loadingTask) void loadingTask.destroy()
    },
    [],
  )

  const pageStyle = useCallback(
    (pageNo: number): CSSProperties => {
      const metric = pageMetrics[pageNo - 1]
      if (!metric) return {}
      return {
        width: Math.max(1, Math.round(metric.width * scale)),
        height: Math.max(1, Math.round(metric.height * scale)),
        '--scale-factor': String(scale),
      } as CSSProperties
    },
    [pageMetrics, scale],
  )

  return (
    <div className="pdf-web-app" data-runtime-mode={runtimeMode}>
      <header className="pdf-web-toolbar">
        <div className="pdf-web-product">PDF</div>
        <button
          className="pdf-web-button primary"
          type="button"
          onClick={() => void openPdf()}
          disabled={loading}
        >
          {t('pwOpen')}
        </button>
        <div className="pdf-web-separator" />
        <button
          className="pdf-web-button compact"
          type="button"
          onClick={() => scrollToPage(currentPage - 1)}
          disabled={!pdfDocument || currentPage <= 1}
          aria-label={t('previousPage')}
        >
          ‹
        </button>
        <label className="pdf-web-page-field">
          <input
            value={pdfDocument ? currentPage : ''}
            inputMode="numeric"
            aria-label={t('currentPage')}
            onChange={(event) => {
              const value = Number(event.target.value)
              if (Number.isFinite(value) && value > 0) {
                setCurrentPage(Math.min(value, pageCount || 1))
              }
            }}
            onKeyDown={(event) => {
              if (event.key === 'Enter') scrollToPage(currentPage)
            }}
            disabled={!pdfDocument}
          />
          <span>/ {pageCount || 0}</span>
        </label>
        <button
          className="pdf-web-button compact"
          type="button"
          onClick={() => scrollToPage(currentPage + 1)}
          disabled={!pdfDocument || currentPage >= pageCount}
          aria-label={t('nextPage')}
        >
          ›
        </button>
        <div className="pdf-web-separator" />
        <button
          className="pdf-web-button compact"
          type="button"
          onClick={() => changeZoom(-1)}
          disabled={!pdfDocument}
          aria-label={t('zoomOut')}
        >
          −
        </button>
        <span className="pdf-web-zoom">{Math.round(scale * 100)}%</span>
        <button
          className="pdf-web-button compact"
          type="button"
          onClick={() => changeZoom(1)}
          disabled={!pdfDocument}
          aria-label={t('zoomIn')}
        >
          +
        </button>
        <button className="pdf-web-button" type="button" onClick={fitWidth} disabled={!pdfDocument}>
          {t('webFitWidth')}
        </button>
        <button className="pdf-web-button" type="button" onClick={fitPage} disabled={!pdfDocument}>
          {t('webFitPage')}
        </button>
        <div className="pdf-web-toolbar-spacer" />
        <form
          className="pdf-web-search"
          onSubmit={(event) => {
            event.preventDefault()
            void runSearch()
          }}
        >
          <input
            value={query}
            onChange={(event) => setQuery(event.target.value)}
            placeholder={t('searchDocument')}
            aria-label={t('searchDocument')}
            disabled={!pdfDocument}
          />
          <button type="submit" disabled={!pdfDocument || searching}>
            {t('find')}
          </button>
          <span className="pdf-web-search-count">
            {searchMatches.length && searchMatchIndex >= 0
              ? `${searchMatchIndex + 1}/${searchMatches.length}`
              : searchMatches.length === 0 && query && !searching
                ? '0'
                : ''}
          </span>
          <button
            type="button"
            onClick={() => stepSearch(-1)}
            disabled={!searchMatches.length}
            aria-label={t('previousMatch')}
          >
            ↑
          </button>
          <button
            type="button"
            onClick={() => stepSearch(1)}
            disabled={!searchMatches.length}
            aria-label={t('nextMatch')}
          >
            ↓
          </button>
        </form>
      </header>

      <div className="pdf-web-main">
        {pdfDocument && sidebar ? (
          <aside className="pdf-web-sidebar">
            <div className="pdf-web-sidebar-tabs">
              <button
                className={sidebar === 'thumbs' ? 'active' : ''}
                type="button"
                onClick={() => setSidebar('thumbs')}
              >
                {t('pageTab')}
              </button>
              <button
                className={sidebar === 'outline' ? 'active' : ''}
                type="button"
                onClick={() => setSidebar('outline')}
              >
                {t('outlineTab')}
              </button>
              <button
                type="button"
                className="close"
                onClick={() => setSidebar(null)}
                aria-label={t('closeSidebar')}
              >
                ×
              </button>
            </div>
            {sidebar === 'thumbs' ? (
              <div ref={thumbsRef} className="pdf-web-thumbs">
                {pages.map((pageNo, index) => (
                  <button
                    key={pageNo}
                    ref={
                      thumbVisibility.setItemRef(index) as (
                        element: HTMLButtonElement | null,
                      ) => void
                    }
                    data-index={index}
                    type="button"
                    className={`pdf-web-thumb${currentPage === pageNo ? ' active' : ''}`}
                    onClick={() => scrollToPage(pageNo)}
                  >
                    <span className="pdf-web-thumb-canvas">
                      <PdfThumbnail
                        doc={pdfDocument}
                        pageNo={pageNo}
                        visible={thumbVisibility.visible.has(index)}
                      />
                    </span>
                    <span>{pageNo}</span>
                  </button>
                ))}
              </div>
            ) : (
              <div className="pdf-web-outline">
                {outline.length ? (
                  <OutlinePanel outline={outline} onGoToDest={goToDestination} />
                ) : (
                  <div className="pdf-web-empty-side">{t('noOutline')}</div>
                )}
              </div>
            )}
          </aside>
        ) : null}

        {pdfDocument && !sidebar ? (
          <button
            className="pdf-web-sidebar-open"
            type="button"
            onClick={() => setSidebar('thumbs')}
          >
            {t('pageTab')}
          </button>
        ) : null}

        <main ref={scrollRef} className="pdf-web-scroll" onScroll={handleScroll}>
          {!pdfDocument ? (
            <div className="pdf-web-empty">
              <div className="pdf-web-empty-card">
                <div className="pdf-web-empty-mark">PDF</div>
                <h1>{t('pdfPreview')}</h1>
                <p>{t('viewerOnlyDescription')}</p>
                <button type="button" onClick={() => void openPdf()} disabled={loading}>
                  {loading
                    ? t('loadingPdf')
                    : runtimeMode === 'embedded'
                      ? t('choosePdf')
                      : t('openPdf')}
                </button>
              </div>
            </div>
          ) : (
            <div className="pdf-web-pages">
              {pages.map((pageNo, index) => (
                <section
                  id={`pdf-web-page-${pageNo}`}
                  key={pageNo}
                  ref={pageVisibility.setItemRef(index) as (element: HTMLElement | null) => void}
                  data-index={index}
                  data-pdf-page={pageNo}
                  className={`pdf-web-page${currentSearchPage === pageNo ? ' search-target' : ''}`}
                  style={pageStyle(pageNo)}
                >
                  <PdfPage
                    doc={pdfDocument}
                    pageNo={pageNo}
                    scale={scale}
                    visible={pageVisibility.visible.has(index)}
                    onGoToDest={goToDestination}
                  />
                </section>
              ))}
            </div>
          )}
        </main>
      </div>

      <footer className="pdf-web-statusbar">
        <span>{currentFile?.name ?? t('noFileOpened')}</span>
        <span className="pdf-web-status-spacer" />
        <span>{t('readOnly')}</span>
        {pdfDocument ? <span>{t('pageCount', { total: pageCount })}</span> : null}
      </footer>

      {loading && pdfDocument ? <div className="pdf-web-loading">{t('loadingPdf')}</div> : null}
      {error ? (
        <div className="pdf-web-error" role="alert">
          <span>{error}</span>
          <button type="button" onClick={() => setError(null)}>
            {t('close')}
          </button>
        </div>
      ) : null}
    </div>
  )
}
