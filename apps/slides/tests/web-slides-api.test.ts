import { webcrypto } from 'node:crypto'
import { beforeAll, describe, expect, it, vi } from 'vitest'
import type { OfficeHostApi, SaveDocumentInput } from '@genoffice/office-host-api'
import { OFFICE_PROTOCOL_VERSION, type HostToEditorMessage } from '@genoffice/office-protocol'
import type { EditorIframeBridge } from '@genoffice/web-runtime'
import { createBlankPptx, openPptx } from '@genoffice/pptx-engine'
import { createSlidesWebController } from '../src/web/slides-api'

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'

function arrayBufferOf(bytes: Uint8Array): ArrayBuffer {
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
}

beforeAll(() => {
  if (!globalThis.crypto?.subtle) {
    Object.defineProperty(globalThis, 'crypto', {
      configurable: true,
      value: webcrypto,
    })
  }
})

function createHarness() {
  const saveDocument = vi.fn(async (input: SaveDocumentInput) => ({
    ok: true as const,
    file: {
      ...input.file,
      id: input.newDocument ? 'ppt-created' : input.file.id,
      version: 'v2',
    },
  }))
  const saveHistoryVersion = vi.fn(async () => ({ ok: true as const }))
  const exportDocument = vi.fn(async () => ({ ok: true as const }))
  const requestClose = vi.fn(async () => {})
  const host: OfficeHostApi = {
    getLocale: vi.fn(async () => 'zh-CN'),
    saveDocument,
    saveHistoryVersion,
    exportDocument,
    requestClose,
    pickDocument: vi.fn(async () => ({
      status: 'cancelled' as const,
      selectionId: null,
      file: null,
    })),
    confirmDocumentOpened: vi.fn(async () => ({ ok: true })),
    releasePickedDocument: vi.fn(async () => undefined),
    pickAssets: vi.fn(async () => ({ status: 'cancelled' as const, files: [] as [] })),
    pickFile: vi.fn(async () => null),
    readFile: vi.fn(async () => {
      throw new Error('not used')
    }),
    setDirty: vi.fn(),
    setTitle: vi.fn(),
  }

  const incoming = new Set<(message: HostToEditorMessage) => void>()
  const send = vi.fn()
  const bridge = {
    send,
    subscribe: vi.fn((handler: (message: HostToEditorMessage) => void) => {
      incoming.add(handler)
      return () => incoming.delete(handler)
    }),
  } as unknown as EditorIframeBridge

  const controller = createSlidesWebController(host, bridge)
  const emit = (message: HostToEditorMessage) => {
    for (const handler of incoming) handler(message)
  }

  return {
    controller,
    host,
    saveDocument,
    saveHistoryVersion,
    exportDocument,
    requestClose,
    send,
    emit,
  }
}

describe('Slides Web host adapter', () => {
  it('round-trips 3D chart edits through the host and blocks changes in view mode', async () => {
    const { controller, host, saveDocument, emit } = createHarness()
    const api = controller.slidesApi
    await api.newBlank(960)
    const op = {
      slideIndex: 0,
      kind: 'bar3D' as const,
      categories: ['A', 'B'],
      series: [{ name: 'Sales', values: [2, 3] }],
      xPx: 10,
      yPx: 20,
      wPx: 480,
      hPx: 320,
      fitWidthPx: 960,
    }
    const added = await api.addChart(op)
    expect(added?.slide.nodes.find((n) => n.type === 'chart')).toMatchObject({
      styleInfo: { kind: 'bar3D' },
    })
    expect(host.setDirty).toHaveBeenCalledWith(true)
    const change = {
      slideIndex: 0,
      sourceId: added!.sourceId,
      kind: 'pie3D' as const,
      series: [{ name: 'Sales', values: [5, 4] }],
      colorScheme: 'colorful',
    }
    const edited = await api.editChart(change)
    expect(edited?.slide.nodes.find((n) => n.type === 'chart')).toMatchObject({
      styleInfo: { kind: 'pie3D' },
    })
    expect(await api.getChartData(0, edited!.sourceId!)).toMatchObject({ series: change.series })
    expect((await api.save()).ok).toBe(true)
    const reopened = await openPptx(new Uint8Array(saveDocument.mock.calls[0]![0].bytes))
    const chart = reopened.deck.slides[0]!.elements.find((el) => el.type === 'chart')
    expect(chart).toMatchObject({
      chart: { kind: 'pie', pseudo3D: true, series: [{ values: [5, 4] }] },
    })
    emit({ protocol: OFFICE_PROTOCOL_VERSION, type: 'office:set-mode', payload: { mode: 'view' } })
    expect(await api.addChart(op)).toBeNull()
    expect(await api.editChart({ ...change, sourceId: edited!.sourceId! })).toBeNull()
    controller.destroy()
  })

  it('starts an App Center blank deck, persists it as a new document, and switches mode/locale live', async () => {
    const { controller, host, saveDocument, send, emit } = createHarness()

    const pendingOpen = controller.slidesApi.consumePendingOpen(960)
    expect(send).toHaveBeenCalledWith({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:ready',
      payload: { kind: 'pptx' },
    })

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:new',
      requestId: 'new-1',
      payload: {
        kind: 'pptx',
        mode: 'edit',
        locale: 'pt-BR',
      },
    })

    expect(await pendingOpen).toBeNull()
    expect(await controller.slidesApi.getLanguage()).toBe('pt')
    expect(await controller.slidesApi.getHostEditorMode?.()).toBe('edit')

    const blank = await controller.slidesApi.newBlank(960)
    expect(blank.slides).toHaveLength(1)
    const editablePlaceholder = blank.slides[0]?.nodes.find(
      (node: any) => node.placeholder && (node.type === 'text' || node.type === 'shape'),
    )
    expect(editablePlaceholder).toBeTruthy()

    const added = await controller.slidesApi.editText({
      slideIndex: 0,
      sourceId: editablePlaceholder!.sourceId,
      paragraphs: [{ runs: [{ text: '新建 PPT Web' }] }],
    })
    expect(added).not.toBeNull()
    expect(host.setDirty).toHaveBeenCalledWith(true)

    const saved = await controller.slidesApi.save()
    expect(saved.ok).toBe(true)
    expect(saveDocument).toHaveBeenCalledWith(
      expect.objectContaining({
        mode: 'save',
        newDocument: true,
        file: expect.objectContaining({ mimeType: expect.stringContaining('presentationml') }),
      }),
    )

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:set-locale',
      payload: { locale: 'zh-TW' },
    })
    expect(await controller.slidesApi.getLanguage()).toBe('zh-TW')

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:set-mode',
      payload: { mode: 'view' },
    })
    expect(await controller.slidesApi.getHostEditorMode?.()).toBe('view')
    expect(document.documentElement.classList.contains('office-view-mode')).toBe(true)

    const blocked = await controller.slidesApi.addElement({
      slideIndex: 0,
      kind: 'textbox',
      xPx: 10,
      yPx: 10,
      wPx: 100,
      hPx: 40,
      fitWidthPx: 960,
      text: 'should not edit',
    })
    expect(blocked).toBeNull()

    controller.destroy()
  })

  it('keeps a Host-prebound desktop file bound through blank deck creation and save', async () => {
    const { controller, host, saveDocument, emit } = createHarness()
    const pendingOpen = controller.slidesApi.consumePendingOpen(960)

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:new',
      requestId: 'new-prebound-pptx',
      payload: {
        kind: 'pptx',
        mode: 'edit',
        file: {
          id: 'desktop-pptx-1',
          nodeId: 'desktop-pptx-1',
          parentId: 'desktop-folder',
          name: '桌面新建演示文稿.pptx',
          mimeType: PPTX_MIME,
          size: 0,
          version: null,
          transport: 'buffer',
        },
      },
    })

    expect(await pendingOpen).toBeNull()
    expect(host.setTitle).toHaveBeenLastCalledWith('桌面新建演示文稿.pptx')

    const blank = await controller.slidesApi.newBlank(960)
    expect(blank.slides).toHaveLength(1)
    expect(host.setTitle).toHaveBeenLastCalledWith('桌面新建演示文稿.pptx')

    expect((await controller.slidesApi.save()).ok).toBe(true)
    const firstSave = saveDocument.mock.calls[0]?.[0]
    expect(firstSave).toEqual(
      expect.objectContaining({
        mode: 'save',
        file: expect.objectContaining({
          id: 'desktop-pptx-1',
          nodeId: 'desktop-pptx-1',
          name: '桌面新建演示文稿.pptx',
        }),
      }),
    )
    expect(firstSave?.newDocument).not.toBe(true)

    controller.destroy()
  })

  it('preserves the complete Host descriptor during initial PPTX open', async () => {
    const { controller, saveHistoryVersion, emit } = createHarness()
    const source = await createBlankPptx()
    const bytes = arrayBufferOf(source)
    const pendingOpen = controller.slidesApi.consumePendingOpen(960)

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:init',
      requestId: 'init-host-descriptor',
      payload: {
        kind: 'pptx',
        mode: 'edit',
        file: {
          id: 'ppt-1',
          nodeId: 'node-ppt-1',
          tenantId: 'tenant-1',
          parentId: 'folder-9',
          name: 'host.pptx',
          mimeType: PPTX_MIME,
          size: bytes.byteLength,
          version: 'v7',
          updatedAt: '2026-08-15T05:00:00.000Z',
          transport: 'buffer',
          bytes,
        },
      },
    })

    expect(await pendingOpen).not.toBeNull()
    expect(await controller.slidesApi.saveHistoryVersion?.()).toMatchObject({ ok: true })
    expect(saveHistoryVersion).toHaveBeenCalledWith(
      expect.objectContaining({
        file: expect.objectContaining({
          id: 'ppt-1',
          nodeId: 'node-ppt-1',
          tenantId: 'tenant-1',
          parentId: 'folder-9',
          updatedAt: '2026-08-15T05:00:00.000Z',
          size: bytes.byteLength,
          version: 'v7',
          transport: 'buffer',
        }),
      }),
    )

    controller.destroy()
  })

  it('propagates a failed PPTX picker without parsing or binding a selection', async () => {
    const { controller, host } = createHarness()
    vi.mocked(host.pickDocument!).mockResolvedValue({
      status: 'failed',
      code: 'PPT_PICK_DENIED',
      error: 'The Host denied presentation selection.',
    })

    await expect(controller.slidesApi.openPptx(960)).rejects.toMatchObject({
      code: 'PPT_PICK_DENIED',
      message: 'The Host denied presentation selection.',
    })
    expect(host.confirmDocumentOpened).not.toHaveBeenCalled()
    expect(host.releasePickedDocument).not.toHaveBeenCalled()

    controller.destroy()
  })

  it('correlates the parent window close request through the guarded Slides lifecycle', async () => {
    const { controller, requestClose, send, emit } = createHarness()
    const requested = vi.fn()
    const off = controller.slidesApi.onHostCloseRequest?.(requested)

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:request-close',
      requestId: 'window-close-1',
      payload: { reason: 'window-close' },
    })
    expect(requested).toHaveBeenCalledTimes(1)

    await controller.slidesApi.requestHostClose?.()
    expect(send).toHaveBeenCalledWith({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:close-request',
      requestId: 'window-close-1',
      payload: { reason: 'window-close' },
    })
    expect(requestClose).not.toHaveBeenCalled()

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:request-close',
      requestId: 'window-close-2',
      payload: { reason: 'window-close' },
    })
    controller.slidesApi.cancelHostCloseRequest?.()
    expect(send).toHaveBeenCalledWith({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:close-cancelled',
      requestId: 'window-close-2',
      payload: { reason: 'user-cancelled' },
    })

    off?.()
    controller.destroy()
  })

  it('delegates history, PPTX export, and close to the Host without replacing the current file identity', async () => {
    const { controller, saveHistoryVersion, exportDocument, requestClose, emit } = createHarness()
    const pendingOpen = controller.slidesApi.consumePendingOpen(960)

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:new',
      requestId: 'new-lifecycle',
      payload: { kind: 'pptx', mode: 'edit', locale: 'zh-CN' },
    })
    await pendingOpen
    await controller.slidesApi.newBlank(960)
    await controller.slidesApi.save()

    expect(await controller.slidesApi.saveHistoryVersion?.()).toEqual({
      ok: true,
      error: undefined,
    })
    expect(saveHistoryVersion).toHaveBeenCalledWith(
      expect.objectContaining({
        file: expect.objectContaining({ id: 'ppt-created' }),
        baseVersion: 'v2',
      }),
    )

    expect(await controller.slidesApi.exportPptx?.()).toEqual({
      ok: true,
      error: undefined,
    })
    expect(exportDocument).toHaveBeenCalledWith(
      expect.objectContaining({
        format: 'pptx',
        file: expect.objectContaining({ id: 'ppt-created' }),
      }),
    )

    await controller.slidesApi.requestHostClose?.()
    expect(requestClose).toHaveBeenCalledTimes(1)

    const render = await controller.slidesApi.getRenderSlides()
    expect(render).toHaveLength(1)

    controller.destroy()
  })
})

it('publishes dirty transitions once and unsubscribes the ribbon listener', () => {
  const { controller } = createHarness()
  const changes = vi.fn()
  const stop = controller.slidesApi.onDirtyChanged!(changes)
  controller.slidesApi.reportDirtyChange!(true)
  controller.slidesApi.reportDirtyChange!(true)
  controller.slidesApi.reportDirtyChange!(false)
  stop()
  controller.slidesApi.reportDirtyChange!(true)
  expect(changes.mock.calls).toEqual([[true], [false]])
  controller.destroy()
})

it('imports a presentation as an unbound copy, then saves against the new UC node', async () => {
  const { host, controller, saveDocument, saveHistoryVersion } = createHarness()
  const blank = arrayBufferOf(await createBlankPptx())
  class Converter {
    onmessage?: (event: { data: Uint8Array }) => void
    postMessage() {
      this.onmessage?.({ data: new Uint8Array(blank) })
    }
    terminate() {}
  }
  vi.stubGlobal('Worker', Converter)
  try {
    const api = controller.slidesApi
    vi.mocked(host.pickDocument!).mockResolvedValueOnce({
      status: 'selected',
      selectionId: 'legacy',
      file: {
        id: 'source',
        nodeId: 'source',
        tenantId: 'tenant',
        parentId: 'folder',
        name: 'legacy.PPT',
        mimeType: 'application/vnd.ms-powerpoint',
        version: 'v7',
        transport: 'buffer',
        bytes: blank,
        size: blank.byteLength,
      },
    })
    expect(await api.openPptx(960)).toMatchObject({ importedCopy: true })
    expect(host.confirmDocumentOpened).not.toHaveBeenCalled()
    expect(host.releasePickedDocument).toHaveBeenCalledExactlyOnceWith('legacy')
    expect(await api.saveHistoryVersion!()).toMatchObject({ ok: false })
    expect(saveHistoryVersion).not.toHaveBeenCalled()
    await api.save()
    await api.save()
    const first = saveDocument.mock.calls[0]![0]
    expect(first).toMatchObject({
      mode: 'saveAs',
      newDocument: true,
      baseVersion: null,
      file: { name: 'legacy.pptx', version: null },
    })
    expect(first.file.id).not.toBe('source')
    for (const key of ['nodeId', 'tenantId', 'parentId']) expect(first.file).not.toHaveProperty(key)
    expect(saveDocument.mock.calls[1]![0]).toMatchObject({
      mode: 'save',
      baseVersion: 'v2',
      file: { id: 'ppt-created' },
    })
  } finally {
    controller.destroy()
    vi.unstubAllGlobals()
  }
})
