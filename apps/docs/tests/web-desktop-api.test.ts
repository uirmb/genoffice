import { describe, expect, it, vi } from 'vitest'
import type { OfficeFile, OfficeHostApi, SaveDocumentInput } from '@genoffice/office-host-api'
import { OFFICE_PROTOCOL_VERSION, type HostToEditorMessage } from '@genoffice/office-protocol'
import type { EditorIframeBridge } from '@genoffice/web-runtime'
import { createDocsWebDesktopController } from '../src/web/desktop-api'
import { installWebHostPolicy } from '../src/web/host-policy'
import { parseDocx } from '@genoffice/docx-engine'
import { wordHtmlEncoding } from '../src/web/word-html'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

function bytesOf(text: string): ArrayBuffer {
  return new TextEncoder().encode(text).buffer
}

function createHarness(
  saveImpl?: (input: SaveDocumentInput) => ReturnType<OfficeHostApi['saveDocument']>,
) {
  const initialFile: OfficeFile = {
    id: 'doc-1',
    name: '测试文档.docx',
    mimeType: DOCX_MIME,
    size: 6,
    version: 'v1',
    transport: 'buffer',
    bytes: bytesOf('source'),
  }

  const saveDocument = vi.fn(
    saveImpl ??
      (async (input: SaveDocumentInput) => ({
        ok: true,
        file: { ...input.file, version: 'v2' },
      })),
  )
  const host: OfficeHostApi = {
    getLocale: vi.fn(async () => 'zh-CN'),
    saveDocument,
    pickDocument: vi.fn(async () => ({
      status: 'cancelled' as const,
      selectionId: null,
      file: null,
    })),
    confirmDocumentOpened: vi.fn(async () => ({ ok: true })),
    releasePickedDocument: vi.fn(async () => {}),
    pickAssets: vi.fn(async () => ({ status: 'cancelled' as const, files: [] as [] })),
    downloadDocument: vi.fn(async () => ({ ok: true })),
    approveClose: vi.fn(async () => {}),
    cancelClose: vi.fn(async () => {}),
    pickFile: vi.fn(async () => null),
    readFile: vi.fn(async () => initialFile),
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

  const policy = installWebHostPolicy('embedded', bridge)
  const controller = createDocsWebDesktopController(host, bridge)
  const emit = (message: HostToEditorMessage) => {
    if (incoming.size === 0) throw new Error('Bridge handler is not registered')
    for (const handler of incoming) handler(message)
  }
  const destroy = () => {
    policy.destroy()
    controller.destroy()
  }

  return { controller, policy, host, saveDocument, send, emit, initialFile, destroy }
}

describe('Docs web desktop adapter', () => {
  it('serializes initial ready/init, applies parent mode, and applies Web UI capabilities', async () => {
    const { controller, policy, host, send, emit, initialFile, destroy } = createHarness()

    const pendingOpen = controller.desktopApi.consumePendingOpenDocx()

    expect(send).toHaveBeenCalledWith({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:ready',
      payload: { kind: 'docx' },
    })

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:init',
      requestId: 'init-1',
      payload: {
        kind: 'docx',
        mode: 'view',
        locale: 'zh-CN',
        capabilities: {
          ai: false,
          autoSave: 'host',
          pageCropMarks: true,
        },
        file: initialFile,
      },
    })

    const opened = await pendingOpen
    expect(opened?.name).toBe(initialFile.name)
    expect(opened?.path).toContain('web-office://files/doc-1/')
    expect(new TextDecoder().decode(opened?.data)).toBe('source')
    expect(await controller.desktopApi.getHostEditorMode?.()).toBe('view')
    expect(await controller.desktopApi.getLanguage()).toBe('zh')
    expect(policy.getCapabilities()).toMatchObject({
      ai: false,
      open: true,
      save: true,
      saveAs: true,
      autoSave: 'host',
      pageCropMarks: true,
    })
    expect(document.documentElement.classList.contains('office-web')).toBe(true)
    expect(document.documentElement.classList.contains('office-ai-enabled')).toBe(false)
    expect(document.documentElement.classList.contains('office-page-crop-marks')).toBe(true)
    expect(host.setTitle).toHaveBeenCalledWith(initialFile.name)

    const modeChanged = vi.fn()
    const offMode = controller.desktopApi.onHostEditorModeChanged?.(modeChanged)
    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:set-mode',
      payload: { mode: 'edit' },
    })
    expect(modeChanged).toHaveBeenCalledWith('edit')
    expect(await controller.desktopApi.getHostEditorMode?.()).toBe('edit')
    offMode?.()

    controller.desktopApi.reportDirtyChange?.(true)
    expect(host.setDirty).toHaveBeenCalledWith(true)

    destroy()
    expect(document.documentElement.classList.contains('office-web')).toBe(false)
  })

  it('starts a blank embedded document, switches locale live, and marks its first save', async () => {
    const { controller, emit, saveDocument, destroy } = createHarness()
    const changed = vi.fn()
    const offLanguage = controller.desktopApi.onLanguageChanged(changed)
    const pendingOpen = controller.desktopApi.consumePendingOpenDocx()

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:new',
      requestId: 'new-1',
      payload: { kind: 'docx', mode: 'edit', locale: 'pt-BR', capabilities: { open: true } },
    })

    expect(await pendingOpen).toBeNull()
    expect(await controller.desktopApi.getLanguage()).toBe('pt')
    expect(changed).toHaveBeenCalledWith('pt')

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:set-locale',
      payload: { locale: 'zh-TW' },
    })
    expect(await controller.desktopApi.getLanguage()).toBe('zh-TW')
    expect(changed).toHaveBeenLastCalledWith('zh-TW')

    await controller.desktopApi.saveDocxNew('新建文档.docx', bytesOf('draft'))
    expect(saveDocument).toHaveBeenCalledWith(
      expect.objectContaining({
        newDocument: true,
        file: expect.objectContaining({ name: '新建文档.docx' }),
      }),
    )

    offLanguage()
    destroy()
  })

  it('keeps a Host-prebound desktop file bound on the first save of a blank document', async () => {
    const { controller, emit, saveDocument, host, destroy } = createHarness()
    const pendingOpen = controller.desktopApi.consumePendingOpenDocx()

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:new',
      requestId: 'new-prebound-docx',
      payload: {
        kind: 'docx',
        mode: 'edit',
        file: {
          id: 'desktop-docx-1',
          nodeId: 'desktop-docx-1',
          parentId: 'desktop-folder',
          name: '桌面新建文档.docx',
          mimeType: DOCX_MIME,
          size: 0,
          version: null,
          transport: 'buffer',
        },
      },
    })

    expect(await pendingOpen).toBeNull()
    expect(host.setTitle).toHaveBeenLastCalledWith('桌面新建文档.docx')

    await controller.desktopApi.saveDocxNew('Untitled.docx', bytesOf('draft'))

    expect(saveDocument).toHaveBeenCalledWith(
      expect.objectContaining({
        mode: 'save',
        newDocument: false,
        baseVersion: null,
        file: expect.objectContaining({
          id: 'desktop-docx-1',
          nodeId: 'desktop-docx-1',
          name: '桌面新建文档.docx',
        }),
      }),
    )

    destroy()
  })

  it('routes parent save through the host and acknowledges the original request', async () => {
    const { controller, saveDocument, send, emit, initialFile, destroy } = createHarness()
    const pendingOpen = controller.desktopApi.consumePendingOpenDocx()
    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:init',
      requestId: 'init-2',
      payload: { kind: 'docx', mode: 'edit', file: initialFile },
    })
    const opened = await pendingOpen
    expect(opened).not.toBeNull()

    controller.desktopApi.onMenuCommand((command) => {
      if (command === 'save') {
        void controller.desktopApi.saveDocx(opened!.path, bytesOf('edited'))
      }
    })

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:save',
      requestId: 'parent-save-1',
    })

    expect(saveDocument).toHaveBeenCalledWith(
      expect.objectContaining({
        baseVersion: 'v1',
        mode: 'save',
        file: expect.objectContaining({ id: 'doc-1', name: initialFile.name }),
      }),
    )
    const saveInput = saveDocument.mock.calls[0]?.[0]
    expect(new TextDecoder().decode(saveInput?.bytes)).toBe('edited')

    await vi.waitFor(() => {
      expect(send).toHaveBeenCalledWith({
        protocol: OFFICE_PROTOCOL_VERSION,
        type: 'office:save-result',
        requestId: 'parent-save-1',
        payload: { ok: true, error: undefined },
      })
    })

    destroy()
  })

  it('marks Save As explicitly so the host can create a new system file', async () => {
    const { controller, saveDocument, emit, initialFile, host, destroy } = createHarness(
      async (input) => ({
        ok: true,
        file: {
          ...input.file,
          id: 'doc-copy',
          name: '副本.docx',
          version: 'v1',
        },
      }),
    )
    const pendingOpen = controller.desktopApi.consumePendingOpenDocx()
    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:init',
      requestId: 'init-save-as',
      payload: { kind: 'docx', mode: 'edit', file: initialFile },
    })
    await pendingOpen

    const result = await controller.desktopApi.saveDocxAs('副本.docx', bytesOf('copy'))

    expect(saveDocument).toHaveBeenCalledWith(
      expect.objectContaining({
        mode: 'saveAs',
        baseVersion: 'v1',
        file: expect.objectContaining({ id: 'doc-1', name: '副本.docx' }),
      }),
    )
    expect(result.ok).toBe(true)
    expect(result.path).toContain('web-office://files/doc-copy/')
    expect(host.setTitle).toHaveBeenLastCalledWith('副本.docx')

    destroy()
  })

  it('routes the parent window close request through the guarded editor lifecycle', async () => {
    const { controller, host, emit, destroy } = createHarness()
    const requested = vi.fn()
    const off = controller.desktopApi.onHostCloseRequest?.(requested)

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:request-close',
      requestId: 'window-close-1',
      payload: { reason: 'window-close' },
    })
    expect(requested).toHaveBeenCalledTimes(1)

    await controller.desktopApi.requestHostClose?.()
    expect(host.approveClose).toHaveBeenCalledWith('window-close-1')

    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:request-close',
      requestId: 'window-close-2',
      payload: { reason: 'window-close' },
    })
    controller.desktopApi.cancelHostCloseRequest?.()
    expect(host.cancelClose).toHaveBeenCalledWith('window-close-2')

    off?.()
    destroy()
  })

  it('keeps a picked document pending until the renderer confirms it opened', async () => {
    const { controller, host, destroy } = createHarness()
    const candidate: OfficeFile = {
      id: 'doc-2',
      nodeId: 'doc-2',
      name: '候选文档.docx',
      mimeType: DOCX_MIME,
      size: 9,
      version: 7,
      bytes: bytesOf('candidate'),
      transport: 'buffer',
    }
    vi.mocked(host.pickDocument!).mockResolvedValue({
      status: 'selected',
      selectionId: 'selection-2',
      file: candidate,
    })
    vi.mocked(host.confirmDocumentOpened!).mockResolvedValue({
      ok: true,
      file: {
        id: candidate.id,
        nodeId: candidate.nodeId,
        name: candidate.name,
        mimeType: candidate.mimeType,
        size: candidate.size,
        version: candidate.version,
        transport: 'buffer',
      },
    })

    const picked = await controller.desktopApi.openDocx()
    expect(picked?.selectionId).toBe('selection-2')
    expect(host.confirmDocumentOpened).not.toHaveBeenCalled()
    expect(host.setTitle).not.toHaveBeenCalledWith(candidate.name)

    const confirmed = await controller.desktopApi.confirmOpenDocx?.('selection-2')
    expect(confirmed).toEqual({ ok: true })
    expect(host.confirmDocumentOpened).toHaveBeenCalledWith('selection-2')
    expect(host.setTitle).toHaveBeenCalledWith(candidate.name)

    destroy()
  })

  it('propagates a failed document picker without reading selection fields', async () => {
    const { controller, host, destroy } = createHarness()
    vi.mocked(host.pickDocument!).mockResolvedValue({
      status: 'failed',
      code: 'PERMISSION_DENIED',
      error: 'The Host denied document selection.',
    })

    await expect(controller.desktopApi.openDocx()).rejects.toMatchObject({
      code: 'PERMISSION_DENIED',
      message: 'The Host denied document selection.',
    })
    expect(host.confirmDocumentOpened).not.toHaveBeenCalled()

    destroy()
  })

  it('distinguishes cancelled asset selection from a structured Host failure', async () => {
    const { controller, host, destroy } = createHarness()

    await expect(controller.desktopApi.pickImage()).resolves.toBeNull()

    vi.mocked(host.pickAssets!).mockResolvedValue({
      status: 'failed',
      files: [] as [],
      code: 'ASSET_ACCESS_DENIED',
      error: 'The Host denied asset access.',
    })
    await expect(controller.desktopApi.pickImage()).rejects.toMatchObject({
      code: 'ASSET_ACCESS_DENIED',
      message: 'The Host denied asset access.',
    })

    destroy()
  })

  it('rejects a Host save success that omits the authoritative file descriptor', async () => {
    const { controller, emit, initialFile, host, destroy } = createHarness(async () => ({
      ok: true,
    }))
    const pendingOpen = controller.desktopApi.consumePendingOpenDocx()
    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:init',
      requestId: 'init-missing-save-file',
      payload: { kind: 'docx', mode: 'edit', file: initialFile },
    })
    const opened = await pendingOpen

    const result = await controller.desktopApi.saveDocx(opened!.path, bytesOf('edited'))
    expect(result.ok).toBe(false)
    expect(result.error).toContain('latest file descriptor')
    expect(host.setTitle).toHaveBeenCalledTimes(1)

    destroy()
  })

  it('maps host version conflicts to the existing external-modified save contract', async () => {
    const { controller, emit, initialFile, destroy } = createHarness(async () => ({
      ok: false,
      code: 'VERSION_CONFLICT',
      error: 'The document changed on the server.',
    }))
    const pendingOpen = controller.desktopApi.consumePendingOpenDocx()
    emit({
      protocol: OFFICE_PROTOCOL_VERSION,
      type: 'office:init',
      requestId: 'init-3',
      payload: { kind: 'docx', mode: 'edit', file: initialFile },
    })
    const opened = await pendingOpen

    const result = await controller.desktopApi.saveDocx(opened!.path, bytesOf('edited'))
    expect(result).toEqual({
      ok: false,
      error: 'The document changed on the server.',
      reason: 'external-modified',
    })

    destroy()
  })
})

describe('Word imports in UC', () => {
  const wordHtml =
    '\uFEFF<html xmlns:v="urn:schemas-microsoft-com:vml"\n' +
    ' xmlns:w="urn:schemas-microsoft-com:office:word"><head><meta charset="utf-8">' +
    '<style>body { color:red }</style></head><body><table border="0">' +
    '<tr><td width="120" rowspan="2" style="background:#eaeaea"><p><b><span style="font-size:10pt">技能</span></b></p></td><td width="360">文档</td></tr>' +
    '<tr><td>测试</td></tr><tr><td colspan="2">备注</td></tr></table>' +
    '<script>document.title="Injected"</script><img src="https://example.invalid/photo"></body></html>'

  it('opens a Word HTML .doc as a detached DOCX with editable merged cells', async () => {
    const { controller, emit, initialFile, host, destroy } = createHarness()
    try {
      const api = controller.desktopApi
      const pending = api.consumePendingOpenDocx()
      const bytes = bytesOf(wordHtml)
      emit({
        protocol: OFFICE_PROTOCOL_VERSION,
        type: 'office:init',
        requestId: 'html-doc',
        payload: {
          kind: 'docx',
          mode: 'edit',
          file: { ...initialFile, name: 'export.DOC', bytes, size: bytes.byteLength },
        },
      })
      const opened = await pending
      expect(opened).toMatchObject({ name: 'export.docx', importedCopy: true })
      const doc = await parseDocx(new Uint8Array(opened!.data))
      const table = doc.blocks.find((block) => block.table)?.table
      expect(table?.rows.map((row) => row.map((c) => c.paras.join('')))).toEqual([
        ['技能', '文档'],
        ['', '测试'],
        ['备注'],
      ])
      expect(table?.rows[0][0].vMerge).toBe('restart')
      expect(table?.rows[0][0].fill).toBe('EAEAEA')
      expect(table?.rows[0][0].richParas?.[0].runs[0]).toMatchObject({
        sizeHalfPoints: 20,
        bold: true,
      })
      expect(table?.rows[1][0].vMerge).toBe('continue')
      expect(table?.rows[2][0].colSpan).toBe(2)
      expect(table?.colWidthsPct).toEqual([25, 75])
      expect(JSON.stringify(doc.blocks)).not.toMatch(/Injected|example\.invalid/)
      expect(await api.confirmOpenDocx!(opened!.selectionId!)).toEqual({ ok: true })
      expect(host.setTitle).toHaveBeenCalledWith('export.docx')
      expect(host.confirmDocumentOpened).not.toHaveBeenCalled()
      expect(new TextDecoder('utf-8', { ignoreBOM: true }).decode(bytes)).toBe(wordHtml)
    } finally {
      destroy()
    }
  })

  it('rejects a failed startup import instead of opening a new blank document', async () => {
    const { controller, emit, initialFile, host, send, destroy } = createHarness()
    try {
      const pending = controller.desktopApi.consumePendingOpenDocx()
      const bytes = bytesOf('<script>ignored</script>')
      emit({
        protocol: OFFICE_PROTOCOL_VERSION,
        type: 'office:init',
        requestId: 'failed-import',
        payload: {
          kind: 'docx',
          mode: 'edit',
          file: { ...initialFile, name: 'empty.html', bytes, size: bytes.byteLength },
        },
      })
      await expect(pending).rejects.toThrow('No readable')
      expect(send).toHaveBeenCalledWith(
        expect.objectContaining({
          type: 'office:error',
          payload: expect.objectContaining({ code: 'OPEN_FAILED' }),
        }),
      )
      expect(host.setTitle).not.toHaveBeenCalled()
      expect(host.saveDocument).not.toHaveBeenCalled()
    } finally {
      destroy()
    }
  })

  it('requires Word HTML markers and respects BOM and legacy encoding declarations', () => {
    for (const sample of [
      '',
      'PK\u0003\u0004zip',
      '{\\rtf1}',
      '<html><head><title>Login</title></head></html>',
      '<p>Not Word</p>',
    ]) {
      expect(wordHtmlEncoding(bytesOf(sample))).toBeUndefined()
    }
    expect(
      wordHtmlEncoding(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).buffer),
    ).toBeUndefined()
    const text =
      '<!DOCTYPE html><HTML><META NAME="Generator" CONTENT="Microsoft Word 16"><meta charset=gbk>'
    expect(wordHtmlEncoding(bytesOf(text))).toBe('gbk')
    expect(wordHtmlEncoding(bytesOf('\uFEFF' + text))).toBe('utf-8')
    expect(wordHtmlEncoding(Uint8Array.from(Buffer.from('\uFEFF' + text, 'utf16le')).buffer)).toBe(
      'utf-16le',
    )
  })

  it.each([
    ['source.HTML', '<p>Imported</p>'],
    ['source.DOC', wordHtml],
  ])(
    'releases %s, retries a cancelled copy and binds only the saved node',
    async (name, content) => {
      let cancelled = true
      const { controller, host, saveDocument, initialFile, destroy } = createHarness(
        async (input) => {
          if (cancelled) return { ok: false, code: 'CANCELLED', error: 'cancelled' }
          return { ok: true, file: { ...input.file, id: 'copy', nodeId: 'copy', version: 'v2' } }
        },
      )
      try {
        const api = controller.desktopApi
        const bytes = bytesOf(content)
        vi.mocked(host.pickDocument!).mockResolvedValueOnce({
          status: 'selected',
          selectionId: 'selection',
          file: {
            ...initialFile,
            nodeId: 'source',
            parentId: 'home',
            tenantId: 'tenant',
            name,
            bytes,
            size: bytes.byteLength,
          },
        })
        const opened = await api.openDocx()
        expect(opened).toMatchObject({ importedCopy: true, name: 'source.docx' })
        expect(await api.confirmOpenDocx!(opened!.selectionId!)).toEqual({ ok: true })
        expect(host.confirmDocumentOpened).not.toHaveBeenCalled()
        expect(host.releasePickedDocument).toHaveBeenCalledExactlyOnceWith('selection')
        expect(await api.saveHistoryVersion!('source.docx', opened!.data)).toMatchObject({
          ok: false,
        })
        expect(await api.saveDocx(opened!.path, opened!.data)).toMatchObject({ ok: false })
        cancelled = false
        await api.saveDocx(opened!.path, opened!.data)
        await api.saveDocx(opened!.path, opened!.data)
        for (const [input] of saveDocument.mock.calls.slice(0, 2)) {
          expect(input).toMatchObject({
            mode: 'saveAs',
            newDocument: true,
            baseVersion: null,
            file: { name: 'source.docx', version: null },
          })
          expect(input.file.id).not.toBe(initialFile.id)
          for (const key of ['nodeId', 'tenantId', 'parentId'])
            expect(input.file).not.toHaveProperty(key)
        }
        expect(saveDocument.mock.calls[2]![0]).toMatchObject({
          mode: 'save',
          newDocument: false,
          baseVersion: 'v2',
          file: { id: 'copy', nodeId: 'copy' },
        })
      } finally {
        destroy()
      }
    },
  )
  it('keeps the original document when an import has no readable content', async () => {
    const { controller, emit, host, initialFile, destroy, saveDocument } = createHarness()
    try {
      const api = controller.desktopApi
      const pending = api.consumePendingOpenDocx()
      emit({
        protocol: OFFICE_PROTOCOL_VERSION,
        type: 'office:init',
        requestId: 'init',
        payload: { kind: 'docx', mode: 'edit', file: initialFile },
      })
      const original = await pending
      vi.mocked(host.pickDocument!).mockResolvedValueOnce({
        status: 'selected',
        selectionId: 'bad',
        file: { ...initialFile, name: 'empty.html', bytes: bytesOf('<script>alert(1)</script>') },
      })
      await expect(api.openDocx()).rejects.toThrow('No readable')
      expect(host.releasePickedDocument).toHaveBeenCalledExactlyOnceWith('bad')
      await api.saveDocx(original!.path, original!.data)
      expect(saveDocument.mock.calls[0]![0]).toMatchObject({
        mode: 'save',
        baseVersion: 'v1',
        file: { id: initialFile.id },
      })
    } finally {
      destroy()
    }
  })
})
