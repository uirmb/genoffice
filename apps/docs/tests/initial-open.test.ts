import { buildBlankDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { loadFile, openInitialDocument, type FileActionContext } from '../src/renderer/file-actions'
import { t } from '../src/renderer/i18n/locale'

function setup() {
  const desktop = {
    consumePendingOpenDocx: vi.fn(async () => null),
    consumeNewBlankDoc: vi.fn(async () => false),
    confirmOpenDocx: vi.fn(async () => ({ ok: false, error: 'Binding failed' })),
    releaseOpenDocx: vi.fn(async () => {}),
  }
  vi.stubGlobal('desktop', desktop)
  const editor = {
    schema: { nodeFromJSON: vi.fn() },
    commands: { setContent: vi.fn() },
    storage: { listNumbering: {} },
  }
  const ctx = {
    doc: null,
    editor,
    setDoc: vi.fn(),
    setStatus: vi.fn(),
    setInitialOpenError: vi.fn(),
  } as unknown as FileActionContext
  return { desktop, editor, ctx }
}

afterEach(() => {
  vi.unstubAllGlobals()
})

describe('opening the first document', () => {
  it('shows the initial conversion error without creating a blank replacement', async () => {
    const { desktop, editor, ctx } = setup()
    desktop.consumePendingOpenDocx.mockRejectedValueOnce(new Error('Import failed'))
    await openInitialDocument(() => ctx)
    const message = t('appOpenFailed', { error: 'Import failed' })
    expect(ctx.setInitialOpenError).toHaveBeenCalledWith(message)
    expect(ctx.setStatus).toHaveBeenCalledWith(message)
    expect(editor.commands.setContent).not.toHaveBeenCalled()
    expect(ctx.setDoc).not.toHaveBeenCalled()
  })

  it('exits the opening state when a ZIP has no Word document part', async () => {
    const { ctx, editor } = setup()
    const zip = new JSZip().file('docProps/app.xml', '<Properties/>')
    const data = await zip.generateAsync({ type: 'arraybuffer' })
    await loadFile(ctx, { name: 'bad.docx', path: 'bad.docx', data, hash: '' })
    expect(ctx.setInitialOpenError).toHaveBeenLastCalledWith(
      expect.stringContaining('missing word/document.xml'),
    )
    expect(editor.commands.setContent).not.toHaveBeenCalled()
    expect(ctx.setDoc).not.toHaveBeenCalled()
  })

  it.each(['parse', 'model', 'binding'])(
    'shows a %s failure and releases the selection',
    async (phase) => {
      const { ctx, desktop, editor } = setup()
      const data = phase === 'parse' ? new Uint8Array(4) : await buildBlankDocx()
      if (phase === 'model') {
        editor.schema.nodeFromJSON.mockImplementationOnce(() => {
          throw new Error('Invalid model')
        })
      }
      await loadFile(ctx, {
        name: 'draft.docx',
        path: 'draft.docx',
        data: Uint8Array.from(data).buffer,
        hash: '',
        selectionId: 'draft',
      })
      expect(ctx.setInitialOpenError).toHaveBeenNthCalledWith(1, '')
      const message = vi.mocked(ctx.setStatus).mock.calls[0][0]
      expect(message).toBeTruthy()
      if (phase === 'model') expect(message).toContain('Invalid model')
      if (phase === 'binding') expect(message).toContain('Binding failed')
      expect(ctx.setInitialOpenError).toHaveBeenLastCalledWith(message)
      expect(desktop.releaseOpenDocx).toHaveBeenCalledExactlyOnceWith('draft')
      expect(editor.commands.setContent).not.toHaveBeenCalled()
      expect(ctx.setDoc).not.toHaveBeenCalled()
    },
  )

  it('keeps an existing document visible on a failed open', async () => {
    const { ctx } = setup()
    ctx.doc = {} as NonNullable<FileActionContext['doc']>
    await loadFile(ctx, { name: 'bad.docx', path: 'bad.docx', data: new ArrayBuffer(4), hash: '' })
    expect(ctx.setStatus).toHaveBeenCalledOnce()
    expect(ctx.setInitialOpenError).not.toHaveBeenCalled()
    expect(ctx.setDoc).not.toHaveBeenCalled()
  })
})
