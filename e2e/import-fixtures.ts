import { expect, type Page } from '@playwright/test'
import JSZip from 'jszip'

export async function odfFixture(kind: 'text' | 'presentation') {
  const zip = new JSZip()
  const body =
    kind === 'text'
      ? '<text:p>OpenDocument sample</text:p>'
      : '<draw:page draw:name="Page 1"><draw:frame svg:x="1cm" svg:y="1cm" svg:width="10cm" svg:height="3cm"><draw:text-box><text:p>OpenDocument sample</text:p></draw:text-box></draw:frame></draw:page>'
  zip.file('mimetype', 'application/vnd.oasis.opendocument.' + kind)
  zip.file(
    'content.xml',
    `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"><office:body><office:${kind}>${body}</office:${kind}></office:body></office:document-content>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

export async function openImport(page: Page, name: string, buffer: Buffer) {
  const chooser = page.waitForEvent('filechooser')
  await page.locator('.ribbon-tab-file').click()
  await page.locator('.file-menu-open').click()
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer })
}

export async function saveImport(page: Page, name: string) {
  await page.locator('.ribbon-tab-file').click()
  await expect(page.locator('.file-menu-save')).toBeEnabled()
  let suggested = ''
  page.once('dialog', async (dialog) => {
    suggested = dialog.defaultValue()
    await dialog.accept(suggested)
  })
  const download = page.waitForEvent('download')
  await page.locator('.file-menu-save').click()
  const result = await download
  expect(suggested).toBe(name)
  expect(result.suggestedFilename()).toBe(name)
  return result.path()
}
