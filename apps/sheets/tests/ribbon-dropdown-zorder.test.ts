// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { expect, it } from 'vitest'

it('raises only header menus, with the modal backdrop retaining priority', () => {
  const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
  const rule = css.match(/([^{}]*\.excel-header:has\([^{}]+\))\s*\{\s*z-index:\s*(\d+)/)
  expect(Number(rule?.[2])).toBeGreaterThan(1000)
  const selector = rule![1]!.replace(/\/\*[\s\S]*?\*\//g, '').trim()
  const header = document.createElement('header')
  header.className = 'excel-header'
  const modal = document.createElement('div')
  modal.className = 'dialog-backdrop'
  document.body.append(header)
  try {
    expect(header.matches(selector)).toBe(false)
    header.innerHTML = '<div class="menu-select-drop"></div>'
    expect(header.matches(selector)).toBe(true)
    document.body.append(modal)
    expect(header.matches(selector)).toBe(false)
  } finally {
    modal.remove()
    header.remove()
  }
})
