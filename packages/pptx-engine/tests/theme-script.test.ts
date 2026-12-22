import { expect, it } from 'vitest'
import { eaScriptOfLang, parseTheme, resolveFontRef } from '../src/theme'

it('resolves the theme by script without overriding an explicit East Asian font', () => {
  const xml =
    '<a:theme><a:themeElements><a:fontScheme><a:minorFont>' +
    '<a:latin typeface="Arial"/><a:ea typeface=""/>' +
    '<a:font script="Hans" typeface="SimSun"/><a:font script="Hant" typeface="PMingLiU"/>' +
    '</a:minorFont></a:fontScheme></a:themeElements></a:theme>'
  const theme = parseTheme(xml)
  expect(resolveFontRef('+mn-ea', theme, eaScriptOfLang('zh-CN'))).toBe('SimSun')
  expect(resolveFontRef('+mn-ea', theme, eaScriptOfLang('zh-Hant'))).toBe('PMingLiU')
  expect(resolveFontRef('+mn-ea', theme, 'han')).toBe('Arial')
  expect(
    resolveFontRef(
      '+mn-ea',
      parseTheme(xml.replace('ea typeface=""', 'ea typeface="Custom"')),
      'tc',
    ),
  ).toBe('Custom')
})
