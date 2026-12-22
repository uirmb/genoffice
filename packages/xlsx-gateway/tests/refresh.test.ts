import { it, expect } from 'vitest'
import { parsePivotDefinition } from '../src/gateway/xlsx-pivot'
import { recomputePivotData } from '../src/domain/pivot-engine'

const xml =
  '<pivotTableDefinition><location ref="E1:F4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>' +
  '<pivotFields count="2"><pivotField axis="axisRow"><items count="2"><item x="0"/><item x="1"/></items></pivotField><pivotField dataField="1"/></pivotFields>' +
  '<rowFields count="1"><field x="0"/></rowFields><rowItems count="2"><i><x/></i><i><x v="1"/></i></rowItems>' +
  '<colItems count="1"><i><x/></i></colItems>' +
  '<dataFields count="1"><dataField name="Sales" fld="1" MODE/></dataFields></pivotTableDefinition>'
const cache =
  '<pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:B6" sheet="Data"/></cacheSource>' +
  '<cacheFields count="2"><cacheField name="Region"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField>' +
  '<cacheField name="Sales"/></cacheFields></pivotCacheDefinition>'
const refresh = (mode: string) =>
  recomputePivotData(parsePivotDefinition(xml.replace('MODE', mode), cache), [
    ['Region', 'Sales'],
    ['East', 1],
    ['East', 3],
    ['West', 4],
    ['West', 8],
    ['West', '   '],
  ]).data

it('refreshes running totals along the imported base field', () => {
  expect(refresh('showDataAs="runTotal" baseField="0"')).toEqual([[4], [16]])
})
it('excludes whitespace from sample variance and numeric counts', () => {
  expect(refresh('subtotal="var"')).toEqual([[2], [8]])
  expect(refresh('subtotal="countNums"')).toEqual([[2], [2]])
})
