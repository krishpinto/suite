import { describe, expect, it, vi } from 'vitest'

import { computePivot, rangeReader } from '../../engine/pivot'
import type { Rect } from '../../engine/types'
import { MAIN, openBook, seen } from './test-book'
import { settle, Sheet } from './test-editors'

vi.mock('frappe-ui', () => ({ toast: { info: vi.fn(), warning: vi.fn() } }))

const first = { r0: 0, c0: 0, r1: 2, c1: 1 }

async function pivotOf(ann: Awaited<ReturnType<typeof openBook>>, range: string, rect: Rect) {
  const data = await ann.book.readSourceRange(MAIN, rect)
  const spec = {
    sourceSheet: MAIN,
    sourceRange: range,
    rows: [String(data[0]?.[0])],
    values: [{ field: String(data[0]?.[1]), agg: 'sum' }],
  }
  return computePivot(spec, rangeReader(rect, data))
}

describe('on the new sync, a pivot', { timeout: 20_000 }, () => {
  it('keeps long numbers in separate rows instead of the text they show', async () => {
    const ann = await openBook(new Sheet(), 'ann', 'dmy')
    await ann.type({
      A1: 'Barcode',
      A2: '8901234567890',
      A3: '8901234599999',
      B1: 'Qty',
      B2: '5',
      B3: '7',
    })
    await settle()
    expect((await seen(ann.editor)).A2).toBe('8.90123E+12')
    const table = await pivotOf(ann, 'A1:B3', first)
    expect(table.slice(1, 3)).toEqual([
      ['8901234567890', 5],
      ['8901234599999', 7],
    ])
  })

  it('adds a column up to the same total as SUM, not the sum of its rounded display', async () => {
    const ann = await openBook(new Sheet(), 'ann', 'dmy')
    const cells = new Map([
      ['A1', 'Item'],
      ['B1', 'Price'],
      ['C1', 'Tax'],
    ])
    for (let r = 2; r <= 11; r++) {
      cells.set(`A${r}`, `item ${r}`)
      cells.set(`B${r}`, '₹10.25')
      cells.set(`C${r}`, `=B${r}*0.18`)
    }
    cells.set('D1', '=SUM(C2:C11)')
    await ann.type(Object.fromEntries(cells))
    await settle()
    const shown = await seen(ann.editor)
    expect(shown.C2).toBe('₹1.84')
    expect(shown.D1).toBe('₹18.45')
    const rect = { r0: 0, c0: 0, r1: 10, c1: 2 }
    const data = await ann.book.readSourceRange(MAIN, rect)
    const spec = {
      sourceSheet: MAIN,
      sourceRange: 'A1:C11',
      rows: ['Item'],
      values: [{ field: 'Tax', agg: 'sum' }],
    }
    const table = computePivot(spec, rangeReader(rect, data))
    const total = table.slice(1, -1).reduce((sum, row) => sum + Number(row[1]), 0)
    expect(total).toBeCloseTo(18.45, 9)
  })

  it('still reads text, blanks and dates as they are shown', async () => {
    const ann = await openBook(new Sheet(), 'ann', 'dmy')
    await ann.type({ A1: 'Name', B1: 'Due', A2: 'Ravi', B2: '25/12/2026', A3: '', B3: '₹5.50' })
    await settle()
    const data = await ann.book.readSourceRange(MAIN, { r0: 0, c0: 0, r1: 2, c1: 1 })
    expect(data).toEqual([
      ['Name', 'Due'],
      ['Ravi', '25/12/2026'],
      ['', '₹5.50'],
    ])
  })
})
