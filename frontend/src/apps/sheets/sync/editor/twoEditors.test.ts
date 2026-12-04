import { describe, expect, it, vi } from 'vitest'

import { command, openEditor, settle, Sheet, shownIn, type } from './test-editors'

const toast = vi.hoisted(() => ({ info: vi.fn(), warning: vi.fn() }))
vi.mock('frappe-ui', () => ({ toast }))

async function two() {
  const sheet = new Sheet()
  const [ann, ben] = [await openEditor(sheet, 'ann'), await openEditor(sheet, 'ben')]
  return { sheet, ann, ben }
}

describe('two editors on one new-sync sheet', { timeout: 20_000 }, () => {
  it('both see what either of them types, also after opening again', async () => {
    const { sheet, ann, ben } = await two()
    await type(ann, { A1: '5', A2: '=A1*2' })
    await settle()
    await type(ben, { A1: '7' })
    await settle()
    const expected = { A1: '7', A2: '14' }
    expect(await shownIn(ann)).toEqual(expected)
    expect(await shownIn(ben)).toEqual(expected)
    expect(await shownIn(await openEditor(sheet, 'cas'))).toEqual(expected)
  })

  it('a formula keeps its value once the server has confirmed it', async () => {
    const { ann } = await two()
    await type(ann, { A1: '5' })
    await settle()
    await type(ann, { A2: '=A1*2' })
    await settle()
    expect(await shownIn(ann)).toEqual({ A1: '5', A2: '10' })
  })

  it('shares formats, notes and charts, and takes them back with undo', async () => {
    const { ann, ben } = await two()
    ann.stores.formats.applyToRange(['A1', 'B1'], { bold: true }, 'Main')
    ann.stores.comments.addReply('B2', { author: 'a', name: 'A', text: 'Check', ts: 1 }, 'Main')
    const chart = ann.stores.charts.add({
      sourceSheet: 'Main',
      sourceRange: 'A1:B3',
      position: { sheet: 'Main', x: 1, y: 2, width: 3, height: 4 },
    })
    await ann.sync.commit()
    await settle()
    expect(ben.stores.formats.get('B1', 'Main')).toEqual({ bold: true })
    expect(ben.stores.comments.getThread('B2', 'Main')?.thread[0]?.text).toBe('Check')
    expect(ben.stores.charts.get(chart)?.sourceRange).toBe('A1:B3')
    await ann.sync.undo()
    await settle()
    for (const { stores } of [ann, ben]) {
      expect(stores.formats.get('B1', 'Main')).toEqual({})
      expect(stores.comments.getThread('B2', 'Main')).toBeNull()
      expect(stores.charts.list()).toEqual([])
    }
  })

  it('a new tab and what is typed in it arrive together', async () => {
    const { ann, ben } = await two()
    ann.sync.dispatch(command('addSheet', { name: 'Plan' }))
    await type(ann, { A1: 'hello' }, 'Plan')
    await settle()
    expect(ben.client.sheets).toEqual(['Main', 'Data', 'Plan'])
    expect(await shownIn(ben, 'Plan')).toEqual({ A1: 'hello' })
    expect(await shownIn(ann, 'Plan')).toEqual({ A1: 'hello' })
  })

  it('adds a row that looks like the one above it, and others follow it', async () => {
    const { ann, ben } = await two()
    await type(ann, { A1: '1', A2: '2', A3: '=SUM(A1:A2)' })
    ann.stores.formats.applyToRange(['A2'], { bold: true }, 'Main')
    await ann.sync.commit()
    await settle()
    const shown = vi.fn()
    const row = { type: 'insertRows' as const, sheet: 'Main', at: 2, count: 1, like: 1 }
    ann.sync.arrange(row, () => {}, shown)
    await settle()
    expect(shown).toHaveBeenCalledTimes(1)
    for (const editor of [ann, ben]) {
      expect(await shownIn(editor)).toEqual({ A1: '1', A2: '2', A4: '3' })
      expect(editor.stores.formats.get('A3', 'Main')).toEqual({ bold: true })
    }
    await ann.sync.undo()
    await settle()
    expect(await shownIn(ben)).toEqual({ A1: '1', A2: '2', A3: '3' })
  })

  it('sorts, and moves cut cells with the formulas that use them', async () => {
    const { ann, ben } = await two()
    await type(ann, { A1: '3', A2: '1', A3: '2', C1: '=A3*10' })
    const rect = { r0: 0, c0: 0, r1: 2, c1: 0 }
    ann.sync.sort({ sheet: 'Main', rect, col: 0, dir: 'asc' })
    await settle()
    expect(await shownIn(ben)).toEqual({ A1: '1', A2: '2', A3: '3', C1: '30' })
    const from = { sheet: 'Main', r0: 2, c0: 0, r1: 2, c1: 0 }
    ann.sync.moveCells(from, { sheet: 'Data', row: 4, col: 1 })
    await ann.sync.commit()
    await settle()
    expect(await shownIn(ben)).toEqual({ A1: '1', A2: '2', C1: '30' })
    expect(await shownIn(ben, 'Data')).toEqual({ B5: '3' })
  })
})
