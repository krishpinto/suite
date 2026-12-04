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
})
