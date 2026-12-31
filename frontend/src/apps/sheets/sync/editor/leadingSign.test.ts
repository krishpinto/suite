import { describe, expect, it, vi } from 'vitest'
import { ref } from 'vue'

import { useExportImport } from '../../components/SheetEditor/useExportImport.js'
import { MAIN, openBook, seen, stored } from './test-book'
import { settle, Sheet } from './test-editors'

const toast = vi.hoisted(() => ({
  info: vi.fn(),
  warning: vi.fn(),
  error: vi.fn(),
  loading: vi.fn(() => 'busy'),
  success: vi.fn(),
  dismiss: vi.fn(),
}))
vi.mock('frappe-ui', () => ({ toast }))

const TEXTS = {
  A1: '+91 98765 43210',
  A2: '+1 (555) 123-4567',
  A3: '- not yet',
  A4: '-20% off',
}

describe('on the new sync, a text that starts with + or -', { timeout: 20_000 }, () => {
  it('keeps its whole text when typed', async () => {
    const ann = await openBook(new Sheet(), 'ann', 'dmy')
    await ann.type(TEXTS)
    await settle()
    expect(await seen(ann.editor)).toEqual(TEXTS)
    expect(await stored(ann.editor)).toEqual(
      Object.fromEntries(Object.entries(TEXTS).map(([id, text]) => [id, `'${text}`])),
    )
  })

  it('keeps its whole text when pasted', async () => {
    const ann = await openBook(new Sheet(), 'ann', 'dmy')
    const rows = Object.values(TEXTS).join('\n')
    await ann.clipboard().pasteFromText(rows, 'A1')
    await ann.sync.commit()
    await settle()
    expect(await seen(ann.editor)).toEqual(TEXTS)
  })

  it('keeps its whole text when imported from a CSV file', async () => {
    vi.stubGlobal('window', { addEventListener: vi.fn(), removeEventListener: vi.fn() })
    const ann = await openBook(new Sheet(), 'ann', 'dmy')
    const { book, stores, sync, client } = ann
    const exchange = useExportImport({
      cells: {
        readSheet: book.readWholeSheet,
        write: (sn: string, map: Record<string, string>, opts?: { imported?: boolean }) =>
          book.writeInputs(sn, map, opts),
        formulas: book.readFormulas,
        addSheet: vi.fn(),
        extent: book.sheetExtent,
        usedCells: book.usedCells,
        read: book.readRect,
        idle: async () => {
          await sync.commit()
          await client.idle()
        },
      },
      sheetNames: () => [MAIN],
      currentSheet: ref(MAIN),
      getCurrentTitle: () => 't',
      getFormats: () => stores.formats,
      getMerge: () => null,
      repopulateGrid: vi.fn(),
      syncNames: vi.fn(),
      switchSheet: vi.fn(),
      syncFlags: vi.fn(),
      isDirty: ref(false),
      isDayFirst: ann.isDayFirst,
      askLocation: async () => 'replaceTab',
      holdSaves: async (run: () => Promise<unknown>) => {
        const out = await run()
        await sync.commit()
        return out
      },
    })
    const csv = 'Name,Mobile,Note\nRavi,+91 98765 43210,- not yet\nAsha,+1 (555) 123-4567,-20% off'
    await exchange.importCSV({ target: { files: [new File([csv], 'people.csv')], value: '' } })
    await sync.commit()
    await settle()
    vi.unstubAllGlobals()
    expect(toast.error.mock.calls).toEqual([])
    expect(await seen(ann.editor)).toMatchObject({
      B2: '+91 98765 43210',
      C2: '- not yet',
      B3: '+1 (555) 123-4567',
      C3: '-20% off',
    })
  })

  it('still reads a +/- entry that is a whole formula or number', async () => {
    const ann = await openBook(new Sheet(), 'ann', 'dmy')
    await ann.type({
      A1: '5',
      B1: '+5',
      B2: '-3',
      B3: '-A1',
      B4: '+SUM(1,2)',
      B5: '-A1*2',
      B6: '+A1',
    })
    await settle()
    expect(await seen(ann.editor)).toEqual({
      A1: '5',
      B1: '5',
      B2: '-3',
      B3: '-5',
      B4: '3',
      B5: '-10',
      B6: '5',
    })
  })
})
