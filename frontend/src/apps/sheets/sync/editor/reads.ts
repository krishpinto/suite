import { isDateFormat } from '../../core/date-diff'
import { createWorkbook, numberFromShown, type FoundCell, type Workbook } from '../../core/workbook'
import { exactInput } from '../../engine/typed-formats'
import { displayNumber } from '../../utils/format-number'
import type { Run } from '../ids'
import type { Lists, Tab } from '../lists'
import type { SharedWorkbook } from '../workbook'

export interface ReadSource {
  workbook: SharedWorkbook
  lists: Lists
  version: number
  pivotCells(tab: string): Iterable<[row: number, col: number]>
}

type Place = [row: number, col: number]

const inOrder = (a: Place, b: Place) => a[0] - b[0] || a[1] - b[1]

export function readsOf(source: () => ReadSource): Workbook {
  const tabOf = (name: string): Tab | undefined => {
    const id = source().lists.named(name)?.id
    return id === undefined ? undefined : source().workbook.lists.tab(id)
  }
  const cellAt = (name: string, row: number, col: number) => {
    const tab = tabOf(name)
    return tab ? source().workbook.cellAt(tab.id, row - 1, col - 1) : null
  }

  function inputAt(tab: Tab, row: number, col: number): string {
    const { workbook } = source()
    const content = workbook.cellAt(tab.id, row, col)?.content ?? ''
    if (!content || content.length < 15) return content
    const [r, c] = [tab.rows.at(row), tab.cols.at(col)]
    return exactInput(content, r && c ? (workbook.cellText(tab.id, r, c) ?? undefined) : undefined)
  }

  function filled(tab: Tab, cols?: Run[]): Place[] {
    const { workbook, pivotCells } = source()
    const within = cols && { axis: 'col' as const, ids: cols }
    const places: Place[] = []
    for (const [r, c] of workbook.filled(tab.id, within))
      places.push([tab.rows.pos(r), tab.cols.pos(c)])
    for (const place of pivotCells(tab.id)) places.push(place)
    return places
  }

  function eachFilled(
    name: string,
    [r1, c1, r2, c2]: [number, number, number, number],
    visit: (cell: NonNullable<ReturnType<typeof cellAt>>) => void,
  ): void {
    const tab = tabOf(name)
    if (!tab) return
    for (const [row, col] of filled(tab, tab.cols.between(c1 - 1, c2 - 1))) {
      if (row < r1 - 1 || row > r2 - 1 || col < c1 - 1 || col > c2 - 1) continue
      const cell = source().workbook.cellAt(tab.id, row, col)
      if (cell) visit(cell)
    }
  }

  function found(name: string, isWanted: (input: string) => boolean, limit: number): FoundCell[] {
    const tab = tabOf(name)
    const out: FoundCell[] = []
    for (const [row, col] of tab ? filled(tab).sort(inOrder) : []) {
      const input = tab ? inputAt(tab, row, col) : ''
      if (isWanted(input)) out.push({ row: row + 1, col: col + 1, input })
      if (out.length >= limit) break
    }
    return out
  }

  const version = () => ({ version: source().version })
  return {
    apply: version,
    undo: version,
    redo: version,
    canUndo: () => false,
    canRedo: () => false,
    getDisplayValue: (name, row, col) => cellAt(name, row, col)?.shown ?? '',
    getInput(name, row, col) {
      const tab = tabOf(name)
      return tab ? inputAt(tab, row - 1, col - 1) : ''
    },
    getStyle(name, row, col) {
      const style = emptyBook().getStyle('Sheet1', 1, 1)
      const numFmt = cellAt(name, row, col)?.numFmt ?? 'general'
      return { ...style, style: { ...style.style, num_fmt: numFmt } }
    },
    isNumber: (name, row, col) => !!cellAt(name, row, col)?.isNumber,
    getSheets: () =>
      source()
        .lists.live()
        .map(({ name }) => name),
    getFrozen: () => ({ rows: 0, cols: 0 }),
    getColumnWidth: () => 0,
    getRowHeight: () => 0,
    findInputs(name, query, limit) {
      const wanted = query.toLowerCase()
      return wanted ? found(name, (input) => input.toLowerCase().includes(wanted), limit) : []
    },
    formulaCells(name) {
      const tab = tabOf(name)
      const out: FoundCell[] = []
      for (const { tab: id, r, c } of source().workbook.formulas()) {
        if (!tab || id !== tab.id) continue
        const [row, col] = [tab.rows.pos(r), tab.cols.pos(c)]
        out.push({ row: row + 1, col: col + 1, input: inputAt(tab, row, col) })
      }
      return out
    },
    usedCells(name) {
      const tab = tabOf(name)
      const out: number[] = []
      for (const [row, col] of tab ? filled(tab).sort(inOrder) : []) out.push(row + 1, col + 1)
      return out
    },
    rangeStats(name, ...box) {
      const stats = { count: 0, numCount: 0, sum: 0 }
      eachFilled(name, box, ({ shown, isNumber, numFmt }) => {
        stats.count++
        const isDate = /\d[-/]\d|[A-Za-z]{3}/.test(shown) && isDateFormat(numFmt)
        const value = isNumber && !isDate ? numberFromShown(shown) : NaN
        if (!Number.isFinite(value)) return
        stats.numCount++
        stats.sum += value
      })
      return stats
    },
    numberSpan(name, ...box) {
      const span = { min: 0, max: 0, count: 0 }
      eachFilled(name, box, ({ shown }) => {
        const value = displayNumber(shown)
        if (isNaN(value)) return
        span.min = span.count ? Math.min(span.min, value) : value
        span.max = span.count ? Math.max(span.max, value) : value
        span.count++
      })
      return span
    },
    toBytes() {
      const book = createWorkbook()
      const command = { id: 'copy', actor: 'copy', ts: 0 }
      const [first] = book.getSheets()
      for (const [i, { name }] of source().lists.live().entries()) {
        const payload = i ? { name } : { sheet: first, name }
        book.apply({ ...command, type: i ? 'addSheet' : 'renameSheet', payload })
        for (const cell of found(name, Boolean, Infinity))
          book.apply({ ...command, type: 'setInput', payload: { sheet: name, ...cell } })
      }
      return book.toBytes()
    },
    getVersion: () => source().version,
  }
}

let blank: Workbook | null = null
const emptyBook = () => (blank ??= createWorkbook())
