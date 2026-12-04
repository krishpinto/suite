import type { GlueStores } from '../../collab/stores'
import type { ViewSnapshot } from '../../core/view-model'
import type { ChartConfig, ChartPosition } from '../../engine/charts'
import type { CommentsSnapshot } from '../../engine/comments'
import type { CfRule } from '../../engine/cond-format'
import type { MergeSlice } from '../../engine/merge'
import type { PivotConfig } from '../../engine/pivot'
import type { ProtectionSheet } from '../../engine/protection'
import { parseA1Range } from '../../engine/ref-remap'
import type { Slicer } from '../../engine/slicers'
import type { SheetFilter } from '../../engine/sortFilter'
import type { ValidationRule } from '../../engine/validation'
import { cellId } from '../../utils/cells'
import type { Lists, Tab } from '../lists'
import type { HeldLine, HeldObject, ObjectType, ObjectValue } from '../steps'
import { readSource, rectOf, type Rect } from './places'
import { numberOf, viewFields } from './storeObjects'
import { isDefined, isRecord, stored } from './values'

export interface TabState {
  tab: Tab
  objects: readonly HeldObject[]
  rows: readonly HeldLine[]
  cols: readonly HeldLine[]
}

interface Placed {
  id: string
  value: ObjectValue
  rect: Rect
}

class TabObjects {
  constructor(private state: TabState) {}

  of(type: ObjectType): [id: string, value: ObjectValue][] {
    return this.state.objects.flatMap(([id, held, value]) => (held === type ? [[id, value]] : []))
  }

  setting(type: ObjectType): ObjectValue | undefined {
    return this.of(type)[0]?.[1]
  }

  placed(type: ObjectType): Placed[] {
    return this.of(type).flatMap(([id, { range, ...value }]) => {
      const rect = range && rectOf(this.state.tab, range)
      return rect ? [{ id, value, rect }] : []
    })
  }

  byCell<Value>(type: ObjectType): Record<string, Value> {
    const cells = this.placed(type).map(({ rect, value }) => [
      cellId(rect.r0, rect.c0),
      stored<Value>(value),
    ])
    return Object.fromEntries(cells)
  }
}

const orderOf = ({ order }: ObjectValue) => (typeof order === 'number' ? order : 0)

export function writeObjects(stores: GlueStores, lists: Lists, states: readonly TabState[]): void {
  const changed = new Set(states.map(({ tab }) => tab.name))
  const kept = (name: string | undefined) =>
    name !== undefined && !changed.has(name) && !!lists.named(name)
  const perTab = <Value>(
    store:
      { snapshot(): Record<string, Value>; restore(next: Record<string, Value>): void } | undefined,
    valueOf: (objects: TabObjects, state: TabState) => Value | null | undefined,
  ) => {
    if (!store) return
    const next = Object.fromEntries(Object.entries(store.snapshot()).filter(([name]) => kept(name)))
    for (const state of states) {
      const value = valueOf(new TabObjects(state), state)
      if (value != null) next[state.tab.name] = value
    }
    store.restore(next)
  }

  perTab<CommentsSnapshot[string]>(stores.comments, (objects) => objects.byCell('comment'))
  perTab<Record<string, ValidationRule>>(stores.validation, (objects) =>
    objects.byCell('validation'),
  )
  perTab(stores.merge, (objects) => mergesOf(objects.placed('merge')))
  perTab(stores.protection, (objects): ProtectionSheet => ({
    locked: !!objects.setting('lock'),
    ranges: objects.placed('protectedRange').map(({ id, rect, value }) => ({
      ...rect,
      id: numberOf(id),
      description: String(value.description ?? ''),
    })),
  }))
  perTab(stores.sortFilter, (objects, { tab }) => filterOf(objects.placed('filter')[0], tab))
  perTab<boolean>(stores.hiddenGridlines, (objects) => (objects.setting('gridlines') ? true : null))
  perTab(stores.tabColors, (objects) => {
    const color = objects.setting('tabColor')?.color
    return typeof color === 'string' ? color : null
  })
  perTab(stores.condFormat, (objects) =>
    objects
      .placed('condFormat')
      .sort((a, b) => orderOf(a.value) - orderOf(b.value))
      .map(ruleOf),
  )
  perTab(stores.slicers, (objects, { tab }) =>
    objects
      .of('slicer')
      .sort(([, a], [, b]) => orderOf(a) - orderOf(b))
      .flatMap(([id, value]): Slicer[] => {
        const col = typeof value.col === 'string' ? tab.cols.pos(value.col) : -1
        const at = stored<{ x: number; y: number }>({ x: value.x, y: value.y })
        return col < 0 ? [] : [{ id: numberOf(id), col, ...at }]
      }),
  )
  const views = stores.view?.snapshot() ?? {}
  perTab(stores.view, (objects, state) => viewOf(objects, state, views[state.tab.name]))

  if (stores.charts) {
    const charts = Object.values(stores.charts.snapshot().charts)
    const next = charts.filter(({ position }) => kept(position?.sheet))
    for (const state of states)
      for (const [id, value] of new TabObjects(state).of('chart'))
        next.push(chartOf(id, value, state.tab, lists))
    stores.charts.restore({ charts: Object.fromEntries(next.map((chart) => [chart.id, chart])) })
  }
  if (stores.pivot) {
    const held = stores.pivot.list()
    const next = held.filter(({ outputSheet }) => kept(outputSheet))
    for (const state of states)
      for (const placed of new TabObjects(state).placed('pivot'))
        next.push(pivotOf(placed, state.tab))
    const extents = held.map(({ id, _extent }) => [id, _extent ?? null] as const)
    stores.pivot.restore({ pivots: Object.fromEntries(next.map((pivot) => [pivot.id, pivot])) })
    for (const [id, extent] of extents) stores.pivot.setExtent(id, extent)
  }
}

function mergesOf(merges: Placed[]): MergeSlice {
  const slice: MergeSlice = { masterMap: {}, slaveMap: {} }
  for (const { rect } of merges) {
    const { r0, c0, r1, c1 } = rect
    if (r0 === r1 && c0 === c1) continue
    const master = cellId(r0, c0)
    slice.masterMap[master] = { r: r0, c: c0, rowSpan: r1 - r0 + 1, colSpan: c1 - c0 + 1 }
    for (let r = r0; r <= r1; r++)
      for (let c = c0; c <= c1; c++) if (r !== r0 || c !== c0) slice.slaveMap[cellId(r, c)] = master
  }
  return slice
}

function filterOf(filter: Placed | undefined, tab: Tab): SheetFilter | null {
  if (!filter) return null
  const byCol: SheetFilter['byCol'] = {}
  const { columns } = filter.value
  for (const [id, spec] of Object.entries(isRecord(columns) ? columns : {})) {
    const col = tab.cols.pos(id)
    if (col >= 0) byCol[col] = stored(spec)
  }
  return { range: filter.rect, byCol }
}

function ruleOf({ id, rect, value }: Placed): CfRule {
  const { order: _order, formula, ...rest } = value
  const rule = stored<CfRule>({ ...rest, id: numberOf(id), range: rect })
  if (typeof formula === 'string') rule.condition = { type: 'formula', value: formula }
  return rule
}

function viewOf(
  objects: TabObjects,
  { tab, rows, cols }: TabState,
  shown: unknown,
): Partial<ViewSnapshot> {
  const now = stored<Partial<ViewSnapshot>>(isRecord(shown) ? shown : {})
  const [tall, wide] = [sizesOf(tab.rows, rows), sizesOf(tab.cols, cols)]
  const view: Partial<ViewSnapshot> = {
    colW: wide.sizes,
    rowH: tall.sizes,
    hiddenRows: tall.hidden,
    hiddenCols: wide.hidden,
    manualRows: tall.manual,
    freezeRows: 0,
    freezeCols: 0,
  }
  for (const type of ['freeze', 'defaultSize', 'extent'] as const)
    Object.assign(view, viewFields(type, objects.setting(type) ?? {}))
  for (const name of ['totalRows', 'totalCols'] as const) {
    const total = Math.max(view[name] ?? 0, now[name] ?? 0)
    if (total) view[name] = total
  }
  if (now.zoom !== undefined) view.zoom = now.zoom
  return view
}

function sizesOf(line: Tab['rows'], held: readonly HeldLine[]) {
  const sizes: Record<number, number> = {}
  const hidden: number[] = []
  const manual: number[] = []
  for (const [id, , size] of held) {
    const at = line.pos(id)
    if (at < 0 || !size) continue
    if (size.size !== undefined) sizes[at] = size.size
    if (size.hidden) hidden.push(at)
    if (size.manual) manual.push(at)
  }
  return { sizes, hidden, manual }
}

function sourceOf({ formula, sourceSheet, sourceRange }: ObjectValue, home: Tab) {
  const source = readSource(formula, home.name)
  if (source) return { sourceSheet: source.sheet, sourceRange: source.range }
  return {
    sourceSheet: typeof sourceSheet === 'string' ? sourceSheet : home.name,
    sourceRange: typeof sourceRange === 'string' ? sourceRange : '#REF!',
  }
}

function chartOf(id: string, value: ObjectValue, tab: Tab, lists: Lists): ChartConfig {
  const { formula: _formula, encoding, position, ...rest } = value
  const source = sourceOf(value, tab)
  const box = stored<Omit<ChartPosition, 'sheet'>>(position ?? {})
  const chart = {
    ...stored<ChartConfig>(rest),
    ...source,
    id,
    position: { ...box, sheet: tab.name },
  }
  if (!isRecord(encoding)) return chart
  const cols = lists.named(source.sourceSheet)?.cols
  const first = parseA1Range(source.sourceRange)?.c0 ?? 0
  const at = (col: unknown) => {
    if (typeof col === 'number') return col
    const pos = typeof col === 'string' ? (cols?.pos(col) ?? -1) : -1
    return pos < first ? null : pos - first
  }
  const y = Array.isArray(encoding.y) ? encoding.y.map(at).filter(isDefined) : []
  return { ...chart, encoding: { x: at(encoding.x) ?? 0, y } }
}

function pivotOf({ id, rect, value }: Placed, tab: Tab): PivotConfig {
  const { formula: _formula, ...rest } = value
  const place = { outputSheet: tab.name, anchorRow: rect.r0, anchorCol: rect.c0 }
  return { ...stored<PivotConfig>(rest), ...sourceOf(value, tab), ...place, id }
}
