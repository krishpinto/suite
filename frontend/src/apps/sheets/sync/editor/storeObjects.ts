import type { GlueStores } from '../../collab/stores'
import type { CfRule } from '../../engine/cond-format'
import { newItemId } from '../../engine/item-id'
import { parseA1Range } from '../../engine/ref-remap'
import { parseCellId } from '../../utils/cells'
import type { Lists, Tab } from '../lists'
import type { HeldObject, Json, ObjectType, ObjectValue } from '../steps'
import { idsOf, pointOf, sourceFormula, tabNamed, type Rect } from './places'
import { isDefined, isRecord, plain } from './values'

export interface StoreObject {
  sheet: string
  type: ObjectType
  value: ObjectValue
}

const BY_CELL: ReadonlySet<ObjectType> = new Set<ObjectType>(['comment', 'merge', 'validation'])
const BY_NUMBER: ReadonlySet<ObjectType> = new Set<ObjectType>([
  'condFormat',
  'protectedRange',
  'slicer',
])

const HASH_SIZE = 2 ** 48

export function numberOf(id: string): number {
  if (/^[1-9]\d{0,14}$/.test(id)) return Number(id)
  let hash = 7
  for (const char of id) hash = (hash * 31 + char.charCodeAt(0)) % HASH_SIZE
  return hash || 1
}

export class ObjectIds {
  private ids = new Map<string, string>()

  remember(sheet: string, held: readonly HeldObject[]): void {
    for (const [id, type, { range }] of held) {
      if (BY_CELL.has(type) && range) this.ids.set(`${type}|${sheet}|${range[0]}|${range[1]}`, id)
      if (BY_NUMBER.has(type)) this.ids.set(`${type}|${sheet}|${numberOf(id)}`, id)
    }
  }

  at(type: ObjectType, sheet: string, key: string, unknown = newItemId()): string {
    const full = `${type}|${sheet}|${key}`
    const id = this.ids.get(full) ?? unknown
    this.ids.set(full, id)
    return id
  }

  numbered(type: ObjectType, tab: Tab, number: number): string {
    return this.at(type, tab.id, String(number), String(number))
  }
}

export function readObjects(
  stores: GlueStores,
  lists: Lists,
  ids: ObjectIds,
): Map<string, StoreObject> {
  const objects = new Map<string, StoreObject>()
  const put = (id: string, tab: Tab, type: ObjectType, value: ObjectValue) =>
    objects.set(id, { sheet: tab.id, type, value })
  const setting = (tab: Tab, type: ObjectType, value: ObjectValue) =>
    put(`${tab.id}/${type}`, tab, type, value)
  const eachTab = <Value>(
    snapshot: Record<string, Value> | undefined,
    visit: (tab: Tab, value: Value) => void,
  ) => {
    for (const [name, value] of Object.entries(snapshot ?? {})) {
      const tab = lists.named(name)
      if (tab && value) visit(tab, value)
    }
  }
  const atCell = (tab: Tab, type: ObjectType, rect: Rect, value: object) => {
    const range = idsOf(tab, rect)
    if (!range) return
    const id = ids.at(type, tab.id, `${range[0]}|${range[1]}`)
    put(id, tab, type, { range, ...plain(value) })
  }
  const cells = (type: ObjectType) => (tab: Tab, held: Record<string, object | string>) => {
    for (const [id, value] of Object.entries(held)) {
      const at = parseCellId(id)
      const thread = { resolved: false, thread: [{ text: value }] }
      if (at) atCell(tab, type, pointOf(at.row, at.col), typeof value === 'string' ? thread : value)
    }
  }

  eachTab(stores.comments?.snapshot(), cells('comment'))
  eachTab(stores.validation?.snapshot(), cells('validation'))
  eachTab(stores.merge?.snapshot(), (tab, { masterMap }) => {
    for (const { r, c, rowSpan, colSpan } of Object.values(masterMap))
      atCell(tab, 'merge', { r0: r, c0: c, r1: r + rowSpan - 1, c1: c + colSpan - 1 }, {})
  })
  eachTab(stores.protection?.snapshot(), (tab, { locked, ranges }) => {
    if (locked) setting(tab, 'lock', { locked })
    for (const { id, description, ...rect } of ranges) {
      const range = idsOf(tab, rect)
      const value = range && { range, description }
      if (value) put(ids.at('protectedRange', tab.id, String(id)), tab, 'protectedRange', value)
    }
  })
  eachTab(stores.sortFilter?.snapshot(), (tab, filter) => {
    const value = filterValue(tab, filter)
    if (value) setting(tab, 'filter', value)
  })
  eachTab(stores.hiddenGridlines?.snapshot(), (tab, hidden) =>
    setting(tab, 'gridlines', { hidden }),
  )
  eachTab(stores.tabColors?.snapshot(), (tab, color) => setting(tab, 'tabColor', { color }))
  eachTab(stores.condFormat?.snapshot(), (tab, rules) =>
    rules.forEach((rule, order) => {
      const value = ruleValue(tab, rule, order)
      if (value) put(ids.numbered('condFormat', tab, rule.id), tab, 'condFormat', value)
    }),
  )
  eachTab(stores.slicers?.snapshot(), (tab, slicers) =>
    slicers.forEach(({ id, col, x, y }, order) => {
      const at = tab.cols.at(col)
      if (at) put(ids.numbered('slicer', tab, id), tab, 'slicer', { col: at, x, y, order })
    }),
  )
  eachTab(stores.view?.snapshot(), (tab, view) => {
    for (const [type, value] of viewSettings(view)) setting(tab, type, value)
  })
  for (const { id, position, encoding, sourceSheet, sourceRange, ...rest } of Object.values(
    stores.charts?.snapshot().charts ?? {},
  )) {
    const tab = tabNamed(lists, position?.sheet)
    if (!tab) continue
    const { sheet: _sheet, ...box } = position ?? {}
    const source = tabNamed(lists, sourceSheet)
    const first = parseA1Range(sourceRange)?.c0 ?? 0
    const colOf = (at: number) => source?.cols.at(first + at)
    const [x, y] = [colOf(encoding?.x ?? 0), encoding?.y.map(colOf).filter(isDefined) ?? []]
    const value: ObjectValue = {
      ...plain(rest),
      ...sourceValue(source, sourceSheet, sourceRange),
      position: plain(box),
    }
    if (encoding) value.encoding = x ? { x, y } : plain(encoding)
    put(id, tab, 'chart', value)
  }
  for (const { id, outputSheet, anchorRow, anchorCol, _extent, ...pivot } of stores.pivot?.list() ??
    []) {
    const tab = tabNamed(lists, outputSheet)
    const range = tab && idsOf(tab, pointOf(anchorRow ?? 0, anchorCol ?? 0))
    if (!tab || !range) continue
    const { sourceSheet, sourceRange, ...rest } = pivot
    const source = sourceValue(tabNamed(lists, sourceSheet), sourceSheet, sourceRange)
    put(id, tab, 'pivot', { range, ...plain(rest), ...source })
  }
  return objects
}

function sourceValue(tab: Tab | undefined, sheet = '', range = ''): ObjectValue {
  return tab && parseA1Range(range)
    ? { formula: sourceFormula({ sheet: tab.name, range }) }
    : { sourceSheet: sheet, sourceRange: range }
}

function filterValue(tab: Tab, filter: unknown): ObjectValue | null {
  if (!isRecord(filter) || !isRect(filter.range) || !isRecord(filter.byCol)) return null
  const range = idsOf(tab, filter.range)
  const columns: Record<string, Json> = {}
  for (const [col, spec] of Object.entries(filter.byCol)) {
    const id = tab.cols.at(Number(col))
    if (id) columns[id] = plain(spec)
  }
  return range && { range, columns }
}

function isRect(value: unknown): value is Rect {
  return isRecord(value) && [value.r0, value.c0, value.r1, value.c1].every(Number.isInteger)
}

function ruleValue(tab: Tab, rule: CfRule, order: number): ObjectValue | null {
  const { id: _id, range: rect, condition, ...rest } = rule
  const range = idsOf(tab, rect)
  if (!range) return null
  const value: ObjectValue = { range, order, ...plain(rest) }
  if (condition?.type === 'formula' && condition.value?.startsWith('=')) {
    value.formula = condition.value
    value.condition = { type: 'formula' }
  } else if (condition) value.condition = plain(condition)
  return value
}

const VIEW_SETTINGS: readonly [ObjectType, Readonly<Record<string, string>>][] = [
  ['freeze', { rows: 'freezeRows', cols: 'freezeCols' }],
  ['defaultSize', { row: 'defaultRowH', col: 'defaultColW' }],
  ['extent', { rows: 'totalRows', cols: 'totalCols' }],
]

function viewSettings(view: unknown): [ObjectType, ObjectValue][] {
  if (!isRecord(view)) return []
  return VIEW_SETTINGS.flatMap(([type, fields]): [ObjectType, ObjectValue][] => {
    const value: ObjectValue = {}
    for (const [field, name] of Object.entries(fields)) {
      const held = view[name]
      if (typeof held === 'number' && held) value[field] = held
    }
    return Object.keys(value).length ? [[type, value]] : []
  })
}

export function viewFields(type: ObjectType, value: ObjectValue): Record<string, number> {
  const fields = VIEW_SETTINGS.find(([name]) => name === type)?.[1] ?? {}
  const out: Record<string, number> = {}
  for (const [field, name] of Object.entries(fields)) {
    const held = value[field]
    if (typeof held === 'number') out[name] = held
  }
  return out
}
