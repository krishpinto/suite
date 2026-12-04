import type { Lists, Tab } from '../lists'
import type { CellRange } from '../steps'

export interface Rect {
  r0: number
  c0: number
  r1: number
  c1: number
}

export const pointOf = (row: number, col: number): Rect => ({ r0: row, c0: col, r1: row, c1: col })

export function idsOf(tab: Tab, { r0, c0, r1, c1 }: Rect): CellRange | null {
  const row = (at: number) => tab.rows.at(Math.min(at, tab.rows.length - 1))
  const col = (at: number) => tab.cols.at(Math.min(at, tab.cols.length - 1))
  const [a, b, c, d] = [row(r0), col(c0), row(r1), col(c1)]
  return a && b && c && d ? [a, b, c, d] : null
}

function spanOf(line: Tab['rows'], from: string, to: string): [number, number] | null {
  const [a, b] = [line.find(from), line.find(to)]
  if (!a || !b) return null
  if (a.alive && b.alive && a.slot > b.slot) return [b.slot, a.slot]
  const last = b.alive ? b.slot : b.slot - 1
  return a.slot <= last ? [a.slot, last] : null
}

export function rectOf(tab: Tab, [row, col, lastRow, lastCol]: CellRange): Rect | null {
  const rows = spanOf(tab.rows, row, lastRow)
  const cols = spanOf(tab.cols, col, lastCol)
  return rows && cols && { r0: rows[0], c0: cols[0], r1: rows[1], c1: cols[1] }
}

export interface Source {
  sheet: string
  range: string
}

const SOURCE = /^=?(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?([$A-Z\d:]+)$/i

export function readSource(formula: unknown, home: string): Source | null {
  const [, quoted, name, range] = typeof formula === 'string' ? (SOURCE.exec(formula) ?? []) : []
  if (!range) return null
  const sheet = quoted?.replace(/''/g, "'") ?? name ?? home
  return { sheet, range: range.replace(/\$/g, '').toUpperCase() }
}

export function sourceFormula({ sheet, range }: Source): string {
  return `='${sheet.replace(/'/g, "''")}'!${range}`
}

export function tabNamed(lists: Lists, name: unknown): Tab | undefined {
  return typeof name === 'string' ? lists.named(name) : undefined
}
