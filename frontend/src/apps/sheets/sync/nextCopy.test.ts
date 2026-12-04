import { gunzipSync, gzipSync } from 'node:zlib'
import { afterEach, describe, expect, it, vi } from 'vitest'

import type { SavedCopy } from './copy'
import { fromFiles } from './copyFiles'
import { openFast } from './fastFile'
import { nextCopy, toFiles, unpacked } from './nextCopy'
import type { CellEdit, Step } from './steps'
import { emptyCopy, MAIN, set, TestWorkbook } from './test-workbook'
import { APPLY_VERSION } from './version'
import { SharedWorkbook } from './workbook'

const BAD: Step = { op: 'name', name: 'not a name', formula: '=Main!$A$1', before: null }

function run(changes: Step[][], { onlyTry = true, isMemoryLow = false } = {}) {
  const parts = [...toFiles(emptyCopy), ...changes.map((ops) => ({ ops }))]
  const revs = changes.map((_, i) => i + 1)
  return nextCopy(
    { rev: revs.length, revs, onlyTry },
    parts.map((part) => gzipSync(JSON.stringify(part))),
    () => isMemoryLow,
  )
}

afterEach(() => void vi.restoreAllMocks())

describe('a background job', () => {
  it('names the change that the engine refuses', () => {
    expect(run([[set({ A1: 'kept' })], [BAD]])).toMatchObject({ failed: 2 })
  })

  it('blames no change for a sheet that could not be calculated before it, or for low memory', () => {
    expect(() => run([[BAD]], { isMemoryLow: true })).toThrow()
    vi.spyOn(SharedWorkbook.prototype, 'evaluate').mockImplementation(() => {
      throw new Error('unreachable')
    })
    expect(() => run([[set({ A1: 'kept' })]])).toThrow('unreachable')
  })

  it('makes a fast file for a big sheet, which opens with the head that is stored', () => {
    const cells = Array.from({ length: 20_000 }, (_, i): CellEdit => {
      const row = Math.floor(i / 20) + 1
      return [`0.${row}`, `0.${(i % 20) + 1}`, i % 20 ? `=A${row}*2` : String(row), null, null]
    })
    const answer = run([[{ op: 'set', sheet: MAIN, cells }]], { onlyTry: false })
    if (!('files' in answer) || !answer.fast) throw new Error('No fast file')
    const [first] = answer.files.map((file) => unpacked(Buffer.from(file, 'base64')))
    const file = new Uint8Array(gunzipSync(Buffer.from(answer.fast, 'base64')))
    const opened = openFast(first.head, file, APPLY_VERSION)
    if (!opened) throw new Error('The fast file does not open')
    const workbook = new TestWorkbook(opened)
    expect(workbook.shown(MAIN, '0.1000', '0.20')).toBe('2000')
  })

  it('splits a large copy into files, the head in one of its own', () => {
    const text = 'x'.repeat(900_000)
    const chunks: SavedCopy['chunks'] = {
      a: { v: 1, rows: [['0.1', [text]]] },
      b: { v: 1, rows: [['0.2', [text]]] },
      c: { v: 1, rows: [['0.3', [text]]] },
    }
    const copy = { ...emptyCopy, chunks }
    const files = toFiles(copy)
    expect(files.map((file) => [file.files, Object.keys(file.chunks)])).toEqual([
      [3, []],
      [undefined, ['a', 'b']],
      [undefined, ['c']],
    ])
    expect(fromFiles(files)).toEqual(copy)
  })
})
