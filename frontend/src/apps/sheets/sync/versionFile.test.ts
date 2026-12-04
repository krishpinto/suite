import { gzipSync } from 'node:zlib'
import { expect, it } from 'vitest'

import { emptyCopy, set, TestWorkbook } from './test-workbook'
import { readVersion } from './versionFile'

function fileOf(head: Record<string, unknown>, parts: Buffer[]) {
  return new Uint8Array(Buffer.concat([Buffer.from(`${JSON.stringify(head)}\n`), ...parts]))
}

it('opens a version as its saved copy and the changes that were not taken back', async () => {
  const pack = (value: unknown) => gzipSync(JSON.stringify(value))
  const copy = pack({ files: 1, ...emptyCopy })
  const changes = [
    [set({ A1: 'kept' })],
    [set({ A1: 'taken back' })],
    [{ op: 'load', rev: 0 }, set({ A2: 'after' })],
  ].map((ops) => pack({ ops }))
  const head = {
    schema: 'sheets-sync/1',
    doc: 'x',
    rev: 3,
    copies: [[0, [copy.length]]],
    changes: changes.map((change, i) => [i + 1, change.length]),
    voided: [2],
  }
  const version = (await readVersion(fileOf(head, [copy, ...changes])))!
  expect(version.rev).toBe(3)
  const workbook = new TestWorkbook(version.copy, version.oldCopy)
  for (const change of version.changes.slice(0, 1)) workbook.apply(change)
  expect(workbook.textAt('A1')).toBe('kept')
  for (const change of version.changes.slice(1)) workbook.apply(change)
  expect([workbook.textAt('A1'), workbook.textAt('A2')]).toEqual(['', 'after'])
})

it('leaves a version from before the new sync to its own reader', async () => {
  expect(await readVersion(fileOf({ schema: 'sheets-document/2' }, []))).toBeNull()
})
