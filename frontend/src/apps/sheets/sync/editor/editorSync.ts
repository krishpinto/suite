import { toast } from 'frappe-ui'

import { translate as __ } from '@/platform/translation'

import type { RemoteChange } from '../../collab/glue'
import type { Banner } from '../../collab/messages'
import { peopleHere, type Person, type readPresence } from '../../collab/presence'
import type { RestoreNotice } from '../../collab/restore'
import type { Selection } from '../../collab/selection'
import type {
  CopiedArea,
  LineChange,
  SheetSync,
  SortRequest,
  SyncEvents,
  SyncStatus,
} from '../../collab/sheet-sync'
import { STORE_NAMES } from '../../collab/stores'
import type { UndoResult } from '../../collab/undo'
import type { WorkbookClient } from '../../core/client'
import { validateCommand, type NonBatchCommand } from '../../core/commands'
import type { Format, FormatSheet } from '../../engine/formats'
import type { NamedRange } from '../../engine/named-ranges'
import type { CellPos, Rect } from '../../engine/types'
import { cellId, parseCellId } from '../../utils/cells'
import { Lists, type Tab } from '../lists'
import { noticeText, troubleText } from '../session/notices'
import type {
  CellArea,
  CopiedCells,
  EditResult,
  SessionStatus,
  SheetPresence,
} from '../session/types'
import type { CellRange, HeldLine, Style } from '../steps'
import { commandEdits, joined, lineEdit } from './commands'
import type { FromWorker, PageEdit, Shown, TabShown, ToWorker } from './messages'
import { idsOf, readSource, rectOf } from './places'
import { StoreEdits, type EditorStores } from './storeEdits'
import { isRecord } from './values'
import { writeObjects } from './writeObjects'

interface Memo {
  sheet: string
  range: CellRange
}

export interface EditorSyncOptions {
  client: WorkbookClient
  stores: EditorStores
  getSelection: () => Selection | null
  post: (message: ToWorker) => void
  presence: SheetPresence
  prepareVersion: (version: number) => Promise<number>
  shown: Shown
  status: SessionStatus
  close: () => void
  crashed: (reason: string) => void
}

const CLOSED: ReadonlySet<string> = new Set(['lost-edit', 'lost-read', 'too-many-cells'])
const CAN_RELOAD: ReadonlySet<string> = new Set([
  'moved',
  'new-version',
  'other-user',
  'stale-session',
])

const SAVING_MS = 5000

function isMemo(value: unknown): value is Memo {
  return isRecord(value) && typeof value.sheet === 'string' && Array.isArray(value.range)
}

function layerOf(line: Tab['rows'], held: readonly HeldLine[]): Record<number, Format> {
  const out: Record<number, Format> = {}
  for (const [id, style] of held) {
    const at = line.pos(id)
    if (style && at >= 0) out[at] = lookOf(style)
  }
  return out
}

function lookOf({ num_fmt: _numFmt, ...look }: Style): Format {
  return { ...look }
}

function formatsOf(tab: Tab, { rows, cols, looks }: TabShown): FormatSheet {
  const cells: Record<string, Format> = {}
  for (const [r, c, style] of looks ?? []) {
    const [row, col] = [tab.rows.pos(r), tab.cols.pos(c)]
    const look = lookOf(style)
    if (row >= 0 && col >= 0 && Object.keys(look).length) cells[cellId(row, col)] = look
  }
  return { cells, rows: layerOf(tab.rows, rows), cols: layerOf(tab.cols, cols) }
}

export class EditorSync implements SheetSync {
  private lists = new Lists([])
  private readonly edits: StoreEdits
  private readonly waiting = new Map<number, (result: EditResult) => void>()
  private events: SyncEvents | null = null
  private session: SessionStatus
  private selected: Memo | null = null
  private sent = 0
  private isActing = false
  private readonly copiedTabs = new Set<string>()
  private arranged: (() => void)[] = []
  private readonly contents: ((bytes: Uint8Array) => void)[] = []
  private readonly copies: ((copied: CopiedCells | null) => void)[] = []
  private localWrites: NonBatchCommand[] | null = null
  isDayFirst = false

  constructor(private readonly options: EditorSyncOptions) {
    this.session = options.status
    this.edits = new StoreEdits(options.stores)
    this.apply(options.shown)
  }

  get status(): SyncStatus {
    const { canEdit, canChangeLayout, saving, unsent, isKeptOnDevice, trouble } = this.session
    const isClosed = !canEdit && (trouble === null || CLOSED.has(trouble))
    const paused = isClosed ? 'closed' : 'paused'
    return {
      saveState: ({ saved: 'clean', saving: 'saving', unsent: 'unsaved' } as const)[saving],
      editingState: canEdit ? 'editing' : paused,
      banner: this.banner(),
      canArrange: canChangeLayout,
      hasUnsent: unsent > 0,
      isKeptOnDevice,
      undoneChange: null,
      shouldReopen: false,
    }
  }

  private banner(): Banner | null {
    const { trouble } = this.session
    if (!trouble) return null
    return { text: troubleText(trouble, this.session), canReload: CAN_RELOAD.has(trouble) }
  }

  get canUndo(): boolean {
    return this.session.canUndo
  }

  get canRedo(): boolean {
    return this.session.canRedo
  }

  listen(events: SyncEvents): () => void {
    this.events = events
    const stopHearing = this.options.presence.onChange(events.people)
    return () => {
      stopHearing()
      this.events = null
    }
  }

  heard(message: FromWorker): void {
    if (message.kind === 'done') {
      this.waiting.get(message.n)?.(message.result)
      this.waiting.delete(message.n)
      if (message.result.state === 'refused') toast.info(noticeText(message.result.notice))
    } else if (message.kind === 'crashed') this.options.crashed(message.message)
    else if (message.kind === 'shown') this.show(message.shown)
    else if (message.kind === 'recalculated') void this.options.client.refresh()
    else if (message.kind === 'contents') this.contents.shift()?.(message.bytes)
    else if (message.kind === 'copied') this.copies.shift()?.(message.copied)
    else if (message.kind === 'notice') toast.info(noticeText(message.notice))
    else if (message.kind === 'status') {
      const { canUndo, canRedo } = this.session
      this.session = message.status
      this.events?.status()
      if (canUndo !== this.canUndo || canRedo !== this.canRedo) this.events?.undo()
    }
  }

  dispatch = (input: unknown): void => {
    const command = validateCommand(input)
    const commands = command.type === 'batch' ? command.payload.commands : [command]
    if (this.localWrites) {
      this.localWrites.push(...commands)
      return
    }
    const edits = joined(
      commands.flatMap((one) => {
        const made = commandEdits(one, this.lists)
        for (const edit of made) this.follow(edit)
        return made
      }),
    )
    if (edits.length) void this.send(edits)
    this.options.client.dispatch(command)
  }

  private follow(edit: PageEdit): void {
    if (edit.op !== 'tab') return
    if (edit.do === 'duplicate') this.copiedTabs.add(edit.sheet)
    const was = this.lists.tab(edit.sheet)?.name ?? ''
    this.lists.apply(edit.do === 'rename' ? { ...edit, was } : edit)
  }

  private ask(message: (n: number) => ToWorker): Promise<EditResult> {
    const n = ++this.sent
    this.options.post(message(n))
    return new Promise((resolve) => this.waiting.set(n, resolve))
  }

  private send(edits: PageEdit[]): Promise<EditResult> {
    this.isActing = true
    return this.ask((n) => ({ kind: 'edit', n, edits }))
  }

  private changedStores(): PageEdit[] {
    const edits = this.edits.take(this.lists)
    const isCopied = (edit: PageEdit) =>
      'sheet' in edit && edit.sheet !== null && this.copiedTabs.has(edit.sheet)
    return edits.filter((edit) => !isCopied(edit))
  }

  commit = async (): Promise<void> => {
    const edits = this.changedStores()
    if (edits.length) void this.send(edits)
    if (!this.isActing) return
    this.isActing = false
    const memo = this.memoOf(this.options.getSelection())
    await this.ask((n) => ({ kind: 'finish', n, memo }))
  }

  arrange(change: LineChange, _showNow: () => void, shown: () => void): void {
    const edit = lineEdit(change, this.lists)
    if (!edit) return
    void this.send([edit])
    this.arranged.push(shown)
    void this.commit()
  }

  sort({ sheet, rect, col, dir }: SortRequest): boolean {
    const tab = this.lists.named(sheet)
    const key = tab?.cols.at(col)
    if (!tab || !key) return false
    const rows = tab.rows.between(rect.r0, rect.r1)
    const cols = tab.cols.between(rect.c0, rect.c1)
    void this.send([{ op: 'sort', sheet: tab.id, rows, cols, by: [{ col: key, direction: dir }] }])
    void this.commit()
    return true
  }

  moveCells(from: Rect & { sheet: string }, to: CellPos & { sheet: string }): boolean {
    const area = this.areaOf(from)
    const tab = this.lists.named(to.sheet)
    const [row, col] = [tab?.rows.at(to.row), tab?.cols.at(to.col)]
    if (!area || !tab || !row || !col) return false
    void this.send([{ op: 'moveCells', from: area, to: { sheet: tab.id, row, col } }])
    void this.options.client.refresh()
    return true
  }

  private areaOf({ sheet, r0, c0, r1, c1 }: Rect & { sheet: string }): CellArea | null {
    const tab = this.lists.named(sheet)
    return (
      (tab && { sheet: tab.id, rows: tab.rows.between(r0, r1), cols: tab.cols.between(c0, c1) }) ??
      null
    )
  }

  copy(source: Rect & { sheet: string }): void {
    const area = this.areaOf(source)
    if (area) this.options.post({ kind: 'copy', area })
  }

  async copied(): Promise<CopiedArea | null> {
    const copied = await new Promise<CopiedCells | null>((resolve) => {
      this.copies.push(resolve)
      this.options.post({ kind: 'copied' })
    })
    const tab = copied && this.lists.tab(copied.area.sheet)
    const [r0, c0] = [copied?.area.rows[0], copied?.area.cols[0]]
    if (!copied || !tab || !r0 || !c0) return null
    const [top, left] = [tab.rows.pos(`${r0[0]}.${r0[1]}`), tab.cols.pos(`${c0[0]}.${c0[1]}`)]
    const [height, width] = [copied.texts.length, copied.texts[0]?.length ?? 0]
    const rect = { r0: top, c0: left, r1: top + height - 1, c1: left + width - 1 }
    return { rect, inputs: copied.texts }
  }

  localOnly = <Result>(fn: () => Result): Result => {
    const outer = this.localWrites
    this.localWrites = []
    try {
      return fn()
    } finally {
      this.showPivot(this.localWrites)
      this.localWrites = outer
    }
  }

  private showPivot(commands: readonly NonBatchCommand[]): void {
    const cells = commands.flatMap((command) =>
      command.type === 'setInput' ? [command.payload] : [],
    )
    const first = commands[0]
    if (!first || !('sheet' in first.payload)) return
    const { sheet } = first.payload
    const top = Math.min(...cells.map(({ row }) => row))
    const left = Math.min(...cells.map(({ col }) => col))
    const pivots = this.options.stores.pivot?.list() ?? []
    const pivot =
      pivots.find(
        ({ outputSheet, anchorRow, anchorCol }) =>
          outputSheet === sheet && anchorRow === top - 1 && anchorCol === left - 1,
      ) ?? pivots.find(({ outputSheet }) => outputSheet === sheet && !cells.length)
    if (!pivot) return
    const table: string[][] = []
    for (const { row, col, input } of cells) (table[row - top] ??= [])[col - left] = input
    const full = Array.from(table, (values) => Array.from(values ?? [], (value) => value ?? ''))
    this.options.post({ kind: 'pivot', id: pivot.id, table: full })
  }

  undo = (): Promise<UndoResult> => this.again('undo')
  redo = (): Promise<UndoResult> => this.again('redo')

  private async again(which: 'undo' | 'redo'): Promise<UndoResult> {
    await this.commit()
    const result = await this.ask((n) => ({ kind: 'again', n, which }))
    if (result.state !== 'shown' && result.state !== 'pending') return { done: false }
    await this.options.client.refresh()
    return { done: true, selection: this.selectionAt(isMemo(result.memo) ? result.memo : null) }
  }

  private memoOf(selection: Selection | null): Memo | null {
    const tab = selection && this.lists.named(selection.sheet)
    const range = tab && idsOf(tab, selection)
    return tab && range ? { sheet: tab.id, range } : null
  }

  private selectionAt(memo: Memo | null): Selection | null {
    const tab = memo ? this.lists.tab(memo.sheet) : undefined
    const rect = memo && tab && rectOf(tab, memo.range)
    return rect && tab ? { sheet: tab.name, ...rect } : null
  }

  setDayFirst(isDayFirst: boolean): void {
    const value = { order: isDayFirst ? ('dmy' as const) : ('mdy' as const) }
    void this.send([{ op: 'put', sheet: null, type: 'dateOrder', id: 'dateOrder', value }])
    void this.commit()
    this.isDayFirst = isDayFirst
    this.events?.dateOrder()
  }

  people(me: string, person: (user: string) => Person): ReturnType<typeof readPresence> {
    return peopleHere(this.options.presence, me, person, ({ selection: held }) => {
      if (!held) return null
      const { sheet, row, col, lastRow, lastCol } = held
      const selection = this.selectionAt({ sheet, range: [row, col, lastRow, lastCol] })
      return selection && { selection, moveKey: JSON.stringify(held) }
    })
  }

  shareSelection(selection: Selection | null): void {
    this.selected = this.memoOf(selection)
    const [row, col, lastRow, lastCol] = this.selected?.range ?? []
    const isWhole = this.selected && row && col && lastRow && lastCol
    const { sheet = '' } = this.selected ?? {}
    this.options.presence.select(isWhole ? { sheet, row, col, lastRow, lastCol } : null)
  }

  sharedSelection(): Selection | null {
    return this.selectionAt(this.selected)
  }

  typedInputs(): null {
    return null
  }

  docState(): Promise<Uint8Array> {
    return new Promise((resolve) => {
      this.contents.push(resolve)
      this.options.post({ kind: 'contents' })
    })
  }

  async restore(version: number): Promise<RestoreNotice> {
    const rev = await this.options.prepareVersion(version).catch(() => null)
    if (rev === null) return { isRestored: false, message: __('The version was not restored') }
    const result = await this.send([{ op: 'load', rev }])
    await this.commit()
    return result.state === 'refused'
      ? { isRestored: false, message: noticeText(result.notice) }
      : { isRestored: true, message: __('Version restored') }
  }

  async flush(): Promise<void> {
    this.options.post({ kind: 'send' })
    const until = Date.now() + SAVING_MS
    while (this.canStillSave() && Date.now() < until)
      await new Promise((resolve) => setTimeout(resolve, 50))
  }

  private canStillSave(): boolean {
    return this.session.saving !== 'saved' && this.session.trouble === null
  }

  async loseAccess(): Promise<void> {
    this.options.post({ kind: 'access' })
  }

  async regainAccess(): Promise<void> {
    this.options.post({ kind: 'access' })
  }

  async close(): Promise<void> {
    this.options.post({ kind: 'close' })
    this.options.close()
  }

  private show(shown: Shown): void {
    const unsaid = this.changedStores()
    if (unsaid.length) void this.send(unsaid)
    void this.options.client.refresh()
    if (!shown.isLayout && shown.seen < this.sent) {
      this.options.post({ kind: 'show', tabs: shown.tabs.map(({ id }) => id) })
      return
    }
    const names = this.lists.live().map(({ name }) => name)
    this.apply(shown)
    const now = this.lists.live().map(({ name }) => name)
    const change: RemoteChange = {
      cells: shown.hasNewValues,
      sheets: names.join('\n') !== now.join('\n'),
      stores: [...STORE_NAMES],
    }
    this.events?.remote(change)
    if (!shown.isLayout) return
    for (const tell of this.arranged.splice(0)) tell()
  }

  private apply({ lists, tabs, names, dateOrder }: Shown): void {
    const { stores } = this.options
    const before = this.lists
    if (lists) this.lists = new Lists(lists)
    this.copiedTabs.clear()
    for (const { id, name } of before.live()) {
      const now = this.lists.tab(id)?.name
      if (now === undefined) stores.formats.deleteSheet(name)
      else if (now !== name) stores.formats.renameSheet(name, now)
    }
    const states = tabs.flatMap((state) => {
      const tab = this.lists.tab(state.id)
      return tab ? [{ ...state, tab }] : []
    })
    for (const state of states) {
      this.edits.ids.remember(state.id, state.objects)
      if (state.looks) stores.formats.load(state.tab.name, this.withPivots(state))
    }
    writeObjects(stores, this.lists, states)
    stores.namedRanges?.restore({ entries: entriesOf(names) })
    this.edits.settle(this.lists)
    const isDayFirst = dateOrder === 'dmy'
    if (isDayFirst === this.isDayFirst) return
    this.isDayFirst = isDayFirst
    this.events?.dateOrder()
  }

  private withPivots(state: TabShown & { tab: Tab }): FormatSheet {
    const { stores } = this.options
    const next = formatsOf(state.tab, state)
    for (const { outputSheet, _extent } of stores.pivot?.list() ?? []) {
      if (outputSheet !== state.tab.name || !_extent) continue
      for (let row = _extent.r0; row <= _extent.r1; row++)
        for (let col = _extent.c0; col <= _extent.c1; col++) {
          const id = cellId(row, col)
          const look = stores.formats.getCellFormat(id, outputSheet)
          if (Object.keys(look).length) next.cells[id] = look
        }
    }
    return next
  }
}

function entriesOf(names: Shown['names']): Record<string, NamedRange> {
  const entries: Record<string, NamedRange> = {}
  for (const { name, formula } of names) {
    const source = readSource(formula, '')
    if (source?.sheet && parseCellId(source.range.split(':')[0] ?? ''))
      entries[name.toLowerCase()] = { name, ...source }
  }
  return entries
}
