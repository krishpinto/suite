import { toast } from 'frappe-ui'

import type { RemoteChange } from '../../collab/glue'
import type { Banner } from '../../collab/messages'
import type { readPresence } from '../../collab/presence'
import type { RestoreNotice } from '../../collab/restore'
import type { Selection } from '../../collab/selection'
import type { SheetSync, SyncEvents, SyncStatus } from '../../collab/sheet-sync'
import { STORE_NAMES } from '../../collab/stores'
import type { UndoResult } from '../../collab/undo'
import type { WorkbookClient } from '../../core/client'
import { validateCommand, type NonBatchCommand } from '../../core/commands'
import type { Format, FormatSheet } from '../../engine/formats'
import type { NamedRange } from '../../engine/named-ranges'
import { cellId, parseCellId } from '../../utils/cells'
import { Lists, type Tab } from '../lists'
import { noticeText, troubleText } from '../session/notices'
import type { EditResult, SessionStatus } from '../session/types'
import type { CellRange, HeldLine, Style } from '../steps'
import { commandEdits, joined } from './commands'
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
  shown: Shown
  status: SessionStatus
  close: () => void
}

const CLOSED: ReadonlySet<string> = new Set(['lost-edit', 'lost-read', 'too-many-cells'])
const CAN_RELOAD: ReadonlySet<string> = new Set([
  'moved',
  'new-version',
  'other-user',
  'stale-session',
])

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
  private localWrites: NonBatchCommand[] | null = null
  isDayFirst = false

  constructor(private readonly options: EditorSyncOptions) {
    this.session = options.status
    this.edits = new StoreEdits(options.stores)
    this.apply(options.shown)
  }

  get status(): SyncStatus {
    const { canEdit, saving, unsent, isKeptOnDevice, trouble } = this.session
    const isClosed = !canEdit && (trouble === null || CLOSED.has(trouble))
    const paused = isClosed ? 'closed' : 'paused'
    return {
      saveState: ({ saved: 'clean', saving: 'saving', unsent: 'unsaved' } as const)[saving],
      editingState: canEdit ? 'editing' : paused,
      banner: this.banner(),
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
    return () => (this.events = null)
  }

  heard(message: FromWorker): void {
    if (message.kind === 'done') {
      this.waiting.get(message.n)?.(message.result)
      this.waiting.delete(message.n)
      if (message.result.state === 'refused') toast.info(noticeText(message.result.notice))
    } else if (message.kind === 'shown') this.show(message.shown)
    else if (message.kind === 'recalculated') void this.options.client.refresh()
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

  commit = async (): Promise<void> => {
    const edits = this.edits.take(this.lists)
    if (edits.length) void this.send(edits)
    if (!this.isActing) return
    this.isActing = false
    const memo = this.memoOf(this.options.getSelection())
    await this.ask((n) => ({ kind: 'finish', n, memo }))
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
  }

  people(): ReturnType<typeof readPresence> {
    return { users: [], cursors: new Map() }
  }

  shareSelection(selection: Selection | null): void {
    this.selected = this.memoOf(selection)
  }

  sharedSelection(): Selection | null {
    return this.selectionAt(this.selected)
  }

  typedInputs(): null {
    return null
  }

  docState(): Uint8Array {
    return new Uint8Array()
  }

  async restore(): Promise<RestoreNotice> {
    return { isRestored: false, message: '' }
  }

  async flush(): Promise<void> {
    this.options.post({ kind: 'send' })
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
    const unsaid = this.edits.take(this.lists)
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
  }

  private apply({ lists, tabs, names, dateOrder }: Shown): void {
    const { stores } = this.options
    const before = this.lists
    if (lists) this.lists = new Lists(lists)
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
