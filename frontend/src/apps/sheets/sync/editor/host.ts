import { DEFAULT_TOTAL_COLS, DEFAULT_TOTAL_ROWS } from '../../core/view-model'
import { bytesIn, createWorkerHost } from '../../core/worker'
import type { SavedCopy } from '../copy'
import { fromRuns, toRuns, type Run } from '../ids'
import { Lists } from '../lists'
import type {
  Edit,
  EditResult,
  OpenSheet,
  SessionHost,
  SheetSession,
  SheetUpdate,
  SyncAnswer,
} from '../session/types'
import type { Step, Style } from '../steps'
import type { SharedWorkbook } from '../workbook'
import type { FromWorker, PageEdit, Shown, TabShown, ToWorker } from './messages'
import { readsOf } from './reads'
import { changesSince, openVersion } from './storedVersion'
import { UsedCells } from './usedCells'

type Post = (message: FromWorker, transfer?: Transferable[]) => void
type TabStep = Edit & { op: 'tab' }

const CHANGES_LOOKS: ReadonlySet<string> = new Set(['format', 'sort', 'restore', 'load'])

function tabStep(edit: TabStep, lists: Lists): Step {
  if (edit.do === 'rename') return { ...edit, was: lists.tab(edit.sheet)?.name ?? '' }
  return edit
}

export class SyncHost {
  private readonly client = createWorkerHost(() => readsOf(() => this.source()))
  private readonly answers = new Map<number, (answer: SyncAnswer) => void>()
  private readonly failures = new Map<number, (error: Error) => void>()
  private readonly tabIds = new Map<string, string>()
  private readonly used = new UsedCells()
  private readonly pivots = new Map<string, string[][]>()
  private session: SheetSession | null = null
  private waitingTabs: TabStep[] = []
  private version = 1
  private seen = 0
  private requests = 0
  private isActing = false
  private isEditing = false

  constructor(
    private readonly post: Post,
    private readonly open: OpenSheet,
  ) {}

  async handle(message: ToWorker): Promise<void> {
    if (message.kind === 'open') await this.start(message.host)
    else if (message.kind === 'openVersion') await this.startVersion(message.bytes)
    else if (message.kind === 'compare') {
      const now: SavedCopy = JSON.parse(new TextDecoder().decode(message.now))
      this.post({ kind: 'compared', cells: await changesSince(message.bytes, now) })
    } else if (message.kind === 'answer') this.answered(message.n, message.answer)
    else if (this.session) await this.run(this.session, message)
  }

  private async start(page: Pick<SessionHost, 'node' | 'user'>): Promise<void> {
    const opened = await this.open({
      ...page,
      request: (request) =>
        new Promise((resolve, reject) => {
          const n = ++this.requests
          this.answers.set(n, resolve)
          this.failures.set(n, reject)
          this.post({ kind: 'request', n, request })
        }),
      joinRooms: (rooms) => this.post({ kind: 'rooms', rooms }),
    }).catch((error: unknown) => this.failed(error))
    if (opened?.state === 'old') this.post({ kind: 'old' })
    if (opened?.state === 'open') this.use(opened.session)
  }

  private async startVersion(bytes: Uint8Array<ArrayBuffer>): Promise<void> {
    const session = await openVersion(bytes).catch((error: unknown) => this.failed(error))
    if (session) this.use(session)
  }

  private failed(error: unknown): void {
    const field = (name: string) =>
      error && typeof error === 'object' ? Reflect.get(error, name) : undefined
    const [status, reason] = [field('status'), field('reason')]
    this.post({
      kind: 'failed',
      message: error instanceof Error ? error.message : String(error),
      status: typeof status === 'number' ? status : null,
      reason: typeof reason === 'string' ? reason : null,
    })
  }

  private use(session: SheetSession): void {
    this.session = session
    session.listen({
      updated: (update) => this.updated(session, update),
      recalculated: () => {
        this.version++
        this.post({ kind: 'recalculated' })
      },
      reopened: () => {
        this.used.forget()
        this.show(this.everything(session))
      },
      noticed: (notice) => {
        this.used.forget()
        this.post({ kind: 'notice', notice })
      },
      statusChanged: (status) => {
        if (!status.unsent && this.waitingTabs.length) {
          this.waitingTabs = []
          this.show(this.everything(session))
        }
        this.post({ kind: 'status', status })
      },
    })
    this.post({ kind: 'opened', shown: this.everything(session), status: session.status })
  }

  private answered(n: number, answer: SyncAnswer | null): void {
    if (answer) this.answers.get(n)?.(answer)
    else this.failures.get(n)?.(new Error('offline'))
    this.answers.delete(n)
    this.failures.delete(n)
  }

  private async run(
    session: SheetSession,
    message: Exclude<ToWorker, { kind: 'open' | 'openVersion' | 'compare' | 'answer' }>,
  ): Promise<void> {
    switch (message.kind) {
      case 'client': {
        const response = this.client.handle(message.message)
        this.post({ kind: 'client', message: response }, bytesIn(response))
        return
      }
      case 'edit':
        this.seen = message.n
        this.done(message.n, this.edit(session, message.edits))
        return
      case 'finish': {
        this.seen = message.n
        if (!this.isActing) return this.done(message.n, { state: 'nothing' })
        this.isActing = false
        return this.done(
          message.n,
          this.ownWork(() => session.finish(message.memo)),
        )
      }
      case 'cancel':
        this.seen = message.n
        this.isActing = false
        session.cancel()
        return this.done(message.n, { state: 'nothing' })
      case 'again':
        this.seen = message.n
        return this.done(message.n, session[message.which]())
      case 'show':
        return this.show(this.shown(session, message.tabs, { looks: message.tabs }))
      case 'pivot':
        if (message.table) this.pivots.set(message.id, message.table)
        else this.pivots.delete(message.id)
        session.workbook.showPivot(message.id, message.table ?? [])
        session.workbook.evaluate()
        this.version++
        return this.post({ kind: 'recalculated' })
      case 'copy':
        return session.copy(message.area)
      case 'copied':
        return this.post({ kind: 'copied', copied: session.copied() })
      case 'contents': {
        const text = JSON.stringify(session.workbook.save(0))
        const bytes = new TextEncoder().encode(text)
        return this.post({ kind: 'contents', bytes }, [bytes.buffer])
      }
      case 'heard':
        return session.heard(message.event)
      case 'access':
        return session.accessChanged()
      case 'send':
        return session.sendNow()
      case 'close':
        await session.close()
        return this.post({ kind: 'closed' })
    }
  }

  private done(n: number, result: EditResult): void {
    this.post({ kind: 'done', n, result })
  }

  private ownWork<Result>(work: () => Result): Result {
    this.isEditing = true
    try {
      return work()
    } finally {
      this.isEditing = false
    }
  }

  private edit(session: SheetSession, edits: readonly PageEdit[]): EditResult {
    const before = this.waitingTabs.length
    const real = edits.flatMap((edit) => this.realEdits(session, edit))
    if (!real.length) return { state: 'nothing' }
    if (!this.isActing) session.begin()
    this.isActing = true
    const result = this.ownWork(() => session.edit(real))
    if (result.state !== 'refused') return result
    this.waitingTabs.length = before
    this.show(this.everything(session))
    return result
  }

  private idOf(session: SheetSession, id: string): string {
    if (!id.startsWith('new:')) return id
    const known = this.tabIds.get(id)
    if (known) return known
    const run = session.newIds(1)
    const made = run ? `${run[0]}.${run[1]}` : id
    this.tabIds.set(id, made)
    return made
  }

  private realEdits(session: SheetSession, edit: PageEdit): Edit[] {
    const { workbook } = session
    if ('sheet' in edit && edit.sheet !== null)
      edit = { ...edit, sheet: this.idOf(session, edit.sheet) }
    switch (edit.op) {
      case 'clear': {
        const rows = new Set(fromRuns(edit.rows))
        const cells = [...workbook.filled(edit.sheet, { axis: 'col', ids: edit.cols })].flatMap(
          ([row, col]) => (rows.has(row) ? [{ row, col, text: '' }] : []),
        )
        return cells.length ? [{ op: 'set', sheet: edit.sheet, cells }] : []
      }
      case 'numFmt': {
        const { sheet, row, col } = edit
        const text = workbook.cellText(sheet, row, col) ?? ''
        const numFmt = edit.numFmt === 'general' ? '' : edit.numFmt
        return [{ op: 'set', sheet, cells: [{ row, col, text, numFmt }] }]
      }
      case 'addLines':
        return this.addedLines(session, edit)
      case 'tab': {
        const step =
          edit.do === 'duplicate' ? { ...edit, from: this.idOf(session, edit.from) } : edit
        this.waitingTabs.push(step)
        return [step]
      }
      case 'put':
        return edit.type === 'extent' && !this.isWider(workbook, edit) ? [] : [edit]
      default:
        return [edit]
    }
  }

  private isWider(workbook: SharedWorkbook, { sheet, value }: Edit & { op: 'put' }): boolean {
    const tab = sheet === null ? undefined : workbook.lists.tab(sheet)
    if (!tab || !value || !('rows' in value)) return false
    const [rows, cols] = [Number(value.rows), Number(value.cols)]
    let [lastRow, lastCol] = [DEFAULT_TOTAL_ROWS, DEFAULT_TOTAL_COLS]
    for (const [r, c] of workbook.filled(tab.id)) {
      lastRow = Math.max(lastRow, tab.rows.pos(r) + 1)
      lastCol = Math.max(lastCol, tab.cols.pos(c) + 1)
    }
    return rows > lastRow || cols > lastCol
  }

  private addedLines(
    session: SheetSession,
    { sheet, axis, count, before, like, numberFormats }: PageEdit & { op: 'addLines' },
  ): Edit[] {
    const ids = session.newIds(count) ?? [0, 0, count]
    const edits: Edit[] = [{ op: 'insert', sheet, axis, ids, before }]
    const format = (across: string | null, look: Style) => {
      const { hyperlink: _link, num_fmt: _numFmt, ...set } = look
      const other = across === null ? null : toRuns([across])
      const range: [Run[] | null, Run[] | null] = axis === 'row' ? [[ids], other] : [other, [ids]]
      if (Object.keys(set).length) edits.push({ op: 'format', sheet, ranges: [range], set })
    }
    const looks = like === null ? null : session.workbook.looks(sheet)
    const line = (axis === 'row' ? looks?.rows : looks?.cols)?.find(([id]) => id === like)
    if (line?.[1]) format(null, line[1])
    for (const [r, c, look] of looks?.cells ?? [])
      if ((axis === 'row' ? r : c) === like) format(axis === 'row' ? c : r, look)
    for (const [across, numberFormat] of numberFormats) format(across, { numberFormat })
    return edits
  }

  private source() {
    if (!this.session) throw new Error('The spreadsheet is not open')
    const { workbook } = this.session
    const { version } = this
    const { used, pivotCells } = this
    return { workbook, version, used, pivotCells, lists: this.lists(this.session) }
  }

  private readonly pivotCells = (tabId: string): [row: number, col: number][] => {
    const workbook = this.session?.workbook
    const tab = workbook?.lists.tab(tabId)
    if (!workbook || !tab || !this.pivots.size) return []
    return workbook.objects(tabId).flatMap(([id, , { range }]) => {
      const [top, left] = range ? [tab.rows.pos(range[0]), tab.cols.pos(range[1])] : [-1, -1]
      return (this.pivots.get(id) ?? []).flatMap((values, i) =>
        values.flatMap((value, j): [number, number][] => {
          const [r, c] = [tab.rows.at(top + i), tab.cols.at(left + j)]
          const isTyped = r && c ? workbook.cellText(tabId, r, c) : 'none'
          return value === '' || isTyped ? [] : [[top + i, left + j]]
        }),
      )
    })
  }

  private lists({ workbook }: SheetSession): Lists {
    if (!this.waitingTabs.length) return workbook.lists
    const lists = workbook.lists.clone()
    for (const edit of this.waitingTabs) lists.apply(tabStep(edit, lists))
    return lists
  }

  private updated(session: SheetSession, update: SheetUpdate): void {
    this.version++
    this.used.follow(session.workbook, update.steps)
    const tabSteps = update.steps.filter((step) => step.op === 'tab')
    if (update.from === 'self')
      this.waitingTabs = this.waitingTabs.filter(
        (edit) => !tabSteps.some((step) => step.sheet === edit.sheet && step.do === edit.do),
      )
    const hasPivots = update.steps.some((step) => step.op === 'put' && step.type === 'pivot')
    if (hasPivots || update.isLayout) queueMicrotask(() => this.showPivots(session))
    if (update.from === 'self' && this.isEditing && !update.isLayout) return
    const named = update.steps.flatMap((step) => ('sheet' in step && step.sheet) || [])
    const tabs = update.tabs === 'all' ? session.workbook.lists.live().map(({ id }) => id) : named
    const looks =
      update.isLayout || update.steps.some(({ op }) => CHANGES_LOOKS.has(op)) ? tabs : []
    const isWhole = update.isLayout || update.tabs === 'all'
    this.show({
      ...this.shown(session, isWhole ? null : tabs, { looks }),
      isLayout: isWhole,
      hasNewValues: isWhole || update.steps.some(({ op }) => op === 'set' || op === 'paste'),
    })
  }

  private showPivots(session: SheetSession): void {
    if (!this.pivots.size) return
    for (const [id, table] of this.pivots) session.workbook.showPivot(id, table)
    session.workbook.evaluate()
    this.version++
    this.post({ kind: 'recalculated' })
  }

  private everything(session: SheetSession): Shown {
    const looks = session.workbook.lists.live().map(({ id }) => id)
    return { ...this.shown(session, null, { looks }), isLayout: true, hasNewValues: true }
  }

  private shown(
    session: SheetSession,
    only: string[] | null,
    { looks }: { looks: string[] },
  ): Shown {
    const { workbook } = session
    const ids = only ?? workbook.lists.live().map(({ id }) => id)
    const tabs = [...new Set(ids)].flatMap((id): TabShown[] => {
      const look = workbook.looks(id)
      if (!look) return []
      const { cells, rows, cols } = look
      const isRestyled = looks.includes(id)
      return [
        { id, objects: workbook.objects(id), rows, cols, looks: isRestyled ? [...cells] : null },
      ]
    })
    return {
      seen: this.seen,
      isLayout: false,
      hasNewValues: false,
      lists: this.lists(session).toJSON(),
      tabs,
      names: workbook.names().map(({ name, formula }) => ({ name, formula })),
      dateOrder: workbook.savedDateOrder,
    }
  }

  private show(shown: Shown): void {
    this.post({ kind: 'shown', shown })
  }
}
