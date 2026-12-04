import type { SavedCopy } from '../copy'
import { fromRuns, type Run } from '../ids'
import { Lists, type TabLines } from '../lists'
import { fromIds, isFormula } from '../refs'
import type { Change, Step } from '../steps'
import { SharedWorkbook, type StepResult } from '../workbook'
import { composeSteps, shownSteps } from './compose'
import { toForm } from './edits'
import {
  boxIn,
  changesLists,
  follow,
  isHiddenBy,
  isWrite,
  listsAfter,
  movesForms,
  sheetOf,
  touch,
  undoForm,
  waitsForServer,
  type FormStep,
  type SavedChange,
} from './forms'
import type { CellPlace, Edit, NoticeKind, SheetUpdate } from './types'

export interface Sender {
  sid: string
  browser: number | null
}

export interface Unsent {
  from: Sender
  seq: number
  kind: 'edit' | 'undo' | 'redo'
  form: FormStep[]
  tries: number
  seen: number
  undoes?: number
  isSent?: boolean
  memo?: unknown
}

export interface LandedText {
  rev: number
  sheet: string
  r: string
  c: string
  action: string
}

export interface StoredUnsent {
  unsent: Unsent
  rev: number
}

export interface SavedWork {
  rev: number
  lists: TabLines[]
  texts: LandedText[]
  textsRev: number
  unsent: StoredUnsent[]
}

export interface PushedChange {
  seq: number
  tries: number
  change: Change
}

export interface Told {
  kind: NoticeKind
  action: string
  cells: CellPlace[]
  unsent?: Unsent
}

interface Done {
  unsent: Unsent | null
  form: FormStep[]
  rev: number
  memo: unknown
}

interface Shown {
  steps: Step[]
  results: StepResult[]
  takeBack: () => void
}

export interface ReplicaOptions {
  copy: SavedCopy
  copies: ReadonlyMap<number, SavedCopy>
  apply: number
  own: Sender
  senders?: readonly Sender[]
  badRev?: number
  tell(told: Told): void
  updated(update: SheetUpdate): void
}

export type Made = { state: 'shown' | 'pending'; unsent: Unsent } | { state: 'nothing' }

const LANDED_TEXTS = 400
const PUSHED_CHANGES = 48
const PUSHED_CELLS = 20_000
const TRIES_MAX = 30
const NOTHING: Made = { state: 'nothing' }

export const actionOf = ({ from, seq }: Pick<Unsent, 'from' | 'seq'>) => `${from.sid}:${seq}`

const isLayout = (unsent: Unsent) => unsent.form.some(waitsForServer)
const goesAlone = ({ form }: Unsent) =>
  form.some((step) => step.op === 'sort' || step.op === 'unsort' || 'if_empty' in step)
const cellCount = ({ form }: Unsent) => {
  let count = 0
  for (const step of form) count += isWrite(step) ? step.cells.length : 1
  return count
}

export class Replica {
  readonly workbook: SharedWorkbook
  readonly unsent: Unsent[] = []
  rev: number
  needRev = 0
  isOutdated = false
  hasFailed = false
  private open: Unsent | null = null
  private readonly wanted: ('undo' | 'redo')[] = []
  private lastSeq = 0
  private lastId = 0
  private isApplying = false
  private listsThen: Lists
  private undone: Done[] = []
  private done: Done[] = []
  private texts: LandedText[] = []
  private landed: { rev: number; action: string }[] = []
  private readonly waiting = new Map<number, SavedChange>()
  private readonly voided = new Set<number>()
  private readonly shown = new Map<Unsent, Shown[]>()
  readonly touchedAt = new Map<string, number>()
  private readonly senders: Sender[]

  constructor(private readonly options: ReplicaOptions) {
    const { copy, copies } = options
    this.senders = [options.own, ...(options.senders ?? [])]
    this.workbook = new SharedWorkbook(copy, (rev) => {
      const found = copies.get(rev)
      if (!found) throw new Error(`No saved copy at ${rev}`)
      return found
    })
    this.rev = copy.head.rev
    this.listsThen = this.workbook.lists
  }

  get isStuck(): boolean {
    return this.isOutdated || this.hasFailed
  }

  get canUndo(): boolean {
    return this.done.length > 0
  }

  get canRedo(): boolean {
    return this.undone.length > 0
  }

  get missingCopy(): number | null {
    const next = this.waiting.get(this.rev + 1)
    for (const step of next?.change.ops ?? [])
      if (step.op === 'load' && !this.options.copies.has(step.rev)) return step.rev
    return null
  }

  get isBehind(): boolean {
    return this.rev < this.needRev
  }

  private oldTabs = (rev: number): TabLines[] => this.options.copies.get(rev)?.head.tabs ?? []

  newIds(count: number): Run | null {
    const { browser } = this.options.own
    if (browser === null) return null
    const first = this.lastId + 1
    this.lastId += count
    return [browser, first, count]
  }

  begin(): void {
    this.open ??= this.add('edit', [])
  }

  finish(memo?: unknown): Made {
    const { open } = this
    this.open = null
    if (!open) return NOTHING
    if (!open.form.length) {
      this.remove(open)
      return NOTHING
    }
    open.memo = memo
    this.remember(open)
    return this.stateOf(open)
  }

  cancel(): Made {
    const { open } = this
    this.open = null
    if (open) this.remove(open)
    return NOTHING
  }

  edit(edits: readonly Edit[], memo?: unknown): Made {
    const form = toForm(edits, this.workbook)
    if (!form.length) return NOTHING
    if (!this.open) {
      const unsent = this.add('edit', form)
      unsent.memo = memo
      this.remember(unsent)
      this.tellShown(unsent)
      return this.stateOf(unsent)
    }
    this.open.form.push(...structuredClone(form))
    this.show(this.open, form)
    const steps = this.shown.get(this.open)?.at(-1)?.steps
    if (steps) this.options.updated(updateOf(steps, 'self'))
    return this.stateOf(this.open)
  }

  private stateOf(unsent: Unsent): Made {
    if (!this.unsent.includes(unsent)) return NOTHING
    return { state: this.shown.has(unsent) ? 'shown' : 'pending', unsent }
  }

  private tellShown(unsent: Unsent): void {
    const steps = (this.shown.get(unsent) ?? []).flatMap((part) => part.steps)
    if (steps.length) this.options.updated(updateOf(steps, 'self'))
  }

  private add(kind: Unsent['kind'], form: FormStep[], undoes?: number): Unsent {
    const from = this.options.own
    const unsent: Unsent = { from, seq: ++this.lastSeq, kind, form, tries: 0, seen: this.rev }
    if (undoes !== undefined) unsent.undoes = undoes
    this.unsent.push(unsent)
    this.show(unsent)
    return unsent
  }

  private remember(unsent: Unsent): void {
    if (!this.unsent.includes(unsent)) return
    if (unsent.kind === 'edit') this.undone = []
    const stack = unsent.kind === 'undo' ? this.undone : this.done
    stack.push({ unsent, form: [], rev: 0, memo: unsent.memo })
  }

  next(kind: 'undo' | 'redo'): FormStep[] {
    const last = (kind === 'undo' ? this.done : this.undone).at(-1)
    return last?.unsent?.form ?? last?.form ?? []
  }

  get sender(): Sender {
    return this.options.own
  }

  evaluate(): void {
    if (!this.isStuck) this.workbook.evaluate()
  }

  knows({ sid }: Sender): boolean {
    return this.senders.some((sender) => sender.sid === sid)
  }

  undo(): Made {
    return this.again('undo', this.done)
  }

  redo(): Made {
    return this.again('redo', this.undone)
  }

  private again(kind: 'undo' | 'redo', stack: Done[]): Made {
    this.finish()
    const last = stack.at(-1)
    if (!last) return NOTHING
    const { unsent } = last
    const shown = unsent && this.shown.get(unsent)
    if (unsent && !shown) {
      this.wanted.push(kind)
      return { state: 'pending', unsent }
    }
    stack.pop()
    const form = unsent
      ? (shown ?? []).toReversed().flatMap(({ steps, results }) => this.undoOf(steps, results))
      : last.form
    if (!form.length) return this.again(kind, stack)
    const made = this.add(kind, form, unsent ? undefined : last.rev)
    made.memo = last.memo
    this.remember(made)
    this.tellShown(made)
    return this.stateOf(made)
  }

  private undoOf(steps: readonly Step[], results: readonly StepResult[]): FormStep[] {
    return undoForm(steps, results, this.rev, this.workbook.lists)
  }

  private show(unsent: Unsent, part: FormStep[] = unsent.form): void {
    if (this.isApplying || this.isStuck) return
    const at = this.unsent.indexOf(unsent)
    const isHeld = this.unsent
      .slice(0, at + 1)
      .some(
        (earlier) =>
          isLayout(earlier) &&
          (earlier === unsent ||
            earlier.form.some((step) => step.op === 'load' || this.meet(step, part))),
      )
    if (isHeld) {
      this.takeBack(unsent)
      return
    }
    const steps = shownSteps(part, unsent.kind !== 'edit', this.workbook.lists)
    if (!steps.length) return
    try {
      const { results, takeBack } = this.workbook.try(steps)
      const parts = this.shown.get(unsent) ?? []
      this.shown.set(unsent, [...parts, { steps, results, takeBack }])
    } catch {
      this.drop(unsent, 'refused')
    }
  }

  private meet(step: FormStep, part: FormStep[]): boolean {
    const sheet = sheetOf(step)
    return part.some((other) => sheetOf(other) === sheet)
  }

  private takeBack(unsent: Unsent): void {
    for (const { takeBack } of (this.shown.get(unsent) ?? []).toReversed()) takeBack()
    this.shown.delete(unsent)
  }

  private takeBackFrom(first: number): void {
    for (let i = this.unsent.length - 1; i >= first; i--) {
      const unsent = this.unsent[i]
      if (unsent) this.takeBack(unsent)
    }
  }

  private showFrom(first: number): void {
    for (const unsent of this.unsent.slice(first)) this.show(unsent)
  }

  private remove(unsent: Unsent): void {
    const at = this.unsent.indexOf(unsent)
    if (at < 0) return
    if (!this.isApplying) this.takeBackFrom(at)
    this.unsent.splice(at, 1)
    if (!this.isApplying) this.showFrom(at)
    const isOther = (done: Done) => done.unsent !== unsent
    this.done = this.done.filter(isOther)
    this.undone = this.undone.filter(isOther)
  }

  private drop(unsent: Unsent, kind: NoticeKind | null): void {
    const cells = cellsOf(unsent.form)
    this.remove(unsent)
    if (kind) this.options.tell({ kind, action: actionOf(unsent), cells, unsent })
  }

  nextPush(most = PUSHED_CHANGES): { from: Sender; changes: PushedChange[] } | null {
    if (this.isStuck || this.isBehind) return null
    while (this.unsent.length) {
      const changes: PushedChange[] = []
      let first: Unsent | undefined
      let cells = 0
      for (const unsent of [...this.unsent]) {
        if (unsent === this.open || unsent.from.browser === null) break
        first ??= unsent
        const isFull = changes.length >= most || cells >= PUSHED_CELLS
        if (changes.length && (unsent.from !== first.from || goesAlone(unsent) || isFull)) break
        const composed = composeSteps(unsent.form, unsent.kind !== 'edit', this)
        if ('drop' in composed) {
          this.drop(unsent, composed.drop)
          break
        }
        if (composed.gone.length)
          this.options.tell({ kind: 'gone', action: actionOf(unsent), cells: composed.gone })
        const change: Change = { v: 1, frame: this.rev, ops: structuredClone(composed.steps) }
        if (unsent.undoes !== undefined) change.undo = unsent.undoes
        if (unsent.seen !== this.rev) change.seen = unsent.seen
        changes.push({ seq: unsent.seq, tries: unsent.tries, change })
        unsent.isSent = true
        cells += cellCount(unsent)
        if (isLayout(unsent)) break
      }
      if (changes.length && first) return { from: first.from, changes }
      if (!first || this.unsent.includes(first)) return null
    }
    return null
  }

  saved(from: Sender, seq: number): void {
    const unsent = this.find(from, seq)
    if (unsent) this.remove(unsent)
  }

  refused(from: Sender, seq: number, kind: NoticeKind | null): void {
    const unsent = this.find(from, seq)
    if (!unsent) return
    unsent.tries++
    if (kind) this.drop(unsent, kind)
    else if (unsent.tries >= TRIES_MAX) this.drop(unsent, 'refused')
  }

  find(from: Sender, seq: number): Unsent | undefined {
    return this.unsent.find((unsent) => unsent.from === from && unsent.seq === seq)
  }

  receive(changes: readonly SavedChange[], isFull: () => boolean = () => false): boolean {
    for (const saved of changes) {
      if (saved.change.voids !== undefined) this.voided.add(saved.change.voids)
      if (saved.rev > this.rev) this.waiting.set(saved.rev, saved)
    }
    if (!this.canGoOn()) return false
    const wasShown = new Set(this.shown.keys())
    this.takeBackFrom(0)
    this.isApplying = true
    const updates: SheetUpdate[] = []
    do {
      const next = this.waiting.get(this.rev + 1)
      if (!next) break
      this.waiting.delete(next.rev)
      const update = this.applyNext(next, wasShown)
      if (update) updates.push(update)
    } while (this.canGoOn() && !isFull())
    this.isApplying = false
    this.showFrom(0)
    this.askAgain()
    if (!this.open) for (const kind of this.wanted.splice(0)) this[kind]()
    for (const update of updates) this.options.updated(update)
    return this.canGoOn()
  }

  private canGoOn(): boolean {
    const isNext = this.waiting.has(this.rev + 1) && this.rev + 1 !== this.options.badRev
    return isNext && !this.isStuck && this.missingCopy === null
  }

  private askAgain(): void {
    for (const rev of this.waiting.keys()) if (rev <= this.rev) this.waiting.delete(rev)
  }

  private applyNext(saved: SavedChange, wasShown: ReadonlySet<Unsent>): SheetUpdate | null {
    const { rev, session, seq, change } = saved
    if (change.voids !== undefined || this.voided.has(rev)) {
      this.rev = rev
      return null
    }
    if (change.ops.some((step) => step.op === 'version' && step.version !== this.options.apply)) {
      this.listsThen = this.workbook.lists
      this.isOutdated = true
      return null
    }
    const isOwn = this.senders.some(({ browser }) => browser === session)
    const unsent = this.unsent.find((one) => one.from.browser === session && one.seq === seq)
    if (!isOwn) this.tellDeleted(saved, this.workbook.lists, true)
    const walk = this.walk(change.ops)
    let results: StepResult[]
    try {
      results = this.workbook.apply(change)
    } catch {
      this.hasFailed = true
      return null
    }
    this.rev = rev
    if (unsent) this.unsent.splice(this.unsent.indexOf(unsent), 1)
    if (change.ops.some((step) => step.op === 'load')) this.forgetUndo()
    for (const [i, { step, before, after }] of walk.entries())
      this.followStep(step, results[i] ?? {}, { before, after, rev: isOwn ? null : rev })
    const isWhole = !unsent || this.landedOwn(unsent, saved, results)
    if (unsent && isWhole && wasShown.has(unsent)) return null
    return updateOf(change.ops, isOwn ? 'self' : 'others')
  }

  private walk(steps: readonly Step[]) {
    let lists = this.workbook.lists
    if (steps.some(changesLists)) lists = lists.clone()
    this.listsThen = lists
    return steps.map((step) => {
      const before = lists
      lists = listsAfter(before, step, this.oldTabs)
      return { step, before, after: lists }
    })
  }

  private forgetUndo(): void {
    this.done = []
    this.undone = []
    for (const unsent of this.unsent.filter(({ kind }) => kind !== 'edit'))
      this.drop(unsent, 'cant-undo')
  }

  private forms(): FormStep[][] {
    const stacks = [...this.done, ...this.undone]
    return [...this.unsent, ...stacks].map(({ form }) => form)
  }

  private followStep(
    step: Step,
    result: StepResult,
    { before, after, rev }: { before: Lists; after: Lists; rev: number | null },
  ): void {
    if (rev !== null) {
      for (const sheet of namedTabs(step)) this.touchedAt.set(sheet, rev)
      const wrote = (result.cells ?? []).filter(({ status }) => status === 'write')
      if (wrote.length && 'sheet' in step && step.sheet !== null)
        for (const form of this.forms()) touch(form, step.sheet, wrote)
    }
    if (!movesForms(step) || result.status === 'skip' || result.status === 'stopped') return
    followTexts(this.texts, step)
    for (const form of this.forms()) follow(form, step, before, after)
  }

  private landedOwn(unsent: Unsent, { rev, change }: SavedChange, results: StepResult[]): boolean {
    const action = actionOf(unsent)
    this.landed.push({ rev, action })
    const skipped: CellPlace[] = []
    const covered: CellPlace[] = []
    let isSkipped = false
    for (const [i, step] of change.ops.entries()) {
      const result = results[i] ?? {}
      if (result.status === 'skip' || result.status === 'stopped') isSkipped = true
      if (step.op !== 'set' && step.op !== 'paste') continue
      const { sheet } = step
      const hidden = this.hiddenCells(sheet)
      for (const { r, c, status, now } of result.cells ?? []) {
        const place = { sheet, row: r, col: c }
        if (status !== 'write' && status !== 'same') skipped.push(place)
        if (status !== 'write' || now === '') continue
        this.texts.push({ rev, sheet, r, c, action })
        if (hidden(r, c)) covered.push(place)
      }
      for (const { r, c, status } of result.cut ?? [])
        if (status !== 'write' && status !== 'same')
          skipped.push({ sheet: step.cut?.sheet ?? sheet, row: r, col: c })
    }
    this.texts.splice(0, Math.max(0, this.texts.length - LANDED_TEXTS))
    const isWhole = !skipped.length && !isSkipped
    if (covered.length) this.options.tell({ kind: 'covered', action, cells: covered })
    if (!isWhole)
      this.options.tell({
        kind: unsent.kind === 'edit' ? 'changed' : 'cant-undo',
        action,
        cells: skipped,
      })
    const done = [...this.done, ...this.undone].find((one) => one.unsent === unsent)
    if (!done) return isWhole
    done.unsent = null
    done.rev = rev
    done.form = this.undoOf(change.ops, results)
    if (done.form.length) return isWhole
    this.done = this.done.filter((one) => one !== done)
    this.undone = this.undone.filter((one) => one !== done)
    return isWhole
  }

  private hiddenCells(sheet: string): (r: string, c: string) => boolean {
    const boxes = this.workbook.objects(sheet).flatMap(([, type, { range }]) => {
      const box = type === 'merge' && range ? this.workbook.range(sheet, range) : null
      return box ? [box] : []
    })
    const tab = this.workbook.lists.tab(sheet)
    if (!boxes.length || !tab) return () => false
    return (r, c) => {
      const [row, col] = [tab.rows.pos(r), tab.cols.pos(c)]
      return boxes.some((box) => isHiddenBy(box, row, col))
    }
  }

  private tellDeleted({ change }: SavedChange, lists: Lists, isHere: boolean): void {
    const seen = change.seen ?? change.frame
    const { texts, options } = this
    const found = new Map<string, { kind: NoticeKind; cells: CellPlace[] }>()
    const add = (action: string, kind: NoticeKind, cells: CellPlace[]) => {
      const held = found.get(`${kind}|${action}`) ?? { kind, cells: [] }
      found.set(`${kind}|${action}`, held)
      held.cells.push(...cells)
    }
    const has = ({ sheet, r, c }: LandedText) => !isHere || !!this.workbook.cellText(sheet, r, c)
    const placeOf = ({ sheet, r, c }: LandedText) => ({ sheet, row: r, col: c })
    for (const step of change.ops) {
      if (step.op === 'load')
        for (const { rev, action } of this.landed) if (rev > seen) add(action, 'deleted', [])
      const ids = step.op === 'delete' ? new Set(fromRuns(step.ids)) : null
      const range = step.op === 'put' && step.type === 'merge' ? step.value?.range : undefined
      const box =
        range && step.op === 'put' && step.sheet !== null && boxIn(lists, step.sheet, range)
      const isTabDeleted = step.op === 'tab' && step.do === 'delete'
      for (const text of texts) {
        const isIn = 'sheet' in step && text.sheet === step.sheet
        if (text.rev <= seen || !(isIn || step.op === 'load')) continue
        const line = step.op === 'delete' && step.axis === 'col' ? text.c : text.r
        const isDeleted = isTabDeleted || step.op === 'load' || ids?.has(line)
        const tab = box && lists.tab(text.sheet)
        const isHidden = !!tab && isHiddenBy(box, tab.rows.pos(text.r), tab.cols.pos(text.c))
        if ((isDeleted || isHidden) && has(text))
          add(text.action, isDeleted ? 'deleted' : 'covered', [placeOf(text)])
      }
    }
    for (const [key, { kind, cells }] of found)
      options.tell({ kind, action: key.slice(key.indexOf('|') + 1), cells })
  }

  get isOpen(): boolean {
    return this.open !== null
  }

  get finished(): Unsent[] {
    return this.unsent.filter((one) => one !== this.open)
  }

  get knownRev(): number {
    let rev = this.rev
    while (this.waiting.has(rev + 1)) rev++
    return rev
  }

  get landedTexts(): LandedText[] {
    return this.texts
  }

  get lists(): TabLines[] {
    return (this.isStuck ? this.listsThen : this.workbook.lists).toJSON()
  }

  save(): SavedWork {
    const { rev, lists, texts } = this
    const unsent = this.finished.map((one) => ({ unsent: one, rev }))
    return structuredClone({ rev, lists, texts, textsRev: rev, unsent })
  }

  adopt(saved: SavedWork, since: readonly SavedChange[] | null, from?: Sender): void {
    if (from) this.senders.push(from)
    const held = saved.unsent.map(({ unsent, rev }) => ({
      one: { ...unsent, from: from ?? this.senderOf(unsent.from) },
      at: rev,
    }))
    const tell = (kind: NoticeKind, unsent: Unsent) =>
      this.options.tell({ kind, action: actionOf(unsent), cells: cellsOf(unsent.form), unsent })
    if (!since) {
      for (const { one } of held) tell('too-old', one)
      return
    }
    this.receive(since)
    const texts = saved.texts.map((text) => ({ ...text }))
    const ownTexts = this.texts
    this.texts = texts
    const away: { one: Unsent; at: number }[] = []
    let lists = new Lists(saved.lists)
    for (const change of since) {
      const { rev, session, seq } = change
      if (rev > this.rev) break
      if (rev <= saved.rev || change.change.voids !== undefined) continue
      const at = held.findIndex(({ one }) => one.from.browser === session && one.seq === seq)
      const landed = at < 0 ? undefined : held.splice(at, 1)[0]?.one
      if (this.voided.has(rev)) {
        if (landed) tell('refused', landed)
        continue
      }
      const isOwn = this.senders.some(({ browser }) => browser === session)
      if (!isOwn && rev > saved.textsRev) this.tellDeleted(change, lists, false)
      if (landed) away.push({ one: landed, at: rev })
      if (change.change.ops.some((step) => step.op === 'load'))
        for (const undo of held.filter(({ one }) => one.kind !== 'edit')) {
          held.splice(held.indexOf(undo), 1)
          tell('cant-undo', undo.one)
        }
      for (const step of change.change.ops) {
        const next = listsAfter(lists, step, this.oldTabs)
        if (movesForms(step)) {
          if (rev > saved.textsRev) followTexts(texts, step)
          for (const { one, at: written } of [...held, ...away])
            if (rev > written) follow(one.form, step, lists, next)
        }
        lists = next
      }
    }
    for (const { one, at } of away) this.checkAway(one, at, texts)
    this.texts = [...texts, ...ownTexts].slice(-LANDED_TEXTS)
    const first = this.unsent.findIndex(({ from }) => from === this.options.own)
    const at = first < 0 ? this.unsent.length : first
    this.takeBackFrom(at)
    this.unsent.splice(at, 0, ...held.map(({ one }) => one))
    this.showFrom(at)
  }

  restart(): void {
    for (const unsent of this.unsent) {
      unsent.from = this.options.own
      unsent.seq = ++this.lastSeq
    }
  }

  private checkAway(one: Unsent, rev: number, texts: LandedText[]): void {
    const { lists } = this.workbook
    const action = actionOf(one)
    const missing: CellPlace[] = []
    const covered: CellPlace[] = []
    for (const step of one.form) {
      if (!isWrite(step)) continue
      const hidden = this.hiddenCells(step.sheet)
      for (const { r, c, text } of step.cells) {
        const place = { sheet: step.sheet, row: r, col: c }
        if (text !== '') texts.push({ rev, sheet: step.sheet, r, c, action })
        const now = this.workbook.cellText(step.sheet, r, c)
        if (!isSameText(now, fromIds(text, step.sheet, lists))) missing.push(place)
        if (hidden(r, c)) covered.push(place)
      }
    }
    if (covered.length) this.options.tell({ kind: 'covered', action, cells: covered })
    const isUnsure = one.form.some((step) => step.op === 'put' || step.op === 'name')
    if (missing.length || isUnsure) this.options.tell({ kind: 'check', action, cells: missing })
  }

  private senderOf({ sid, browser }: Sender): Sender {
    const known = this.senders.find((sender) => sender.sid === sid)
    if (known) return known
    const sender = { sid, browser }
    this.senders.push(sender)
    return sender
  }

  continueFrom(earlier: Replica): void {
    this.lastSeq = earlier.lastSeq
    this.lastId = earlier.lastId
  }

  free(): void {
    this.workbook.free()
  }
}

function followTexts(texts: LandedText[], step: Step): void {
  if (step.op !== 'sort') return
  const form = texts.map(({ sheet, r, c }) => ({
    op: 'set' as const,
    sheet,
    cells: [{ r, c, text: '', before: '', numFmt: null }],
  }))
  const none = new Lists([])
  follow(form, step, none, none)
  for (const [i, text] of texts.entries()) text.r = form[i]?.cells[0]?.r ?? text.r
}

export function cellsOf(form: readonly FormStep[]): CellPlace[] {
  return form.flatMap((step) =>
    isWrite(step) ? step.cells.map(({ r, c }) => ({ sheet: step.sheet, row: r, col: c })) : [],
  )
}

const tidy = (formula: string) => formula.replace(/\s/g, '').toUpperCase()

function isSameText(a: string | null, b: string): boolean {
  return a === b || (isFormula(a) && isFormula(b) && tidy(a) === tidy(b))
}

function namedTabs(step: Step): string[] {
  const named = [
    'sheet' in step ? step.sheet : null,
    'from' in step ? step.from : null,
    'cut' in step ? step.cut?.sheet : null,
  ]
  return named.flatMap((sheet) => (sheet ? [sheet] : []))
}

export function updateOf(steps: readonly Step[], from: SheetUpdate['from']): SheetUpdate {
  return { from, steps, tabs: tabsOf(steps), isLayout: steps.some(changesLists) }
}

function tabsOf(steps: readonly Step[]): string[] | 'all' {
  const isWhole = steps.some(
    (step) =>
      step.op === 'load' || step.op === 'name' || (step.op === 'put' && step.sheet === null),
  )
  return isWhole ? 'all' : [...new Set(steps.flatMap(namedTabs))]
}
