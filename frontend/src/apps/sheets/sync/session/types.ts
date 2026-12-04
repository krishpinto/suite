import type { CollabSession } from '@/platform/collab'

import type { Axis, Run } from '../ids'
import type {
  DateOrderStep,
  FormatStep,
  HeldObject,
  ObjectType,
  ObjectValue,
  SizeStep,
  Step,
} from '../steps'
import type { SharedWorkbook } from '../workbook'

export interface CellPlace {
  sheet: string
  row: string
  col: string
}

export interface TypedCell {
  row: string
  col: string
  text: string
  numFmt?: string
  saw?: string
}

export interface CellArea {
  sheet: string
  rows: Run[]
  cols: Run[]
}

export interface SortKey {
  col: string
  direction: 'asc' | 'desc'
}

type Put<Type extends ObjectType = ObjectType> = {
  op: 'put'
  sheet: string
  type: Type
  id: string
  value: ObjectValue | null
  saw?: ObjectValue | null
}

type LineEdit = { sheet: string; axis: Axis } & (
  | { op: 'insert'; ids: Run; before: string | null }
  | { op: 'delete'; ids: Run[] }
  | { op: 'move'; ids: Run[]; before: string | null }
)

type TabEdit = { op: 'tab'; sheet: string } & (
  | { do: 'add'; name: string; before: string | null; mayRename?: boolean }
  | { do: 'duplicate'; from: string; name: string; before: string | null; mayRename?: boolean }
  | { do: 'rename'; name: string }
  | { do: 'move'; before: string | null }
  | { do: 'delete' }
)

export type Edit =
  | { op: 'set'; sheet: string; cells: TypedCell[] }
  | FormatStep
  | SizeStep
  | LineEdit
  | TabEdit
  | (CellArea & { op: 'sort'; by: SortKey[] })
  | { op: 'name'; name: string; to?: string; formula: string | null }
  | Put
  | Omit<DateOrderStep, 'before'>
  | { op: 'load'; rev: number }

export type NoticeKind =
  | 'changed'
  | 'cant-undo'
  | 'gone'
  | 'deleted'
  | 'covered'
  | 'check'
  | 'sort-merged'
  | 'grid-full'
  | 'too-large'
  | 'name-taken'
  | 'renamed'
  | 'last-tab'
  | 'no-version'
  | 'too-old'
  | 'refused'
  | 'needs-internet'
  | 'wait'
  | 'read-only'

export interface Notice {
  kind: NoticeKind
  text: string
  cells: CellPlace[]
}

export type EditResult =
  { state: 'shown' } | { state: 'pending' } | { state: 'refused'; notice: Notice }

export type Trouble =
  | 'offline'
  | 'signed-out'
  | 'locked'
  | 'other-user'
  | 'lost-edit'
  | 'lost-read'
  | 'view-only'
  | 'too-many-cells'
  | 'new-version'
  | 'moved'
  | 'not-kept'

export interface SessionStatus {
  canEdit: boolean
  canChangeLayout: boolean
  unsent: number
  saving: 'saved' | 'saving' | 'unsent'
  isBehind: boolean
  isKeptOnDevice: boolean
  canUndo: boolean
  canRedo: boolean
  trouble: { kind: Trouble; text: string; canReload: boolean } | null
}

export interface SheetUpdate {
  from: 'self' | 'others'
  tabs: string[] | 'all'
  steps: readonly Step[]
  isLayout: boolean
}

export interface SessionEvents {
  updated?(update: SheetUpdate): void
  recalculated?(): void
  reopened?(): void
  noticed?(notice: Notice): void
  statusChanged?(status: SessionStatus): void
}

export interface KeptEdits {
  id: string
  at: number
  reason: 'too-old' | 'lost-edit' | 'refused'
  cells: { tab: string; row: number; col: number; text: string }[]
  objects: HeldObject[]
}

export interface SheetSession {
  readonly workbook: SharedWorkbook
  readonly status: SessionStatus
  listen(events: SessionEvents): () => void
  newIds(count: number): Run
  edit(edits: Edit | readonly Edit[]): EditResult
  undo(): EditResult
  redo(): EditResult
  copy(area: CellArea, cut?: boolean): void
  paste(at: CellPlace, also?: readonly Edit[]): EditResult
  sendNow(): void
  kept(): Promise<KeptEdits[]>
  discardKept(id: string): Promise<void>
  close(): Promise<void>
}

export type OpenedSheet = { state: 'open'; session: SheetSession } | { state: 'old' }

export type OpenSheet = (document: CollabSession) => Promise<OpenedSheet>
