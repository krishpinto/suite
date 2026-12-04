import type { LostAccess } from '@/platform/collab'

import type { CellPos, Rect } from '../engine/types'
import type { RemoteChange } from './glue'
import type { Banner, SaveState } from './messages'
import type { Person, readPresence } from './presence'
import type { RestoreNotice } from './restore'
import type { Selection } from './selection'
import type { TypedInputs } from './typed-inputs'
import type { UndoResult } from './undo'

export interface SyncStatus {
  saveState: SaveState
  editingState: 'editing' | 'paused' | 'closed'
  banner: Banner | null
  canArrange: boolean
  hasUnsent: boolean
  isKeptOnDevice: boolean
  undoneChange: string | null
  shouldReopen: boolean
}

export interface LineChange {
  type: 'insertRows' | 'insertColumns' | 'deleteRows' | 'deleteColumns' | 'moveColumns'
  sheet: string
  at: number
  count: number
  delta?: number
  like?: number
  numberFormats?: ReadonlyMap<number, string>
}

export interface SortRequest {
  sheet: string
  rect: Rect
  col: number
  dir: 'asc' | 'desc'
}

export interface CopiedArea {
  rect: Rect
  inputs: string[][]
}

export interface SyncEvents {
  status(): void
  remote(change: RemoteChange): void
  people(): void
  undo(): void
  dateOrder(): void
}

export interface SheetSync {
  readonly status: SyncStatus
  readonly canUndo: boolean
  readonly canRedo: boolean
  readonly isDayFirst: boolean
  listen(events: SyncEvents): () => void
  dispatch(command: unknown): void
  arrange(change: LineChange, showNow: () => void, shown: () => void): void
  sort(request: SortRequest): boolean
  moveCells(from: Rect & { sheet: string }, to: CellPos & { sheet: string }): boolean
  copy(area: Rect & { sheet: string }): void
  copied(): Promise<CopiedArea | null>
  localOnly<T>(fn: () => T): T
  commit(): Promise<void>
  undo(): Promise<UndoResult>
  redo(): Promise<UndoResult>
  setDayFirst(isDayFirst: boolean): void
  people(me: string, person: (user: string) => Person): ReturnType<typeof readPresence>
  shareSelection(selection: Selection | null): void
  sharedSelection(): Selection | null
  typedInputs(sheet: string): TypedInputs | null
  docState(): Uint8Array | Promise<Uint8Array>
  restore(version: number, bytes: Uint8Array): Promise<RestoreNotice>
  flush(): Promise<void>
  loseAccess(lost: LostAccess): Promise<void>
  regainAccess(mayEdit: () => boolean): Promise<void>
  close(): Promise<void>
}

export type OpenedSync = { state: 'live'; sync: SheetSync } | { state: 'disabled' | 'unconverted' }
