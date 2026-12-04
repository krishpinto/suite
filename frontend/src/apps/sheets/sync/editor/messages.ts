import type { ChangedCell } from '../../collab/changes'
import type { Axis, Run } from '../ids'
import type { TabLines } from '../lists'
import type {
  CellArea,
  CopiedCells,
  Edit,
  EditResult,
  LiveEvent,
  Notice,
  RoomKeys,
  SessionHost,
  SessionStatus,
  SyncAnswer,
  SyncRequest,
} from '../session/types'
import type { DateOrder, HeldLine, HeldObject, Style } from '../steps'

export type PageEdit =
  | Edit
  | { op: 'clear'; sheet: string; rows: Run[]; cols: Run[] }
  | { op: 'numFmt'; sheet: string; row: string; col: string; numFmt: string }
  | {
      op: 'addLines'
      sheet: string
      axis: Axis
      count: number
      before: string | null
      like: string | null
      numberFormats: [across: string, numberFormat: string][]
    }

export interface TabShown {
  id: string
  objects: HeldObject[]
  rows: HeldLine[]
  cols: HeldLine[]
  looks: [row: string, col: string, style: Style][] | null
}

export interface Shown {
  seen: number
  isLayout: boolean
  hasNewValues: boolean
  lists: TabLines[] | null
  tabs: TabShown[]
  names: { name: string; formula: string }[]
  dateOrder: DateOrder | null
}

export type ToWorker =
  | { kind: 'open'; host: Pick<SessionHost, 'node' | 'user'> }
  | { kind: 'openVersion'; bytes: Uint8Array<ArrayBuffer> }
  | { kind: 'compare'; bytes: Uint8Array<ArrayBuffer>; now: Uint8Array<ArrayBuffer> }
  | { kind: 'client'; message: unknown }
  | { kind: 'edit'; n: number; edits: PageEdit[] }
  | { kind: 'finish'; n: number; memo: unknown }
  | { kind: 'cancel'; n: number }
  | { kind: 'again'; n: number; which: 'undo' | 'redo' }
  | { kind: 'show'; tabs: string[] }
  | { kind: 'pivot'; id: string; table: string[][] | null }
  | { kind: 'heard'; event: LiveEvent }
  | { kind: 'answer'; n: number; answer: SyncAnswer | null }
  | { kind: 'copy'; area: CellArea }
  | { kind: 'copied' | 'contents' | 'access' | 'send' | 'close' }

export type FromWorker =
  | { kind: 'opened'; shown: Shown; status: SessionStatus }
  | { kind: 'old' }
  | { kind: 'failed'; message: string; status: number | null; reason: string | null }
  | { kind: 'client'; message: unknown }
  | { kind: 'done'; n: number; result: EditResult }
  | { kind: 'shown'; shown: Shown }
  | { kind: 'recalculated' }
  | { kind: 'status'; status: SessionStatus }
  | { kind: 'notice'; notice: Notice }
  | { kind: 'copied'; copied: CopiedCells | null }
  | { kind: 'contents'; bytes: Uint8Array<ArrayBuffer> }
  | { kind: 'compared'; cells: ChangedCell[] }
  | { kind: 'request'; n: number; request: SyncRequest }
  | { kind: 'rooms'; rooms: RoomKeys }
  | { kind: 'crashed'; message: string }
  | { kind: 'closed' }
