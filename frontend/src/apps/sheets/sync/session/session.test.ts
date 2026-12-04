import 'fake-indexeddb/auto'

import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { emptyCopy, MAIN } from '../test-workbook'
import { openSheet, Session } from './session'
import { answerRequest, jsonAnswer } from './simulation/http'
import { TestServer } from './simulation/server'
import type {
  Edit,
  Notice,
  SessionEvents,
  SessionHost,
  SheetSession,
  SyncAnswer,
  SyncRequest,
} from './types'

type Answering = (request: SyncRequest) => SyncAnswer | undefined

let lastNode = 0

class Net {
  readonly server = new TestServer(emptyCopy.head.tabs)
  readonly copies = new Map([[0, emptyCopy]])
  readonly node = `sheet-${++lastNode}`
  isOnline = true
  answer: Answering = () => undefined
  private readonly sessions = new Set<SheetSession>()

  host(user = 'ada@example.com'): SessionHost {
    return {
      node: this.node,
      user,
      isOnline: this.isOnline,
      joinRooms: () => {},
      request: async (request) => {
        if (!this.isOnline) throw new TypeError('Failed to fetch')
        const before = this.server.head
        const answer = this.answer(request) ?? answerRequest(request, this.server, this.copies)
        if (this.server.head > before) this.announce(before)
        return answer
      },
    }
  }

  announce(after: number): void {
    const { lineage, epoch, head } = this.server
    const message = { lineage, epoch, head, changes: this.server.changes(after) }
    queueMicrotask(() => {
      for (const session of this.sessions)
        if (this.isOnline) session.heard({ kind: 'changes', message: structuredClone(message) })
    })
  }

  async open(user?: string, events: SessionEvents = {}): Promise<Tab> {
    const opened = await openSheet(this.host(user))
    if (opened.state !== 'open') throw new Error('The sheet is on the old system')
    this.sessions.add(opened.session)
    if (this.isOnline) opened.session.heard({ kind: 'joined' })
    const tab = new Tab(opened.session)
    opened.session.listen(events)
    await settle()
    return tab
  }

  crash({ session }: Tab): void {
    this.sessions.delete(session)
    if (session instanceof Session) session.stop()
  }

  async go(isOnline: boolean): Promise<void> {
    this.isOnline = isOnline
    for (const session of this.sessions) session.heard({ kind: isOnline ? 'online' : 'offline' })
    await settle()
  }
}

class Tab {
  readonly notices: Notice['kind'][] = []

  constructor(readonly session: SheetSession) {
    session.listen({ noticed: ({ kind }) => this.notices.push(kind) })
  }

  type(cell: string, text: string) {
    return this.session.edit(typed(cell, text))
  }

  text(cell: string): string | null {
    return this.session.workbook.cellText(MAIN, ...placeOf(cell))
  }

  shown(cell: string): string | null {
    return this.session.workbook.shown(MAIN, ...placeOf(cell))
  }
}

function placeOf(cell: string): [string, string] {
  return [`0.${cell.slice(1)}`, `0.${cell.charCodeAt(0) - 64}`]
}

function typed(cell: string, text: string): Edit {
  const [row, col] = placeOf(cell)
  return { op: 'set', sheet: MAIN, cells: [{ row, col, text }] }
}

const deleteRow: Edit = { op: 'delete', sheet: MAIN, axis: 'row', ids: [[0, 9, 1]] }

async function settle(ms = 0): Promise<void> {
  for (let i = 0; i < 12; i++) await new Promise((resolve) => setImmediate(resolve))
  await vi.advanceTimersByTimeAsync(ms)
  for (let i = 0; i < 12; i++) await new Promise((resolve) => setImmediate(resolve))
}

class FakeLocks {
  private readonly held = new Map<string, () => void>()
  private readonly waiting: [string, () => void][] = []

  request = (
    name: string,
    { ifAvailable, signal }: LockOptions,
    hold: (lock: unknown) => Promise<void> | undefined,
  ): Promise<void> => {
    const take = async () => {
      this.held.set(name, () => {})
      await hold({ name })
      this.free(name)
    }
    if (!this.held.has(name)) return take()
    if (ifAvailable) return Promise.resolve(hold(null))
    return new Promise((_, reject) => {
      signal?.addEventListener('abort', () => reject(new Error('aborted')))
      this.waiting.push([name, () => void take()])
    })
  }

  private free(name: string): void {
    this.held.delete(name)
    const next = this.waiting.findIndex(([wanted]) => wanted === name)
    if (next >= 0) this.waiting.splice(next, 1)[0]?.[1]()
  }
}

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] })
})

afterEach(() => {
  vi.unstubAllGlobals()
  vi.useRealTimers()
})

describe('a sheet on the new sync', () => {
  it('shows an edit at once, sends it and counts it until it is saved', async () => {
    const net = new Net()
    const [ada, ben] = [await net.open(), await net.open('ben@example.com')]

    const { state } = ada.type('A1', '2')
    ada.type('B1', '=A1*2')

    expect([state, ada.shown('B1'), ada.session.status.unsent]).toEqual(['shown', '4', 2])
    await settle(100)
    expect([ada.session.status.unsent, ben.shown('B1'), net.server.head]).toEqual([0, '4', 2])
  })

  it('makes one change and one undo step of everything between begin and finish', async () => {
    const net = new Net()
    const tab = await net.open()
    const { session } = tab

    session.begin()
    tab.type('A1', 'a')
    tab.type('A2', 'b')
    await settle(100)
    expect([tab.text('A2'), net.server.head]).toEqual(['b', 0])
    session.finish({ selection: 'A1:A2' })
    await settle(100)
    expect(net.server.head).toBe(1)
    expect(session.undo()).toMatchObject({ state: 'shown', memo: { selection: 'A1:A2' } })
    expect([tab.text('A1'), tab.text('A2')]).toEqual(['', ''])

    session.begin()
    tab.type('A1', 'never')
    session.cancel()
    await settle(100)
    expect([tab.text('A1'), net.server.head]).toEqual(['', 2])
  })

  it('keeps cell edits made offline and refuses layout changes with a reason', async () => {
    const net = new Net()
    const tab = await net.open()
    await net.go(false)

    expect(tab.type('A1', 'offline').state).toBe('shown')
    expect(tab.session.edit(deleteRow)).toMatchObject({
      state: 'refused',
      notice: { kind: 'needs-internet' },
    })
    expect(tab.session.status).toMatchObject({ unsent: 1, trouble: 'offline' })

    await net.go(true)
    await settle(100)
    expect(net.server.head).toBe(1)
    expect(tab.session.status).toMatchObject({ unsent: 0, trouble: null, canChangeLayout: true })
  })

  it('catches up in batches without recalculating for each one', async () => {
    const net = new Net()
    const recalculated = vi.fn()
    const slow = await net.open('ben@example.com', { recalculated })
    const ada = await net.open()
    await net.go(false)
    net.isOnline = true
    ada.session.heard({ kind: 'online' })
    await settle()
    for (let i = 1; i <= 200; i++) ada.type('A1', String(i))
    ada.type('B1', '=A1*2')
    await settle(1000)
    recalculated.mockClear()

    slow.session.heard({ kind: 'online' })
    await settle(1000)

    expect(slow.shown('B1')).toBe('400')
    expect(recalculated.mock.calls.length).toBeLessThanOrEqual(2)
  })

  it('opens view-only with more than 1 million filled cells', async () => {
    const net = new Net()
    const texts = Array.from({ length: 1_000_001 }, () => 'a')
    const copy = { ...emptyCopy, chunks: { unused: { v: 1 as const, rows: [['0.1', texts]] } } }
    net.answer = ({ address }) =>
      address === 'copy' ? jsonAnswer(200, { files: 1, ...copy }) : undefined

    const tab = await net.open()

    expect(tab.session.status).toMatchObject({ canEdit: false, trouble: 'too-many-cells' })
    expect(tab.type('A1', 'x')).toMatchObject({ state: 'refused', notice: { kind: 'read-only' } })
  })
})

describe('unsent changes', () => {
  it('survive a crash, are saved once and come before newer ones', async () => {
    const net = new Net()
    const first = await net.open()
    await net.go(false)
    first.type('A1', 'from the first tab')
    first.type('A2', 'old')
    await settle()
    net.crash(first)

    const second = await net.open()
    expect(second.session.status.isOpenedOffline).toBe(true)
    expect(second.text('A1')).toBe('from the first tab')
    second.type('A2', 'newer')
    await settle()
    net.crash(second)

    net.isOnline = true
    const third = await net.open()
    await settle(1000)
    expect([third.text('A1'), third.text('A2'), third.session.status.unsent]).toEqual([
      'from the first tab',
      'newer',
      0,
    ])
    expect(net.server.head).toBe(3)

    const later = await net.open()
    await settle(1000)
    expect([later.text('A2'), net.server.head]).toEqual(['newer', 3])
  })

  it('are saved once when the answer was lost with the tab', async () => {
    const net = new Net()
    const tab = await net.open()
    net.answer = (request) => {
      if (request.address !== 'push') return undefined
      answerRequest(request, net.server, net.copies)
      throw new TypeError('Failed to fetch')
    }
    tab.type('A1', 'once')
    await settle()
    net.crash(tab)
    net.answer = () => undefined

    const next = await net.open()
    await settle(1000)

    expect([next.text('A1'), net.server.head, next.session.status.unsent]).toEqual(['once', 1, 0])
  })

  it('of one tab stay its own while it is open, and go to the other when it closes', async () => {
    vi.stubGlobal('navigator', { locks: new FakeLocks() })
    const net = new Net()
    const [first, second] = [await net.open(), await net.open()]
    expect(first.session.newIds(1)?.[0]).not.toBe(second.session.newIds(1)?.[0])
    await net.go(false)
    first.type('A1', 'first')
    second.type('B1', 'second')
    await settle()
    expect([first.text('B1'), second.text('A1')]).toEqual(['', ''])

    await first.session.close()
    await settle()
    expect([second.text('A1'), second.session.status.unsent]).toEqual(['first', 2])

    await net.go(true)
    await settle(1000)
    expect([net.server.head, second.session.status.unsent]).toEqual([2, 0])
  })

  it('are set aside when someone may no longer edit', async () => {
    const net = new Net()
    const tab = await net.open()
    net.answer = ({ address }) => (address === 'push' ? jsonAnswer(403, {}) : undefined)
    tab.type('B2', 'mine')
    await settle(100)

    expect(tab.session.status).toMatchObject({ canEdit: false, unsent: 0, trouble: 'lost-edit' })
    expect(tab.text('B2')).toBe('')
    expect(await tab.session.kept()).toMatchObject([
      { reason: 'lost-edit', cells: [{ tab: 'Main', row: 1, col: 1, text: 'mine' }] },
    ])
  })
})

describe('without internet', () => {
  it('opens only what this person opened before, and nothing after access was lost', async () => {
    const net = new Net()
    const tab = await net.open()
    tab.type('A1', 'seen')
    await settle(100)
    net.crash(tab)
    net.isOnline = false

    await expect(openSheet(net.host('eve@example.com'))).rejects.toThrow('Failed to fetch')
    const offline = await net.open()
    expect([offline.text('A1'), offline.session.status.canChangeLayout]).toEqual(['seen', false])
    net.crash(offline)

    net.isOnline = true
    net.answer = () => jsonAnswer(404, { collab: 'not_found' })
    await expect(openSheet(net.host())).rejects.toMatchObject({ status: 404 })
    net.isOnline = false
    await expect(openSheet(net.host())).rejects.toThrow('Failed to fetch')
  })
})

describe('what the server answers to a change', () => {
  const refuseOnce = (net: Net, refused: string) => {
    let left = 1
    net.answer = (request) => {
      if (request.address !== 'push' || left-- <= 0) return undefined
      const { changes } = JSON.parse(new TextDecoder().decode(request.body))
      const answers = changes.map(({ seq }: { seq: number }) => ({ seq, refused }))
      return jsonAnswer(200, { epoch: net.server.epoch, head: net.server.head, answers })
    }
  }

  it.each(['lineage', 'session', 'epoch'])(
    '%s: opens the sheet again and saves it',
    async (refused) => {
      const net = new Net()
      const reopened = vi.fn()
      const tab = await net.open(undefined, { reopened })
      refuseOnce(net, refused)
      tab.type('A1', 'kept')
      await settle(2000)
      expect([reopened.mock.calls.length, tab.text('A1'), net.server.head]).toEqual([1, 'kept', 1])
    },
  )

  it.each(['a', 'b', 'c', 'd', 'e', 'restore', 'behind', 'something new'])(
    '%s: sends it again',
    async (refused) => {
      const net = new Net()
      const tab = await net.open()
      refuseOnce(net, refused)
      tab.type('A1', 'kept')
      await settle(2000)
      expect([tab.text('A1'), net.server.head, tab.notices]).toEqual(['kept', 1, []])
    },
  )

  it.each([
    ['v', 'refused'],
    ['size', 'too-large'],
    ['old', 'too-old'],
    ['frame', 'refused'],
    ['id', 'refused'],
    ['name', 'name-taken'],
    ['was', 'renamed'],
    ['last-tab', 'last-tab'],
    ['copy', 'no-version'],
    ['grid', 'grid-full'],
    ['malformed', 'refused'],
  ])('%s: takes it back and says %s', async (refused, notice) => {
    const net = new Net()
    const tab = await net.open()
    refuseOnce(net, refused)
    tab.type('A1', 'no')
    await settle(2000)
    expect([tab.text('A1'), net.server.head, tab.notices]).toEqual(['', 0, [notice]])
  })

  it('another version of the code: asks for a reload and keeps the change', async () => {
    const net = new Net()
    const tab = await net.open()
    refuseOnce(net, 'version')
    tab.type('A1', 'kept')
    await settle(2000)
    expect(tab.session.status).toMatchObject({ trouble: 'new-version', unsent: 1 })
  })

  it('a push that is too large: sends its changes one by one', async () => {
    const net = new Net()
    const tab = await net.open()
    await net.go(false)
    for (const cell of ['A1', 'A2', 'A3']) tab.type(cell, 'x')
    net.answer = (request) => {
      if (request.address !== 'push') return undefined
      const { changes } = JSON.parse(new TextDecoder().decode(request.body))
      return changes.length > 1 ? jsonAnswer(413, { collab: 'size' }) : undefined
    }
    await net.go(true)
    await settle(2000)
    expect([net.server.head, tab.notices]).toEqual([3, []])
  })

  it.each([
    ['busy', jsonAnswer(423, { collab: 'busy', retry_ms: 300 })],
    ['a server error', jsonAnswer(502, 'Bad gateway')],
    ['nothing it knows', jsonAnswer(200, { hello: 'world' })],
  ])('%s: waits and sends again', async (_, answer) => {
    const net = new Net()
    const tab = await net.open()
    let left = 2
    net.answer = ({ address }) => (address === 'push' && left-- > 0 ? answer : undefined)
    tab.type('A1', 'kept')
    await settle(5000)
    expect([net.server.head, tab.notices, tab.session.status.unsent]).toEqual([1, [], 0])
  })
})

it('a missed live update is found again', async () => {
  const net = new Net()
  const [ada, ben] = [await net.open(), await net.open('ben@example.com')]
  const heard = vi.spyOn(ben.session, 'heard').mockImplementation(() => {})
  ada.type('A1', 'missed')
  await settle(100)
  heard.mockRestore()
  expect(ben.text('A1')).toBe('')
  await settle(300_000)
  expect(ben.text('A1')).toBe('missed')
})

it('a tab that no longer hears its own changes asks for new ones itself', async () => {
  const net = new Net()
  const [ada, ben] = [await net.open(), await net.open('ben@example.com')]
  vi.spyOn(ada.session, 'heard').mockImplementation(() => {})
  for (const text of ['1', '2', '3']) {
    ada.type('A1', text)
    await settle(2500)
  }
  ben.type('B1', 'from ben')
  await settle(5000)
  expect(ada.text('B1')).toBe('from ben')
})
