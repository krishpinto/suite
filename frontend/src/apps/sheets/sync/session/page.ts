import { watchRooms } from '@suite/collab-client'

import type { CollabSession } from '@/platform/collab'
import { getRealtimeSocket } from '@/platform/realtime'
import { getCookieSessionUser } from '@/platform/session'
import { createTransport, type Operation } from '@/platform/transport'

import { api } from '../../client/generated'
import type { LiveEvent, RoomKeys, SessionHost, SyncRequest } from './types'

export interface PageHost extends SessionHost {
  listen(heard: (event: LiveEvent) => void): () => void
}

const CHANGES_EVENT = 'suite_sheets_changes'
const CONTROL_EVENT = 'suite_collab_ctl'

const COPY_FILE: Operation = {
  id: 'sync_copy_get',
  owner: 'sheets',
  method: 'GET',
  path: '{node}/sync/copy/{rev}/{file}',
  pathParams: ['node', 'rev', 'file'],
  nodeParams: ['node'],
}

const OPERATIONS: Record<SyncRequest['address'], Operation> = {
  open: api.sync.open,
  pull: api.sync.pull,
  push: api.sync.push,
  session: api.sync.startSession,
  copy: COPY_FILE,
}

export function pageHost({
  nodeId: node,
  credentials,
}: Pick<CollabSession, 'nodeId' | 'credentials'>): PageHost {
  const user = getCookieSessionUser() ?? 'Guest'
  const transport = createTransport({
    fetch: (url, init) => credentials.fetch(String(url), init),
  })
  const socket = getRealtimeSocket()
  const listeners = new Set<(event: LiveEvent) => void>()
  const tell = (event: LiveEvent) => {
    for (const heard of listeners) heard(event)
  }
  let keys: string[] = []
  let rooms: ReturnType<typeof watchRooms> | null = null

  const onControl = (message: unknown) => tell({ kind: 'access', message })
  const onConnect = () => tell({ kind: 'joined' })
  const onDisconnect = () => tell({ kind: 'left' })
  const onOnline = () => tell({ kind: 'online' })
  const onOffline = () => tell({ kind: 'offline' })
  const onVisible = () => {
    if (document.visibilityState === 'visible') tell({ kind: 'visible' })
  }

  function start() {
    rooms = watchRooms(socket, keys, CHANGES_EVENT, (message) => tell({ kind: 'changes', message }))
    socket.on(CONTROL_EVENT, onControl)
    socket.on('connect', onConnect)
    socket.on('disconnect', onDisconnect)
    window.addEventListener('online', onOnline)
    window.addEventListener('offline', onOffline)
    document.addEventListener('visibilitychange', onVisible)
  }

  function stop() {
    rooms?.stop()
    rooms = null
    socket.off(CONTROL_EVENT, onControl)
    socket.off('connect', onConnect)
    socket.off('disconnect', onDisconnect)
    window.removeEventListener('online', onOnline)
    window.removeEventListener('offline', onOffline)
    document.removeEventListener('visibilitychange', onVisible)
  }

  return {
    node,
    user,
    isOnline: navigator.onLine,
    async request({ address, body, keepalive, ...input }) {
      const options = { headers: { 'X-Expected-User': user }, body, keepalive }
      const operation = OPERATIONS[address]
      const { status, bytes } = await transport.requestBytes(operation, { node, ...input }, options)
      return { status, bytes }
    },
    joinRooms(next: RoomKeys) {
      keys = next.keys
      rooms?.setKeys(keys)
    },
    listen(heard) {
      listeners.add(heard)
      if (listeners.size === 1) start()
      if (socket.connected) heard({ kind: 'joined' })
      return () => {
        if (listeners.delete(heard) && !listeners.size) stop()
      }
    },
  }
}
