import { api, client as server } from '@/api'

import type { ChangedCell } from '../../collab/changes'
import type { GlueStores } from '../../collab/stores'
import type { WorkbookClient, WorkerPort } from '../../core/client'
import { EditorSync } from './editorSync'
import type { FromWorker } from './messages'
import type { WorkerLink } from './open'
import { isEditorStores, spawn } from './start'

type Answer<Kind extends FromWorker['kind']> = Extract<FromWorker, { kind: Kind }>
type Bytes = Uint8Array<ArrayBuffer>

const PREPARE_MS = 1500
const PREPARE_TRIES = 40

function answerOf<Kind extends FromWorker['kind']>(
  link: WorkerLink,
  kind: Kind,
  ask: () => void,
): Promise<Answer<Kind>> {
  return new Promise((resolve, reject) => {
    const isWanted = (message: FromWorker): message is Answer<Kind> => message.kind === kind
    link.listen((message) => {
      if (isWanted(message)) resolve(message)
      else if (message.kind === 'failed') reject(new Error(message.message))
    })
    ask()
  })
}

export async function changesIn(bytes: Bytes, now: Uint8Array): Promise<ChangedCell[]> {
  const link = spawn()
  try {
    const ask = () => link.post({ kind: 'compare', bytes, now: new Uint8Array(now) })
    return (await answerOf(link, 'compared', ask)).cells
  } finally {
    link.close()
  }
}

export async function showVersion(
  bytes: Bytes,
  stores: GlueStores,
  startEngine: (port: WorkerPort) => Promise<WorkbookClient>,
): Promise<{ isDayFirst: boolean }> {
  if (!isEditorStores(stores)) throw new TypeError('The editor has no formats')
  const link = spawn()
  const { shown, status } = await answerOf(link, 'opened', () =>
    link.post({ kind: 'openVersion', bytes }),
  )
  const port: WorkerPort = {
    onmessage: null,
    postMessage: (message) => link.post({ kind: 'client', message }),
    terminate: () => link.close(),
  }
  link.listen((message) => {
    if (message.kind === 'client')
      port.onmessage?.(new MessageEvent('message', { data: message.message }))
  })
  const client = await startEngine(port)
  const alone = { peers: [], ownPid: 0, ownArrival: null, select() {}, onChange: () => () => {} }
  const sync = new EditorSync({
    client,
    stores,
    shown,
    status,
    presence: alone,
    getSelection: () => null,
    prepareVersion: () => Promise.reject(new Error('A version has no versions')),
    post: link.post,
    close() {},
  })
  return { isDayFirst: sync.isDayFirst }
}

const noBody = () => new Blob([])

export async function preparedRev(node: string, version: number): Promise<number> {
  for (let tries = 0; tries < PREPARE_TRIES; tries++) {
    const input = { node, seq: String(version), chunk: noBody() }
    const { rev } = await server.mutation(api.sheets.sync.prepareVersion, input)
    if (typeof rev === 'number') return rev
    await new Promise((resolve) => setTimeout(resolve, PREPARE_MS))
  }
  throw new Error('The version was not ready in time')
}

export async function fillCopy(copy: string, source: string, version: number): Promise<void> {
  const input = { node: copy, source, seq: String(version), chunk: noBody() }
  await server.mutation(api.sheets.sync.startFromVersion, input)
}
