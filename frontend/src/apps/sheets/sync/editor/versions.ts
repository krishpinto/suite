import type { CollabSession } from '@/platform/collab'
import { getCookieSessionUser } from '@/platform/session'
import { createTransport, type Operation } from '@/platform/transport'

import { api } from '../../client/generated'
import type { ChangedCell } from '../../collab/changes'
import type { GlueStores } from '../../collab/stores'
import type { WorkbookClient, WorkerPort } from '../../core/client'
import { EditorSync } from './editorSync'
import type { FromWorker } from './messages'
import type { WorkerLink } from './open'
import { isEditorStores, spawn } from './start'
import { isRecord } from './values'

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
    crashed() {},
  })
  return { isDayFirst: sync.isDayFirst }
}

interface Page {
  nodeId: string
  credentials: CollabSession['credentials']
}

async function ask(
  { credentials }: Page,
  operation: Operation,
  input: Record<string, string>,
): Promise<Record<string, unknown>> {
  const transport = createTransport({ fetch: (url, init) => credentials.fetch(String(url), init) })
  const options = { headers: { 'X-Expected-User': getCookieSessionUser() ?? 'Guest' } }
  const { status, bytes } = await transport.requestBytes(operation, input, options)
  const answer: unknown = JSON.parse(new TextDecoder().decode(bytes))
  if (status !== 200 || !isRecord(answer)) throw new Error(`The server answered ${status}`)
  return answer
}

export async function preparedRev(page: Page, version: number): Promise<number> {
  const input = { node: page.nodeId, seq: String(version) }
  for (let tries = 0; tries < PREPARE_TRIES; tries++) {
    const { rev } = await ask(page, api.sync.prepareVersion, input)
    if (typeof rev === 'number') return rev
    await new Promise((resolve) => setTimeout(resolve, PREPARE_MS))
  }
  throw new Error('The version was not ready in time')
}

export async function fillCopy(page: Page, copy: string, version: number): Promise<void> {
  const input = { node: copy, source: page.nodeId, seq: String(version) }
  await ask(page, api.sync.startFromVersion, input)
}
