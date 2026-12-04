import type { Selection } from '../../collab/selection'
import type { OpenedSync } from '../../collab/sheet-sync'
import type { WorkbookClient, WorkerPort } from '../../core/client'
import type { PageHost } from '../session/page'
import { EditorSync } from './editorSync'
import type { FromWorker, ToWorker } from './messages'
import type { EditorStores } from './storeEdits'

export interface WorkerLink {
  post(message: ToWorker, transfer?: Transferable[]): void
  listen(heard: (message: FromWorker) => void): void
  close(): void
}

export interface OpenEditorOptions {
  host: PageHost
  link: WorkerLink
  stores: EditorStores
  getSelection: () => Selection | null
  startEngine: (port: WorkerPort) => Promise<WorkbookClient>
  prepareVersion?: (version: number) => Promise<number>
}

export class OpenRefused extends Error {
  constructor(
    message: string,
    readonly status: number | null,
    readonly reason: string | null,
  ) {
    super(message)
    this.name = 'OpenRefused'
  }
}

type Opened = Extract<FromWorker, { kind: 'opened' }>

export async function openEditorSync(options: OpenEditorOptions): Promise<OpenedSync | 'old'> {
  const { host, link, stores, getSelection, startEngine } = options
  const noVersions = () => Promise.reject(new Error('No versions here'))
  const { prepareVersion = noVersions } = options
  const early: FromWorker[] = []
  let sync: EditorSync | null = null
  const port: WorkerPort = {
    onmessage: null,
    postMessage: (message) => link.post({ kind: 'client', message }),
  }

  const answer = async ({ n, request }: Extract<FromWorker, { kind: 'request' }>) => {
    const answered = await host.request(request).catch(() => null)
    link.post({ kind: 'answer', n, answer: answered })
  }

  const opened = await new Promise<Opened | 'old'>((resolve, reject) => {
    link.listen((message) => {
      if (message.kind === 'request') void answer(message)
      else if (message.kind === 'rooms') host.joinRooms(message.rooms)
      else if (message.kind === 'client')
        port.onmessage?.(new MessageEvent('message', { data: message.message }))
      else if (message.kind === 'opened') resolve(message)
      else if (message.kind === 'old') resolve('old')
      else if (message.kind === 'crashed') reject(new Error(message.message))
      else if (message.kind === 'failed')
        reject(new OpenRefused(message.message, message.status, message.reason))
      else if (message.kind === 'closed') link.close()
      else if (sync) sync.heard(message)
      else early.push(message)
    })
    const { node, user } = host
    link.post({ kind: 'open', host: { node, user } })
  }).catch((error: unknown) => {
    host.close()
    link.close()
    throw error
  })
  if (opened === 'old') {
    host.close()
    link.close()
    return 'old'
  }

  const client = await startEngine(port)
  host.listen((event) => link.post({ kind: 'heard', event }))
  const { shown, status } = opened
  const { post } = link
  const { presence, close } = host
  const crashed = (reason: string) => port.onerror?.(new ErrorEvent('error', { message: reason }))
  const page = { crashed, client, stores, getSelection, post, presence, prepareVersion, close }
  sync = new EditorSync({ ...page, shown, status })
  for (const message of early) sync.heard(message)
  return { state: 'live', sync }
}
