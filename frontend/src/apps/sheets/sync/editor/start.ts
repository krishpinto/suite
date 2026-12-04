import type { CollabSession } from '@/platform/collab'

import type { Selection } from '../../collab/selection'
import type { OpenedSync } from '../../collab/sheet-sync'
import type { GlueStores } from '../../collab/stores'
import type { WorkbookClient, WorkerPort } from '../../core/client'
import { pageHost } from '../session/page'
import type { FromWorker } from './messages'
import { openEditorSync, type WorkerLink } from './open'
import type { EditorStores } from './storeEdits'

export interface StartOptions {
  session: CollabSession
  stores: GlueStores
  getSelection: () => Selection | null
  startEngine: (port: WorkerPort) => Promise<WorkbookClient>
}

export function spawn(): WorkerLink {
  const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' })
  return {
    post: (message, transfer = []) => worker.postMessage(message, transfer),
    listen(heard) {
      worker.onmessage = (event: MessageEvent<FromWorker>) => heard(event.data)
    },
    close: () => worker.terminate(),
  }
}

export function isEditorStores(stores: GlueStores): stores is EditorStores {
  return !!stores.formats && 'trackWrites' in stores.formats
}

export async function openNewSync({
  session,
  stores,
  ...options
}: StartOptions): Promise<OpenedSync> {
  if (!isEditorStores(stores)) throw new TypeError('The editor has no formats')
  const host = pageHost(session)
  const prepareVersion = async (version: number) =>
    (await import('./versions')).preparedRev(session.nodeId, version)
  const opened = await openEditorSync({ ...options, stores, host, prepareVersion, link: spawn() })
  return opened === 'old' ? { state: 'disabled' } : opened
}
