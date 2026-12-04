import { translate as __ } from '@/platform/translation'

import type { Notice, NoticeKind, SessionStatus, Trouble } from './types'

const NOTICES: Record<NoticeKind, () => string> = {
  changed: () => __("Someone else just changed this, so your change wasn't added."),
  'cant-undo': () => __("This can't be undone any more."),
  gone: () => __("Someone deleted the cells you changed, so your change wasn't added."),
  deleted: () => __('Someone deleted text you just typed. They had not seen it yet.'),
  covered: () => __('Text you just typed is hidden under a merged cell.'),
  check: () => __('You were away when your last change was added. Check that it looks right.'),
  'sort-merged': () => __("Rows with merged cells can't be sorted."),
  'grid-full': () => __('There is no room for more rows or columns.'),
  'too-large': () => __('This change is too large. Make it in smaller parts.'),
  'name-taken': () => __('There is already a sheet with this name.'),
  renamed: () => __('Someone else just renamed this sheet.'),
  'last-tab': () => __("You can't delete the last sheet."),
  'no-version': () => __("This version can't be restored."),
  'too-old': () =>
    __("Changes you made a while ago can't be added any more. They are kept on this device."),
  refused: () => __("Your change couldn't be added. It is kept on this device."),
  'needs-internet': () => __('This needs internet.'),
  'read-only': () => __("You can't edit this spreadsheet."),
}

export const noticeText = ({ kind }: Pick<Notice, 'kind'>): string => NOTICES[kind]()

const TROUBLES: Record<Trouble, () => string> = {
  offline: () => __("You're offline. Your changes are sent when you're back online."),
  'signed-out': () => __("You're signed out. Sign in to save your changes."),
  'stale-session': () => __('You signed in again in another tab. Reload to keep saving.'),
  locked: () => __('This spreadsheet was locked. Unlock it to save your changes.'),
  'other-user': () => __('Someone else is now signed in here. Reload to continue.'),
  'lost-edit': () => __('You can no longer edit this spreadsheet.'),
  'lost-read': () => __('You can no longer open this spreadsheet.'),
  'too-many-cells': () =>
    __('This spreadsheet has more than 1 million filled cells, so it is view-only.'),
  'new-version': () => __('There is a newer version of Sheets. Reload to keep editing.'),
  moved: () => __('This spreadsheet was changed. Reload to keep editing.'),
}

export function troubleText(trouble: Trouble, status: SessionStatus): string {
  const text = TROUBLES[trouble]()
  if (!status.unsent || status.isKeptOnDevice) return text
  return `${text} ${__('Keep this tab open.')}`
}
