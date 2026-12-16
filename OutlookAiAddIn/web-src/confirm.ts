import type { ConfirmRule } from '@officeai/app-shell'

// How the Approve/Deny card looks for Outlook's calls. Whether a card is shown at all is the administrator's call
// (policy.json requireApproval). The first matching rule wins, so the specific delete_email rule comes before the
// general one. send_email/send_event have no card: they exist only in Full autonomy, which never asks. `preview` asks the add-in for the item
// behind the call (type, subject, sender, date) and skips the card when the call would be refused; `fields` adds rows from
// the call's own arguments when there is no item yet. The body is never shown.
const text = (v: unknown): string => (Array.isArray(v) ? v.join(', ') : typeof v === 'string' ? v : '')
export const OUTLOOK_CONFIRM_ACTIONS: ConfirmRule[] = [
  { name: 'delete_email', when: (i) => i.permanent === true, danger: true, preview: true,
    title: { en: 'Delete this message permanently? This cannot be undone.', he: 'למחוק את ההודעה לצמיתות? אי אפשר לבטל.' } },
  { name: 'delete_email', preview: true,
    title: { en: 'Move this message to Deleted Items?', he: 'להעביר את ההודעה לפריטים שנמחקו?' } },
  { name: 'delete_folder',
    fields: (i) => [{ key: 'folder', value: text(i.folder) }],
    title: { en: 'Move this folder to Deleted Items?', he: 'להעביר את התיקייה לפריטים שנמחקו?' } },
  { name: 'respond_meeting', danger: true, preview: true,
    fields: (i) => [{ key: 'response', value: text(i.response) }],
    title: { en: 'Send this response to the organizer?', he: 'לשלוח את התגובה למארגן?' } },
  // An item window's field changes. The model sends several in one call, so each change is asked about on its own card,
  // as a move, a delete or a flag is in the main window (one call, one card), and only the approved ones are applied.
  { name: 'set_current_fields', split: splitFieldChanges,
    fields: (i) => [{ key: 'change', value: describeFieldChange(i) }],
    title: { en: 'Make this change in the window?', he: 'לבצע את השינוי בחלון?' } },
]

// One part per recipient added or removed, one for the time (start and end together), and one per other field.
export function splitFieldChanges(input: Record<string, unknown>): Array<Record<string, unknown>> {
  const parts: Array<Record<string, unknown>> = []
  const add = input.add_recipients
  if (add && typeof add === 'object')
    for (const [kind, who] of Object.entries(add)) for (const person of [who].flat()) parts.push({ add_recipients: { [kind]: [person] } })
  if (Array.isArray(input.remove_recipients)) for (const person of input.remove_recipients) parts.push({ remove_recipients: [person] })
  const time = Object.fromEntries(['start', 'end'].filter((k) => input[k] !== undefined && input[k] !== null).map((k) => [k, input[k]]))
  if (Object.keys(time).length > 0) parts.push(time)
  const handled = ['add_recipients', 'remove_recipients', 'start', 'end']
  for (const [k, v] of Object.entries(input)) {
    if (handled.includes(k) || v === undefined || v === null) continue
    if (k === 'remove_recurrence' && v === false) continue // not a change
    parts.push({ [k]: v })
  }
  return parts
}

// One line for the card: "add bcc: eve@example.com", "remove: Dana", "subject: Hi", "start: 2026-12-01T10:00; end: ...".
function describeFieldChange(part: Record<string, unknown>): string {
  return Object.entries(part)
    .map(([k, v]) => {
      if (k === 'add_recipients' && v && typeof v === 'object') return Object.entries(v).map(([kind, who]) => `add ${kind}: ${text(who)}`).join('; ')
      if (k === 'remove_recipients') return `remove: ${text(v)}`
      return `${k.replace(/_/g, ' ')}: ${v !== null && typeof v === 'object' ? JSON.stringify(v) : String(v)}`
    })
    .join('; ')
}
