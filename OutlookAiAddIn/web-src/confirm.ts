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
  { name: 'respond_meeting', danger: true, preview: true,
    fields: (i) => [{ key: 'response', value: text(i.response) }],
    title: { en: 'Send this response to the organizer?', he: 'לשלוח את התגובה למארגן?' } },
  // An item window's chat. Text in a reply can steer the model, and a changed recipient list is the change that is easy
  // to miss before pressing Send, so the card names who is added and removed. Nothing here sends or saves.
  { name: 'set_current_fields',
    fields: (i) => {
      const added = i.add_recipients && typeof i.add_recipients === 'object'
        ? Object.entries(i.add_recipients as Record<string, unknown>).map(([kind, who]) => `${kind}: ${text(who)}`).join('; ')
        : ''
      // Every other field of the call (location, recurrence, reminder, show-as, ...), so one Approve never covers a
      // change the card does not show.
      const named = ['subject', 'add_recipients', 'remove_recipients', 'start', 'end']
      const other = Object.entries(i)
        .filter(([k, v]) => !named.includes(k) && v !== undefined && v !== null && v !== '')
        .map(([k, v]) => `${k.replace(/_/g, ' ')}: ${typeof v === 'object' ? JSON.stringify(v) : String(v)}`)
        .join('; ')
      return [
        { key: 'subject', value: text(i.subject) },
        { key: 'add', value: added },
        { key: 'remove', value: text(i.remove_recipients) },
        { key: 'start', value: text(i.start) },
        { key: 'end', value: text(i.end) },
        { key: 'other', value: other },
      ]
    },
    title: { en: 'Change this item in its window?', he: 'לשנות את הפריט בחלון שלו?' } },
]
