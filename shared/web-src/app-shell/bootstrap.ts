import { AgentLoop, randomId, type Toolset, type AgentMessage, type AgentToolCall, type ToolExecution } from '@officeai/agent-core'
import { canViewImages, classifyError, streamForProvider, type AiProviderConfig, type AiProviderId, listModels } from '@officeai/ai-provider'
import { defaultModeFor, mountChatUI, mountMarketplace, renderMarkdown, resolveModes, type EditingMode, type ModeOverrides, type SelectionExtent, type ToolDisplayEntry } from '@officeai/chat-ui'
import {
  callDotNetTool,
  checkSkillZip,
  initBridge,
  installSkill,
  listInstalledSkills,
  markSkillPublished,
  packDroppedFolder,
  whoAmI,
  packSkill,
  pickSkillFolder,
  persistMessage,
  postMode,
  injectedApp,
  injectedDisabledModes,
  injectedApprovals,
  injectedSkills,
  injectedMemory,
  openMemoryFolder,
  injectedSkillServer,
  uninstallSkill,
  removeSkill,
  openSkillFolder,
  restoreSkill,
  readLocalSkill,
  postNewChatDivider,
  postTlsBypass,
  reloadWithNewSkills,
  requestDocSettings,
  requestHistory,
  requestOfficeLanguage,
  requestOfficeTheme,
  requestPaneChrome,
  requestClosePane,
  readSkillPdf,
  requestPromptContext,
  saveDocSettings,
  type RawSelectionPayload,
} from './bridge'
import { getSettings, makeTransport, managedConnection, setSettings } from './settings'
import { directResultText } from './directResult'
import { mergeInputs } from './mergeInputs'
import { MEMORY_TOOLS, MEMORY_TOOL_DISPLAY, SAVE_SKILL_DISPLAY, SAVE_SKILL_TOOL, SKILL_TOOLS, SKILL_TOOL_DISPLAY } from './sharedTools'
import { MEMORY_WRITE_TOOLS, memoryPrompt, MemoryUpdater, UPDATE_MEMORY } from './memory'
import { catalogPrompt, loadSkill, LOAD_SKILL, READ_SKILL_FILE, toModelText } from './skills'

/** An action the assistant must get an Approve from the user for before it runs; the first matching rule wins. */
export interface ConfirmRule {
  name: string
  /** Narrows the rule to some calls of the tool (e.g. only permanent deletes). Absent means every call. */
  when?: (input: Record<string, unknown>) => boolean
  /** Question shown as the card's title. */
  title: { en: string; he: string }
  /** The action cannot be undone. */
  danger?: boolean
  /** Ask the app (a preview_action call) about the item behind the call: its type, subject, sender and date, or the reason the call would be refused (then no card is shown). */
  preview?: boolean
  /** Extra rows taken from the call's own arguments, for a call with no existing item (a new email, a new event). */
  fields?: (input: Record<string, unknown>) => Array<{ key: string; value: string }>
  /** Splits one call into independent changes, each asked about on its own card (title and `fields` apply to each part).
   * The call then runs once with only the approved parts merged back together, and the model is told what was declined. */
  split?: (input: Record<string, unknown>) => Array<Record<string, unknown>>
}

export interface ToolDisplayInfo {
  label: { en: string; he: string }
  description: { en: string; he: string }
}

/** What the user has selected, classified from the raw bridge payload into the
 * vocabulary each app's tools actually take (paragraph index, A1 address, or
 * slide/shape index - see `bootstrap.ts.md`). */
export type SelectionContext =
  | { kind: 'none' }
  | { kind: 'caret' }
  | {
      kind: 'text'
      preview: string
      fullText: string
      startBlockIndex: number
      endBlockIndex: number
      listItems: string | null
      objectKind: 'table' | 'chart' | 'smartart' | null
      objectIndex: number
    }
  | {
      kind: 'range'
      sheet: string
      address: string
      cellCount: number
      multi: boolean
      areaCount: number
      entireColumns: boolean
      entireRows: boolean
      effectiveAddress: string | null
      effectiveCellCount: number
    }
  | { kind: 'slides'; slideIndexes: number[]; layoutName: string | null }
  | { kind: 'excelObjects'; sheet: string; objects: { name: string; type: string }[] }
  | { kind: 'shapes'; slideIndex: number; shapeIndexes: number[]; names: string[]; textPreview: string[]; layoutName: string | null }
  | { kind: 'shapeText'; slideIndex: number; shapeIndex: number; text: string; paragraphs: string | null; layoutName: string | null }
  | {
      kind: 'mail'
      count: number
      entryIds: string[]
      subject: string
      senderName: string
      folderName: string
      conversationTopic: string | null
    }
  | { kind: 'outlookMailItem'; entryId: string; subject: string; to: string; cc: string; bcc: string; bodyPreview: string }
  | { kind: 'calendarEvent'; entryId: string; subject: string; location: string; start: string; end: string; allDay: boolean }
  | { kind: 'calendarView'; viewMode: string; firstDate: string; lastDate: string; selectedDate: string; calendars: string[] }
  | {
      kind: 'outlookAppointment'
      entryId: string
      subject: string
      location: string
      start: string
      end: string
      allDay: boolean
      isMeeting: boolean
      isOrganizer: boolean
      requiredAttendees: string
      optionalAttendees: string
      resources: string
      bodyPreview: string
    }

export function toSelectionContext(raw: RawSelectionPayload): SelectionContext {
  if (!raw.hasSelection) return raw.caretInBody ? { kind: 'caret' } : { kind: 'none' }
  if (raw.app === 'excel') {
    if (raw.selKind === 'objects') return { kind: 'excelObjects', sheet: raw.sheet ?? '', objects: raw.objects ?? [] }
    return {
      kind: 'range',
      sheet: raw.sheet ?? '',
      address: raw.address ?? '',
      cellCount: raw.cellCount ?? 0,
      multi: raw.multi ?? false,
      areaCount: raw.areaCount ?? 1,
      entireColumns: raw.entireColumns ?? false,
      entireRows: raw.entireRows ?? false,
      effectiveAddress: raw.effectiveAddress ?? null,
      effectiveCellCount: raw.effectiveCellCount ?? 0,
    }
  }
  if (raw.app === 'outlook' && raw.itemKind === 'calendarEvent') {
    return {
      kind: 'calendarEvent',
      entryId: raw.entryId ?? '',
      subject: raw.subject ?? '',
      location: raw.location ?? '',
      start: raw.start ?? '',
      end: raw.end ?? '',
      allDay: raw.allDay ?? false,
    }
  }
  if (raw.app === 'outlook' && raw.itemKind === 'calendarView') {
    return { kind: 'calendarView', viewMode: raw.viewMode ?? '', firstDate: raw.firstDate ?? '', lastDate: raw.lastDate ?? '', selectedDate: raw.selectedDate ?? '', calendars: raw.calendars ?? [] }
  }
  if (raw.app === 'outlook' && raw.itemKind === 'mail') {
    return {
      kind: 'outlookMailItem',
      entryId: raw.entryId ?? '',
      subject: raw.subject ?? '',
      to: raw.to ?? '',
      cc: raw.cc ?? '',
      bcc: raw.bcc ?? '',
      bodyPreview: raw.bodyPreview ?? '',
    }
  }
  if (raw.app === 'outlook' && raw.itemKind === 'appointment') {
    return {
      kind: 'outlookAppointment',
      entryId: raw.entryId ?? '',
      subject: raw.subject ?? '',
      location: raw.location ?? '',
      start: raw.start ?? '',
      end: raw.end ?? '',
      allDay: raw.allDay ?? false,
      isMeeting: raw.isMeeting ?? false,
      isOrganizer: raw.isOrganizer ?? true,
      requiredAttendees: raw.requiredAttendees ?? '',
      optionalAttendees: raw.optionalAttendees ?? '',
      resources: raw.resources ?? '',
      bodyPreview: raw.bodyPreview ?? '',
    }
  }
  if (raw.app === 'outlook') {
    const entryIds = raw.entryIds ?? []
    if (entryIds.length === 0) return { kind: 'none' }
    return {
      kind: 'mail',
      count: raw.count ?? entryIds.length,
      entryIds,
      subject: raw.subject ?? '',
      senderName: raw.senderName ?? '',
      folderName: raw.folderName ?? '',
      conversationTopic: raw.conversationTopic ?? null,
    }
  }
  if (raw.app === 'powerpoint') {
    if (raw.selKind === 'slides') return { kind: 'slides', slideIndexes: raw.slideIndexes ?? [], layoutName: raw.layoutName ?? null }
    if (raw.selKind === 'shapes') {
      return {
        kind: 'shapes',
        slideIndex: raw.slideIndex ?? 0,
        shapeIndexes: raw.shapeIndexes ?? [],
        names: raw.names ?? [],
        textPreview: raw.textPreview ?? [],
        layoutName: raw.layoutName ?? null,
      }
    }
    if (raw.selKind === 'shapeText') {
      return { kind: 'shapeText', slideIndex: raw.slideIndex ?? 0, shapeIndex: raw.shapeIndex ?? 0, text: raw.text ?? '', paragraphs: raw.paragraphs ?? null, layoutName: raw.layoutName ?? null }
    }
    return { kind: 'none' }
  }
  // Word: no `app` field, only hasSelection/preview/fullText(/startBlockIndex/endBlockIndex/objectKind/objectIndex).
  return {
    kind: 'text',
    preview: raw.preview ?? '',
    fullText: raw.fullText ?? '',
    startBlockIndex: raw.startBlockIndex ?? -1,
    endBlockIndex: raw.endBlockIndex ?? -1,
    listItems: raw.listItems ?? null,
    objectKind: raw.objectKind ?? null,
    objectIndex: raw.objectIndex ?? -1,
  }
}

/** The per-turn sentence injected via buildContext() - states the addressing
 * vocabulary explicitly (an A1 address or a slideIndex/shapeIndex pair) so the
 * selection is actionable, not merely informative (see `bootstrap.ts.md`). */
export function defaultDescribeSelection(ctx: SelectionContext): string {
  switch (ctx.kind) {
    case 'none':
      return ''
    case 'caret':
      // Only a hint: the default placement is unchanged; the tool finds the paragraph itself when it runs.
      return (
        `The user's text cursor is in the document body; nothing is selected. If they ask to insert or add something "here", "at the cursor" or ` +
        `"where I am", pass atCursor:true to insert_content or insert_skill_template (not afterBlockIndex or position). Otherwise use the tool's default placement.`
      )
    case 'text':
      // A table/chart/SmartArt's own selection.Text is empty or a placeholder
      // character, so this must be checked before the ctx.fullText emptiness
      // check below, or an object selection would always fall through to "no
      // selection" (see `bootstrap.ts.md`).
      if (ctx.objectKind) {
        return (
          `The user has selected ${ctx.objectKind} ${ctx.objectIndex} (0-based) in the document. ` +
          `Use read_object {kind:"${ctx.objectKind}", index:${ctx.objectIndex}} to see its current content before editing it.`
        )
      }
      // States the 0-based paragraph range explicitly so a request to transform
      // the selection in place can target replace_blocks at exactly those
      // paragraphs instead of falling back to insert_content (see `bootstrap.ts.md`).
      if (!ctx.fullText) return ''
      if (ctx.startBlockIndex < 0) return `Content selected by the user:\n${ctx.fullText}`
      return (
        `The user has selected paragraphs [${ctx.startBlockIndex}-${ctx.endBlockIndex}] (0-based, inclusive):\n${ctx.fullText}\n` +
        (ctx.listItems
          ? `List paragraphs in the selection (index, kind, level): ${ctx.listItems}. Use read_blocks with format:"html" to see the nesting.\n`
          : '') +
        `To replace or transform this selection in place, use replace_blocks with startIndex:${ctx.startBlockIndex}, endIndex:${ctx.endBlockIndex} rather than insert_content.`
      )
    case 'range': {
      if (ctx.multi) {
        return (
          `The user has selected ${ctx.areaCount} separate areas on ${ctx.sheet} (${ctx.address}), ` +
          `${ctx.cellCount} cells total. Issue one tool call per area.`
        )
      }
      if (ctx.entireColumns || ctx.entireRows) {
        const unit = ctx.entireColumns ? 'columns' : 'rows'
        if (ctx.effectiveAddress) {
          return (
            `The user has selected all of ${unit} ${ctx.address} on ${ctx.sheet}. Only ${ctx.effectiveAddress} contains data ` +
            `(${ctx.effectiveCellCount} cells) - use that bounded range, not the full selection, which exceeds read_range's 2000-cell cap.`
          )
        }
        return `The user has selected all of ${unit} ${ctx.address} on ${ctx.sheet}, which is currently empty.`
      }
      if (ctx.cellCount === 1) {
        return `The user has selected the single cell ${ctx.sheet}!${ctx.address}.`
      }
      return (
        `The user has selected ${ctx.sheet}!${ctx.address} (${ctx.cellCount} cells). ` +
        `Use this address directly with the range tools; call read_range if you need the values.`
      )
    }
    case 'excelObjects': {
      const list = ctx.objects.map((o) => `${o.type} "${o.name}"`).join(', ')
      return (
        `The user has selected ${list} on ${ctx.sheet}, not cells. ` +
        `Pass the name to the tool that edits it (edit_chart's chartPath, edit_shape, delete_visual's visualId).`
      )
    }
    case 'slides':
      return (
        `The user has selected slide${ctx.slideIndexes.length > 1 ? 's' : ''} ${ctx.slideIndexes.join(', ')} (0-based).` +
        (ctx.layoutName ? ` The first selected slide's layout is "${ctx.layoutName}" - pass this as layoutName to edit_master_element/read_master to target it specifically.` : '')
      )
    case 'shapes': {
      const list = ctx.shapeIndexes.map((idx, i) => `${idx} ("${ctx.names[i] ?? ''}")`).join(', ')
      return (
        `The user has selected shape${ctx.shapeIndexes.length > 1 ? 's' : ''} ${list} on slide ${ctx.slideIndex}. ` +
        `These are 0-based indices in the form the tools take (slideIndex, shapeIndex).` +
        (ctx.layoutName ? ` That slide's layout is "${ctx.layoutName}".` : '')
      )
    }
    case 'shapeText':
      return (
        `The user has selected text inside shape ${ctx.shapeIndex} on slide ${ctx.slideIndex}: "${ctx.text}" - ` +
        `the selection is a run within that shape, not the whole shape.` +
        (ctx.paragraphs ? ` Its paragraphs (index within the shape: level, bullet, direction):
${ctx.paragraphs}
format_element's paragraphIndex takes that index.` : '') +
        (ctx.layoutName ? ` That slide's layout is "${ctx.layoutName}".` : '')
      )
    case 'mail': {
      if (ctx.count === 1) {
        return (
          `The user has selected the email "${ctx.subject}"` +
          (ctx.senderName ? ` from ${ctx.senderName}` : '') +
          (ctx.folderName ? ` in the ${ctx.folderName} folder` : '') +
          `. Its message_id (Outlook EntryID) is ${ctx.entryIds[0]} - pass that straight to get_email, ` +
          `draft_email (action reply/reply_all/forward), move_email, get_attachment, etc.`
        )
      }
      return (
        `The user has selected ${ctx.count} emails` +
        (ctx.folderName ? ` in the ${ctx.folderName} folder` : '') +
        (ctx.conversationTopic ? ` (conversation: "${ctx.conversationTopic}")` : '') +
        `. Their message_ids (Outlook EntryIDs) are: ${ctx.entryIds.join(', ')}.`
      )
    }
    case 'calendarEvent':
      return (
        `The user is looking at their calendar and has selected the appointment "${ctx.subject}"` +
        (ctx.allDay ? `, all day, from ${ctx.start} to ${ctx.end}` : `, from ${ctx.start} to ${ctx.end}`) +
        (ctx.location ? `, location: ${ctx.location}` : '') +
        `. Its event_id (Outlook EntryID) is ${ctx.entryId} - pass that straight to get_event, draft_event, respond_meeting, etc.`
      )
    case 'calendarView': {
      // "This week" is the screen when it shows up to a week, even when that is not the current week; the month view shows
      // several weeks, so it is the week of the selected day. "Today" and "tomorrow" are the real dates (the date line).
      const days = daysOnScreen(ctx.firstDate, ctx.lastDate)
      const thisWeek = days > 7
        ? `The screen shows several weeks, so "this week" means the week of the selected day${ctx.selectedDate ? ` (${ctx.selectedDate})` : ', or the current week when no day is selected'}`
        : days > 0
          ? '"This week", "these days" and "here" mean the dates on screen, even when they are not the current week'
          : '"This week" means the current week'
      return (
        `The user is looking at their calendar (${ctx.viewMode || 'calendar'} view)` +
        (ctx.firstDate ? (ctx.firstDate === ctx.lastDate ? `, showing ${ctx.firstDate}` : `, showing ${ctx.firstDate} to ${ctx.lastDate}`) : '') +
        (ctx.calendars.length ? `. Visible calendars: ${ctx.calendars.join(', ')}` : '') +
        `. No appointment is selected. ${thisWeek}; "today" and "tomorrow" always mean the real dates (see the date line). ` +
        'Say which dates you used. list_events keeps its own date arguments, so pass them.'
      )
    }
    case 'outlookMailItem':
      return (
        `This chat belongs to the email the user is writing in its own Outlook window.` +
        ` Subject: "${ctx.subject}". To: ${ctx.to || '(nobody yet)'}.` +
        (ctx.cc ? ` Cc: ${ctx.cc}.` : '') +
        (ctx.bcc ? ` Bcc: ${ctx.bcc}.` : '') +
        (ctx.bodyPreview ? ` The body so far begins: "${ctx.bodyPreview}"` : ' The body is empty so far.') +
        (ctx.entryId ? ` Its message_id (Outlook EntryID) is ${ctx.entryId}.` : '') +
        ` get_current_item reads it in full; edit_current_body and set_current_fields change it in its window when the` +
        ` mode allows, and otherwise you suggest the changes. Nothing is sent: the user presses Send.`
      )
    case 'outlookAppointment': {
      const what = ctx.isMeeting ? 'meeting' : 'appointment'
      return (
        `This chat belongs to the ${what} the user has open in its own Outlook window.` +
        ` Subject: "${ctx.subject}". ` +
        (ctx.allDay ? `All day, from ${ctx.start} to ${ctx.end}.` : `From ${ctx.start} to ${ctx.end}.`) +
        (ctx.location ? ` Location: ${ctx.location}.` : '') +
        (ctx.requiredAttendees ? ` Required attendees: ${ctx.requiredAttendees}.` : '') +
        (ctx.optionalAttendees ? ` Optional attendees: ${ctx.optionalAttendees}.` : '') +
        (ctx.resources ? ` Rooms and resources: ${ctx.resources}.` : '') +
        (ctx.isMeeting && !ctx.isOrganizer ? ' The user is an attendee, not the organizer, so they cannot change it.' : '') +
        (ctx.bodyPreview ? ` Its description begins: "${ctx.bodyPreview}"` : '') +
        (ctx.entryId ? ` Its event_id (Outlook EntryID) is ${ctx.entryId}.` : ' It is not saved yet.') +
        ` get_current_item reads it in full; edit_current_body and set_current_fields change it in its window when the` +
        ` mode allows, and otherwise you suggest the changes. find_meeting_slots suggests times.`
      )
    }
    default:
      return ''
  }
}

function numberToColumnLetter(n: number): string {
  let s = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    s = String.fromCharCode(65 + rem) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

function columnLetterToNumber(col: string): number {
  let n = 0
  for (let i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64)
  return n
}

/** Classifies the raw payload into the UI's SelectionExtent; chat-ui.ts owns
 * rendering/localizing the words (see `bootstrap.ts.md`). Returns null for "no
 * selection" (reverts the pill to its per-app whole-scope label). */
function toSelectionScopeUpdate(raw: RawSelectionPayload): { hasSelection: boolean; preview?: string; extent?: SelectionExtent } | null {
  if (!raw.hasSelection) return null
  if (raw.app === 'excel') {
    if (raw.selKind === 'objects') {
      const objects = raw.objects ?? []
      const names = objects.map((o) => o.name)
      // "2 charts" / "2 pictures" when they are all of one kind, else "2 shapes".
      const noun = objects.length > 0 && objects.every((o) => o.type === 'chart') ? 'charts' : objects.length > 0 && objects.every((o) => o.type === 'picture') ? 'pictures' : undefined
      return { hasSelection: true, extent: { kind: 'shapes', count: names.length, primaryName: names.length === 1 ? names[0] ?? null : null, noun } }
    }
    if (raw.multi) {
      return { hasSelection: true, extent: { kind: 'multiArea', areaCount: raw.areaCount ?? 2, cellCount: raw.cellCount ?? 0 } }
    }
    // Task 2b's `effectiveRows`/`effectiveCellCount` are only present when the
    // selection actually needed intersecting with UsedRange (entire column/
    // row, or >10k cells) - null here means "not computed", not "computed and
    // empty"; an empty intersection is `effectiveAddress === null` with
    // `effectiveRows` unset, both rendered as the empty case in chat-ui.ts.
    if (raw.entireColumns) {
      const dataRows = raw.effectiveAddress ? raw.effectiveRows ?? null : null
      if ((raw.cols ?? 1) === 1) {
        return { hasSelection: true, extent: { kind: 'wholeColumn', col: raw.firstCol ?? '', dataRows } }
      }
      const lastCol = raw.firstCol && raw.cols ? numberToColumnLetter(columnLetterToNumber(raw.firstCol) + raw.cols - 1) : (raw.firstCol ?? '')
      return {
        hasSelection: true,
        extent: { kind: 'wholeColumns', firstCol: raw.firstCol ?? '', lastCol, cols: raw.cols ?? 0, dataRows },
      }
    }
    if (raw.entireRows) {
      return { hasSelection: true, extent: { kind: 'wholeRow', row: raw.firstRow ?? 0 } }
    }
    if ((raw.cellCount ?? 0) === 1) {
      return { hasSelection: true, extent: { kind: 'cell', address: raw.address ?? '' } }
    }
    return { hasSelection: true, extent: { kind: 'range', address: raw.address ?? '', rows: raw.rows ?? 0, cols: raw.cols ?? 0 } }
  }
  if (raw.app === 'outlook' && raw.itemKind === 'calendarEvent') {
    return { hasSelection: true, extent: { kind: 'calendarEvent', subject: raw.subject ?? '' } }
  }
  if (raw.app === 'outlook' && raw.itemKind === 'calendarView') {
    return { hasSelection: true, extent: { kind: 'calendarView', firstDate: raw.firstDate ?? '', lastDate: raw.lastDate ?? '', calendars: raw.calendars ?? [] } }
  }
  if (raw.app === 'outlook' && (raw.itemKind === 'mail' || raw.itemKind === 'appointment')) {
    return { hasSelection: true, extent: { kind: 'outlookItem', itemKind: raw.itemKind, subject: raw.subject ?? '' } }
  }
  if (raw.app === 'outlook') {
    const count = (raw.entryIds ?? []).length
    if (count === 0) return null
    return { hasSelection: true, extent: { kind: 'mailSelection', count, subject: raw.subject ?? '' } }
  }
  if (raw.app === 'powerpoint') {
    if (raw.selKind === 'slides') {
      return { hasSelection: true, extent: { kind: 'slides', count: (raw.slideIndexes ?? []).length } }
    }
    if (raw.selKind === 'shapes') {
      const names = raw.names ?? []
      return { hasSelection: true, extent: { kind: 'shapes', count: names.length, primaryName: names.length === 1 ? names[0] ?? null : null } }
    }
    if (raw.selKind === 'shapeText') {
      return { hasSelection: true, extent: { kind: 'shapeText', shapeName: null } }
    }
    return null
  }
  // Word: a table/chart/SmartArt selection renders as a proper extent pill
  // (e.g. "Table 2") instead of the quoted-text form, which would otherwise
  // show empty/placeholder text for these object kinds (see `bootstrap.ts.md`).
  if (raw.objectKind) {
    return { hasSelection: true, extent: { kind: 'wordObject', objectKind: raw.objectKind, objectIndex: raw.objectIndex ?? 0 } }
  }
  // Word: the existing quoted-preview form, capped by the C# side already.
  return { hasSelection: true, preview: raw.preview ?? '' }
}

export interface AddInConfig {
  /** every tool this app implements */
  tools: Toolset['tools']
  /** FT-1 Task 5: localized settings-screen label/description, keyed by tool name. */
  toolDisplay: Record<string, ToolDisplayInfo>
  systemPrompt: string
  starters: Array<{ en: string; he: string }>
  /** tool names available in Read only mode */
  readOnlyTools: string[]
  /** additionally available in Comment only mode (Word's add_comment; empty/absent elsewhere) */
  commentOnlyExtraTools?: string[]
  /** Additionally available in Track changes mode, ON TOP OF Comment only's set
   * (not a replacement); `null`/absent keeps Track changes' original meaning of
   * "every tool" (see `bootstrap.ts.md` and availableForMode() below). */
  trackChangesExtraTools?: string[]
  /** inject the user's current selection into per-turn context (Word, Excel, PowerPoint - FT-2) */
  useSelectionContext?: boolean
  /** FT-2 Task 4 Step 2: overrides the default per-kind context sentence, if an app ever needs different wording. */
  describeSelection?: (ctx: SelectionContext) => string
  /** FT-2 Task 5: the scope-hint pill's "no selection" wording - defaults to 'doc' (Word). */
  scopeUnit?: 'doc' | 'sheet' | 'deck' | 'mailbox'
  /** Restricts the editing-mode menu to this subset, in this order (see `bootstrap.ts.md`
   * for how Outlook repurposes commentOnly/trackChanges via modeOverrides). */
  availableModes?: EditingMode[]
  /** Per-app relabeling of a mode's menu text - see ChatUIOptions.modeOverrides. */
  modeOverrides?: ModeOverrides
  /** The mode a fresh session starts in - see defaultModeFor() in chat-ui.ts. Defaults to 'trackChanges'. */
  defaultMode?: EditingMode
  /** Tool names that send/create something externally with no review step - see ChatUIOptions.autoSendTools. */
  autoSendTools?: string[]
  /** Tools that only return a picture: offered to the model only when it can view images (canViewImages). */
  pictureTools?: string[]
  /** Tools whose input the page completes before the host runs them (PowerPoint's add_html_slide converts the model's HTML to a .pptx in a sandboxed frame).
   * The returned input replaces the model's whole input, so the host never sees what the model wrote; an error is the tool's result. */
  prepareCalls?: Record<string, (input: Record<string, unknown>, signal?: AbortSignal) => Promise<{ input: Record<string, unknown> } | { error: string }>>
  /** How the Approve card looks for some calls (see ConfirmRule). Whether a card is shown at all is the policy's call (policy.json requireApproval). */
  confirmActions?: ConfirmRule[]
}

/** How many days a calendar view shows, from its first and last date (yyyy-MM-dd); 0 when either is missing or invalid. */
export function daysOnScreen(firstDate: string, lastDate: string): number {
  const first = Date.parse(firstDate + 'T00:00:00Z')
  const last = Date.parse(lastDate + 'T00:00:00Z')
  return Number.isFinite(first) && Number.isFinite(last) && last >= first ? Math.round((last - first) / 86400000) + 1 : 0
}

// Gives the model ground truth for "today" (relative-date tool args otherwise
// get guessed from training data - see `bootstrap.ts.md`). Called fresh every
// turn via systemSuffix() below, not frozen at conversation start.
function todayContextLine(): string {
  try {
    const now = new Date()
    const weekday = now.toLocaleDateString('en-US', { weekday: 'long' })
    const y = now.getFullYear()
    const m = String(now.getMonth() + 1).padStart(2, '0')
    const d = String(now.getDate()).padStart(2, '0')
    const hh = String(now.getHours()).padStart(2, '0')
    const mm = String(now.getMinutes()).padStart(2, '0')
    const tz = Intl.DateTimeFormat().resolvedOptions().timeZone
    return `Today is ${weekday}, ${y}-${m}-${d}, ${hh}:${mm} (${tz}).`
  } catch {
    return `Today is ${new Date().toDateString()}.`
  }
}

/** Boots one add-in's chat panel: WebView2 bridge, settings, transport, chat-UI
 * mount, and AgentLoop event plumbing (see `bootstrap.ts.md`); each app supplies
 * only what is genuinely app-specific through `config`. */
export interface AddInShell {
  /** A skill was installed or removed: show the "start a new chat" banner, and make the next New chat load the change. */
  skillsChanged(): void
}

export function startAddIn(config: AddInConfig): AddInShell {
  // Editing-mode control: client-side filtering only (first line of defense);
  // the real enforcement is server-side in each app's *Tools.Execute. Must
  // resolve identically to mountChatUI's own `defaultMode` computation below
  // (see `bootstrap.ts.md`).
  // Modes the administrator's policy.json switches off are left out of the menu; with none left, no tool is offered.
  const disabledModes = new Set(injectedDisabledModes())
  const allModes = resolveModes(config.availableModes)
  const modes = allModes.filter((m) => !disabledModes.has(m))
  let editingMode: EditingMode = defaultModeFor(modes, config.defaultMode ?? 'trackChanges')

  // This app's skills (SkillCatalog.cs). With none, the tools and the prompt are exactly what the app configured. The
  // two skill tools only read, so this page counts them read-only in every mode and no app's tier list names them.
  const skills = injectedSkills()
  const skillTools = skills.length > 0 ? SKILL_TOOLS : []
  // save_skill (writes the user's own skills) exists only when the app has the create-skill skill.
  const saveSkillTools = skills.some((s) => s.name === 'create-skill') ? [SAVE_SKILL_TOOL] : []
  // Memory (MemoryStore.cs) is the same: its tools are added here, unless policy.json says "memory": false, and count as read-only.
  const memory = injectedMemory()
  const memoryTools = memory.enabled ? MEMORY_TOOLS : []
  const tools = [...config.tools, ...skillTools, ...saveSkillTools, ...memoryTools]
  const toolDisplay: Record<string, ToolDisplayInfo> = {
    ...config.toolDisplay,
    ...(skills.length > 0 ? SKILL_TOOL_DISPLAY : {}),
    ...(saveSkillTools.length > 0 ? SAVE_SKILL_DISPLAY : {}),
    ...(memory.enabled ? MEMORY_TOOL_DISPLAY : {}),
  }
  const readOnlyTools = [...config.readOnlyTools, ...skillTools.map((t) => t.name), ...memoryTools.map((t) => t.name)]

  const readOnlySet = new Set(readOnlyTools)

  // Administrator approvals (policy.json requireApproval; see OfficeAi.Shared/ModePolicy.cs.md): tool -> modes that
  // need an Approve. "*" is every tool that is not read-only, and a tool's own entry overrides it. Full autonomy never
  // asks. A tool name this app does not have is ignored: getting the names right is the administrator's job.
  const approvals = injectedApprovals()
  const knownTools = new Set(tools.map((t) => t.name))
  const has = (name: string) => Object.prototype.hasOwnProperty.call(approvals, name)
  function needsApproval(name: string): boolean {
    // Full autonomy never asks, and a name this app does not have is never asked about (the call fails in the app).
    if (editingMode === 'fullAutonomy' || !knownTools.has(name)) return false
    if (readOnlySet.has(name) && !has(name)) return false
    const modes = has(name) ? approvals[name] : approvals['*']
    return Array.isArray(modes) && modes.includes(editingMode)
  }
  const commentOnlySet = new Set([...readOnlyTools, ...(config.commentOnlyExtraTools ?? [])])
  // null (every app but Outlook) = "no opinion" - trackChanges falls through
  // to "everything", unchanged from before this field existed.
  const trackChangesSet = config.trackChangesExtraTools ? new Set([...commentOnlySet, ...config.trackChangesExtraTools, ...saveSkillTools.map((t) => t.name)]) : null

  function availableForMode(): string[] {
    if (modes.length === 0) return []
    if (editingMode === 'readOnly') return tools.filter((t) => readOnlySet.has(t.name)).map((t) => t.name)
    if (editingMode === 'commentOnly') return tools.filter((t) => commentOnlySet.has(t.name)).map((t) => t.name)
    if (editingMode === 'trackChanges' && trackChangesSet) return tools.filter((t) => trackChangesSet.has(t.name)).map((t) => t.name)
    return tools.map((t) => t.name)
  }

  // FT-1 Task 4: `null` means "no override - use the scope's full default set".
  // A non-null Set is the user's live registration override, reset to null on
  // every mode change (Step 2) so a stale override can never survive a scope
  // switch that would make it stale or, worse, too permissive.
  let registeredTools: Set<string> | null = null

  function activeTools(): Toolset['tools'] {
    const available = new Set(availableForMode())
    // Intersect with `available` even when an override is present - Task 4
    // Step 3: this is what keeps an out-of-scope tool from ever reaching the
    // model even if the override set is stale or was tampered with.
    // A tool that only returns a picture is not offered to a model that cannot view one.
    const { provider, providers } = getSettings().ai
    const hidden = new Set(canViewImages(provider, providers[provider]) ? [] : config.pictureTools)
    return tools.filter((t) => available.has(t.name) && !hidden.has(t.name) && (registeredTools === null || registeredTools.has(t.name)))
  }

  // The lowest editing mode that offers a tool, for the "!" palette's pill. Same sets availableForMode() filters by.
  function minModeOf(name: string): EditingMode {
    if (readOnlySet.has(name)) return 'readOnly'
    if (commentOnlySet.has(name)) return 'commentOnly'
    return trackChangesSet === null || trackChangesSet.has(name) ? 'trackChanges' : 'fullAutonomy'
  }

  // FT-1 Task 5: build the settings-screen tool list from the app's raw
  // toolDisplay map, so entry.ts only needs to supply {label, description}
  // per tool name - one shared place decides the fallback-on-drift behavior
  // (Task 5 Step 4) instead of every app reimplementing it.
  const toolDisplayList: ToolDisplayEntry[] = tools.map((t) => {
    const entry = toolDisplay[t.name]
    if (!entry) {
      // eslint-disable-next-line no-console
      console.warn(`[app-shell] tool "${t.name}" has no toolDisplay entry - falling back to its raw schema name`)
      return { name: t.name, label: { en: t.name, he: t.name }, description: { en: '', he: '' }, inputSchema: t.inputSchema, minMode: minModeOf(t.name) }
    }
    return { name: t.name, label: entry.label, description: entry.description, inputSchema: t.inputSchema, minMode: minModeOf(t.name) }
  })

  // Task 12 (Word)/FT-2 Task 4: the current selection, updated live from the
  // .NET-side selection-change handler and read by buildContext() below.
  let latestSelectionContext: SelectionContext = { kind: 'none' }
  const describeSelectionFn = config.describeSelection ?? defaultDescribeSelection

  // `savedDocMessage` is whatever is persisted on disk; `activeDocMessage` is
  // what's injected into the system prompt this conversation, frozen by
  // beginConversation() at conversation-start boundaries only - so editing the
  // guidelines mid-conversation cannot retroactively change a run in progress
  // (see `bootstrap.ts.md`).
  let savedDocMessage = ''
  let activeDocMessage = ''
  // The next doc-settings reply is the reload button's: it must not restart the conversation's guidelines.
  let reloadDocOnly = false
  // Host-supplied system-prompt text (Outlook: the work week); see onPromptContextLoaded.
  let promptContext = ''
  function beginConversation(): void {
    activeDocMessage = savedDocMessage
  }

  // Gets what the user typed in this chat, and nothing else: not loop.messages (see memory.ts.md).
  const memoryUpdater = new MemoryUpdater(memory.topics)

  // The card for a fact the user asked to remember but did not type. Like every card, Full autonomy does not show it.
  function approveMemory(fact: string, signal?: AbortSignal): Promise<boolean> {
    if (signal?.aborted) return Promise.resolve(false)
    if (editingMode === 'fullAutonomy') return Promise.resolve(true)
    return ui.confirmAction({ title: ui.translate('confirmMemoryTitle'), rows: [{ label: ui.translate('confirmField_memory'), value: fact }] }, signal)
  }

  /** One model call with no tools and no chat history, for the memory writer. */
  function askModel(system: string, text: string, signal?: AbortSignal): Promise<string> {
    return new Promise((resolve, reject) => {
      let reply = ''
      const handle = makeTransport().stream({ system, messages: [{ role: 'user', text }], tools: [] }, {
        onDelta: (d) => { reply += d },
        onToolCall: () => {},
        // A stopped call also ends here, with half a reply: nothing may be written from it.
        onDone: () => (signal?.aborted ? reject(new Error('Stopped; memory was not changed.')) : resolve(reply)),
        onError: (e) => reject(new Error(e)),
      })
      signal?.addEventListener('abort', () => handle.cancel(), { once: true })
    })
  }

  const toolset: Toolset = {
    systemPrompt: config.systemPrompt,
    // Live getter (not a fixed array): AgentLoop.startTurn() reads
    // this.options.toolset.tools fresh every turn (see
    // shared/web-src/agent-core/loop.ts), so this recomputes the tool list
    // per-turn from the current editingMode without needing to rebuild the
    // whole toolset object or touch agent-core.
    get tools() {
      return activeTools()
    },
    ...(config.useSelectionContext
      ? {
          // FT-2 Task 4 Step 3: read once per run (AgentLoop.run() calls
          // buildContext() once, not per-turn) - a selection that changes
          // mid-run must not leak into a later turn of the same run. This is
          // deliberately NOT systemSuffix (FT-1's document guidelines, which
          // IS read every turn).
          buildContext: () => describeSelectionFn(latestSelectionContext),
        }
      : {}),
    executeTool: (call, signal) => executeConfirmed(call, signal),
  }

  const DECLINED_TEXT = 'The user declined this action, so it was not run. Do not retry it. Ask the user what they would like instead.'

  // Runs a model's tool call, first asking the user when the policy requires an Approve for this tool in the current
  // mode (needsApproval). The app's matching confirmActions rule shapes the card; a tool with none gets a plain card
  // with its name and simple arguments. A typed "!" call (runDirectCall) skips this: the user wrote the call themselves.
  async function executeConfirmed(call: AgentToolCall, signal?: AbortSignal): Promise<ToolExecution> {
    if (call.name === LOAD_SKILL) return runTool(call, signal)
    // The model may name the app's write tools although it is not offered them (an email can tell it to).
    if (MEMORY_WRITE_TOOLS.includes(call.name)) return { output: `${call.name} is not available. Use ${UPDATE_MEMORY}.`, isError: true, summary: call.name }
    if (call.name === UPDATE_MEMORY) return runTool(call, signal)
    if (needsApproval(call.name)) {
      const rule = config.confirmActions?.find((r) => r.name === call.name && (r.when?.(call.input) ?? true))
      const lang = effectiveLang(currentLangPref)
      if (rule?.split) return executeSplit(call, rule, lang, signal)
      const rows: Array<{ label: string; value: string }> = []
      if (rule?.preview) {
        try {
          const read = await callDotNetTool('preview_action', { tool: call.name, input: call.input })
          if (!read.isError) {
            const p = JSON.parse(read.output) as Record<string, string>
            // The call would be refused anyway: say so now instead of asking first.
            if (p.blocked) return { output: p.blocked, isError: true, summary: call.name }
            if (p.type) rows.push({ label: ui.translate('confirmField_type'), value: ui.translate(`confirmType_${p.type}`) })
            for (const key of ['subject', 'from', 'date']) if (p[key]) rows.push({ label: ui.translate(`confirmField_${key}`), value: p[key]! })
          }
        } catch {
          // No preview: the card shows only the question and the call's own fields.
        }
      }
      if (rule) {
        for (const f of rule.fields?.(call.input) ?? []) if (f.value) rows.push({ label: ui.translate(`confirmField_${f.key}`), value: f.value })
      } else {
        const shown = toolDisplay[call.name]
        rows.push({ label: ui.translate('confirmField_action'), value: shown?.label[lang] ?? call.name })
        if (shown?.description[lang]) rows.push({ label: ui.translate('confirmField_what'), value: shown.description[lang] })
        rows.push(...argumentRows(call.input))
      }
      const title = rule ? rule.title[lang] : ui.translate('confirmGenericTitle')
      const approved = await ui.confirmAction({ title, rows, danger: rule?.danger === true }, signal)
      if (!approved) return { output: DECLINED_TEXT, isError: true, summary: call.name }
    }
    return runTool(call, signal)
  }

  // load_skill is answered from the catalog this page already holds, and so is a skill's .pdf (its text is read by pdf.js
  // here, from bytes the app sends after checking the path); update_memory is answered by the memory writer (memory.ts). Every
  // other tool runs in the app.
  function runTool(call: { name: string; input: Record<string, unknown> }, signal?: AbortSignal): Promise<ToolExecution> {
    if (call.name === LOAD_SKILL) return Promise.resolve({ ...loadSkill(skills, call.input.name), summary: LOAD_SKILL })
    if (call.name === READ_SKILL_FILE && typeof call.input.path === 'string' && /\.pdf$/i.test(call.input.path.trim())) return readSkillPdfText(String(call.input.skill ?? ''), call.input.path.trim())
    if (call.name === UPDATE_MEMORY) {
      return memoryUpdater
        .update(call.input, { ask: (system, text) => askModel(system, text, signal), call: callDotNetTool, approve: (fact) => approveMemory(fact, signal) })
        .then((r) => ({ ...r, summary: UPDATE_MEMORY }))
    }
    const prepare = config.prepareCalls?.[call.name]
    // Stop pressed while the page was still preparing: nothing is sent to the app.
    if (prepare) return prepare(call.input, signal).then((p) => ('error' in p ? { output: p.error, isError: true, summary: call.name } : signal?.aborted ? { output: DECLINED_TEXT, isError: true, summary: call.name } : callDotNetTool(call.name, p.input)))
    return callDotNetTool(call.name, call.input)
  }

  async function readSkillPdfText(skill: string, path: string): Promise<ToolExecution> {
    const reply = await readSkillPdf(skill, path)
    if (!reply.ok) return { output: reply.error, isError: true, summary: READ_SKILL_FILE }
    const bin = atob(reply.data.base64)
    const bytes = new Uint8Array(bin.length)
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
    const { pdfToText } = await import('./pdfText')
    const result = await pdfToText(bytes, path)
    return { output: result.text, isError: !result.ok, summary: READ_SKILL_FILE }
  }

  // A rule with `split`: one card per change, one after another, then one call with only the approved changes. Denying a
  // change leaves the others; denying all of them is the same as denying the call. The declined changes are named in the
  // result so the model does not try them again.
  async function executeSplit(call: AgentToolCall, rule: ConfirmRule, lang: 'en' | 'he', signal?: AbortSignal): Promise<ToolExecution> {
    const parts = rule.split!(call.input)
    const approved: Array<Record<string, unknown>> = []
    const declined: string[] = []
    for (const part of parts) {
      const rows = (rule.fields?.(part) ?? []).filter((f) => f.value).map((f) => ({ label: ui.translate(`confirmField_${f.key}`), value: f.value }))
      const ok = await ui.confirmAction({ title: rule.title[lang], rows, danger: rule.danger === true }, signal)
      if (signal?.aborted) return { output: DECLINED_TEXT, isError: true, summary: call.name }
      if (ok) approved.push(part)
      else declined.push(rows.map((r) => r.value).join('; '))
    }
    if (parts.length > 0 && approved.length === 0) return { output: DECLINED_TEXT, isError: true, summary: call.name }
    const result = await callDotNetTool(call.name, parts.length === 0 ? call.input : mergeInputs(approved))
    return declined.length === 0
      ? result
      : { ...result, output: `${result.output} The user declined these changes, so they were not made. Do not retry them: ${declined.join(' | ')}.` }
  }

  // The plain card's argument rows: one per argument, and one per item of a list argument (e.g. Excel's
  // "operations 1: kind: set_cell, address: A1, value: Total"). Each value is cut to 160 characters; after 10 rows a
  // last row says how many more there are.
  function argumentRows(input: Record<string, unknown>): Array<{ label: string; value: string }> {
    const cut = (s: string) => (s.length > 160 ? s.slice(0, 159) + '…' : s)
    const flat = (v: unknown): string =>
      v === null || typeof v !== 'object'
        ? String(v)
        : Array.isArray(v)
          ? v.map(flat).join(', ')
          : Object.entries(v as Record<string, unknown>).map(([k, x]) => `${k}: ${flat(x)}`).join(', ')
    const rows: Array<{ label: string; value: string }> = []
    for (const [k, v] of Object.entries(input)) {
      if (v === undefined || v === '') continue
      if (Array.isArray(v) && v.some((x) => x !== null && typeof x === 'object')) v.forEach((item, i) => rows.push({ label: `${k} ${i + 1}`, value: cut(flat(item)) }))
      else rows.push({ label: k, value: cut(flat(v)) })
    }
    return rows.length > 10 ? [...rows.slice(0, 9), { label: '…', value: `+${rows.length - 9}` }] : rows
  }

  // Notices about the administrator's policy, shown at startup and again after New chat clears the transcript.
  function showPolicyNotices(): void {
    if (modes.length === 0) ui.showError(ui.translate('allModesDisabled'))
  }

  // Theme reconciliation: `currentThemePref` is the persisted 3-way choice;
  // `lastKnownOfficeTheme` is Office's real theme, read once and cached for the
  // pane's lifetime. C# never sees `currentThemePref` - this file alone decides
  // whether Office's answer gets applied (see `bootstrap.ts.md`).
  let modelCallsInFlight = 0 // model-list calls running now (see onListModels)
  let currentThemePref: 'light' | 'dark' | 'default' = getSettings().theme
  let lastKnownOfficeTheme: 'light' | 'dark' = 'light'
  function effectiveTheme(pref: 'light' | 'dark' | 'default'): 'light' | 'dark' {
    return pref === 'default' ? lastKnownOfficeTheme : pref
  }

  // Language reconciliation - exact same shape as theme above (see `bootstrap.ts.md`).
  let currentLangPref: 'en' | 'he' | 'default' = getSettings().lang
  let lastKnownOfficeLanguage: 'en' | 'he' = 'en'
  function effectiveLang(pref: 'en' | 'he' | 'default'): 'en' | 'he' {
    return pref === 'default' ? lastKnownOfficeLanguage : pref
  }

  // The Skills screen: always (Installed works without a server); Browse and Upload only when policy.json names a skill server.
  const skillServer = injectedSkillServer()
  const app = injectedApp()
  const marketplace = app
    ? (el: HTMLElement) => mountMarketplace(el, {
        serverUrl: skillServer?.url,
        app,
        host: { install: installSkill, uninstall: uninstallSkill, remove: removeSkill, listInstalled: listInstalledSkills, openFolder: openSkillFolder, readLocal: readLocalSkill, restore: restoreSkill },
        upload: skillServer?.allowUpload
          ? { pickFolder: pickSkillFolder, pack: packSkill, checkZip: checkSkillZip, markPublished: markSkillPublished, packDropped: packDroppedFolder, whoami: whoAmI }
          : undefined,
        renderMarkdown,
        describe: (name) => skills.find((s) => s.name === name)?.description,
        onSkillsChanged: () => markSkillsChanged(),
      })
    : undefined

  // A locked connection (policy.json): the page never receives the URL or key, so its requests are filled in here.
  const managed = managedConnection()
  function connectionFor<T extends { provider: AiProviderId; apiKey: string; baseUrl: string; skipTlsVerify: boolean }>(request: T): T {
    if (!managed) return request
    const s = getSettings()
    const slot = s.ai.providers[s.ai.provider]
    return { ...request, provider: s.ai.provider, apiKey: slot.apiKey, baseUrl: slot.baseUrl ?? '', skipTlsVerify: false }
  }
  function withoutKey(e: unknown): Error {
    const message = e instanceof Error ? e.message : String(e)
    // Any length: redactModelKeys skips short strings, and a gateway token may be short.
    const s = getSettings()
    const key = managed ? s.ai.providers[s.ai.provider].apiKey : ''
    return new Error(key ? message.split(key).join('***') : message)
  }

  const root = document.getElementById('root')!
  const ui = mountChatUI(root, {
    marketplace,
    starters: config.starters,
    tools: toolDisplayList,
    memory: memory.enabled ? { openFolder: openMemoryFolder } : undefined,
    skills: skills.filter((s) => s.userInvocable).map(({ name, description, argumentHint }) => ({ name, description, argumentHint })),
    scopeUnit: config.scopeUnit,
    modes: allModes,
    disabledModes: allModes.filter((m) => disabledModes.has(m)),
    modeOverrides: config.modeOverrides,
    defaultMode: config.defaultMode,
    autoSendTools: config.autoSendTools,
    onToolRegistrationChange: (registered) => {
      registeredTools = new Set(registered)
    },
    // Issue #82: behave as if nothing were selected until the next selection-changed message.
    onDismissSelection: () => { latestSelectionContext = { kind: 'none' } },
    initialSettings: (() => {
      const s = getSettings()
      const slot = s.ai.providers[s.ai.provider]
      return {
        provider: s.ai.provider,
        model: slot.model,
        ...(managed ? { managed: true } : { apiKey: slot.apiKey, baseUrl: slot.baseUrl, skipTlsVerify: s.skipTlsVerify, providers: s.ai.providers }),
        theme: s.theme,
        lang: s.lang,
        reasoningEffort: s.reasoningEffort,
        developerTools: s.developerTools,
      }
    })(),
    // Developer tools: runs `!tool({...})` through the same bridge the model's calls use, so the C# editing-mode gate
    // still applies. The exchange is recorded into the loop's history so the next model turn sees it.
    onDirectCall: (name, args, text) => {
      if (loop.busy || directCallRunning) {
        ui.showError(ui.translate('paletteBusy'))
        return false
      }
      runDirectCall(name, args, text)
      return true
    },
    // Wires AgentLoop.cancel() to the stop button (same forward-reference-via-
    // closure pattern onSend uses for `loop` below, declared further down this
    // file; see `bootstrap.ts.md`).
    onStop: () => loop.cancel(),
    onSend: (text) => {
      // A send while busy queues the message instead of dropping it, dispatched
      // once the current run finishes (onDone below). The user's message is
      // shown and persisted immediately; only the model run is deferred (see
      // `bootstrap.ts.md`).
      if (loop.busy || directCallRunning) {
        pendingQueuedText = text
        ui.addUserMessage(text)
        persistMessage('user', text)
        return
      }
      ui.addUserMessage(text)
      // Arms for a new assistant turn - does NOT append a bubble (PP-2:
      // chat-ui.ts creates one lazily on the first text delta, so a turn's
      // tool-call group lands above the text it produced). Do not move this
      // call to "fix" a perceived missing bubble.
      ui.beginAssistantMessage()
      ui.setBusy(true)
      persistMessage('user', text)
      // A typed "/skill args" is saved and shown as typed; only the model gets the skill's text (see skills.ts).
      startRun(toModelText(text, skills, loop.messages), text)
    },
    // Only refreshes the saved text and the box; the running conversation keeps the guidelines it started with.
    onReloadDocMessage: () => {
      reloadDocOnly = true
      requestDocSettings()
    },
    onNewChat: () => {
      postNewChatDivider()
      loop.reset()
      memoryUpdater.reset()
      // A message queued behind the old conversation's run must not fire into the new one.
      pendingQueuedText = null
      if (directCallRunning) {
        // The call's late completion must not touch the new conversation (see runDirectCall).
        directCallGeneration++
        directCallRunning = false
      }
      // loop.reset() ends a model run without an onDone, so the stop button would stay up.
      ui.setBusy(false)
      beginConversation()
      // The prompt is shared by every window of this app; another window may have saved a newer one. The reply
      // (onDocSettingsLoaded) refreshes the box and starts this conversation again with it.
      requestDocSettings()
      ui.resetToEmpty()
      showPolicyNotices()
      // The skill list is fixed when the page starts. The host reloads the page only if the skill folders changed (by
      // the Marketplace or by hand). Posted after the divider above, which the host handles first: the reloaded page
      // opens on this empty chat.
      reloadWithNewSkills()
    },
    onModeChange: (mode: EditingMode) => {
      editingMode = mode
      // Task 4 Step 2: reset the override BEFORE pushing the new scope down,
      // so the UI never briefly shows the old (possibly narrower or wider)
      // registration against the new scope's tool set.
      registeredTools = null
      postMode(mode)
      ui.setToolScope(availableForMode(), availableForMode())
    },
    onModelChange: (provider, model) => {
      const current = getSettings()
      const slot = current.ai.providers[provider]
      // makeTransport reads the settings per request, so the next message uses it.
      setSettings({ ...current, ai: { provider: current.ai.provider, providers: { ...current.ai.providers, [provider]: { ...slot, model } } } })
    },
    onSettingsSave: (settings) => {
      const current = getSettings()
      const providers = {
        ...current.ai.providers,
        [settings.provider]: {
          apiKey: settings.apiKey || current.ai.providers[settings.provider]?.apiKey || '',
          model: settings.model || current.ai.providers[settings.provider]?.model || '',
          baseUrl: settings.baseUrl || current.ai.providers[settings.provider]?.baseUrl,
          viewImages: settings.viewImages,
        },
      }
      setSettings({
        ai: { provider: settings.provider, providers },
        skipTlsVerify: settings.skipTlsVerify,
        theme: settings.theme,
        lang: settings.lang,
        // Only present when saved from the full settings view (same gating
        // as docSystemMessage/registeredTools below) - fall back to the
        // current value when the payload omits them.
        reasoningEffort: settings.reasoningEffort ?? current.reasoningEffort,
        developerTools: settings.developerTools ?? current.developerTools,
      })
      postTlsBypass(getSettings().skipTlsVerify)
      // Folded into setSettings() above and applied immediately, same as theme,
      // so Save's effect (including picking 'default') is visible without
      // waiting for anything async (see `bootstrap.ts.md`).
      currentThemePref = settings.theme
      ui.setTheme(effectiveTheme(settings.theme))
      currentLangPref = settings.lang
      // Unlike theme (never self-applied by chat-ui.ts), an explicit en/he
      // choice is already applied by chat-ui.ts's own Save handler directly
      // (it can resolve that case itself) - only 'default' needs resolving
      // here, since that's the one value chat-ui.ts can't answer on its own.
      // Calling setLang unconditionally would just redo identical DOM work.
      if (settings.lang === 'default') ui.setLang(effectiveLang(settings.lang))
      // Task 9: registration itself already took effect live via
      // onToolRegistrationChange above - settings.registeredTools is an echo,
      // not applied here again. The doc message, however, is Save-gated (Task
      // 8 Step 5): persist it, but do NOT call beginConversation() - it must
      // not retroactively affect the conversation already in progress.
      if (settings.docSystemMessage !== undefined) {
        savedDocMessage = settings.docSystemMessage
        saveDocSettings(settings.docSystemMessage)
      }
    },
    // Tries the form's CURRENT (possibly unsaved) values, not getSettings() -
    // otherwise "Test connection" would silently test the last-saved config
    // instead of what the user just typed. A one-word prompt, no tools, and a
    // tiny token budget keep this cheap; the first delta proves the round
    // trip works without waiting for a full reply.
    // The provider's own model list for the form's current values (issue #212). The page's fetch is used, as for chat;
    // the form's TLS-bypass checkbox applies to this call, and the saved setting is put back afterwards.
    onListModels: async (form, refresh) => {
      if (managed?.models.length) return managed.models
      const request = connectionFor(form)
      postTlsBypass(request.skipTlsVerify)
      modelCallsInFlight++
      try {
        return await listModels({ provider: request.provider, apiKey: request.apiKey, baseUrl: request.baseUrl }, { refresh })
      } catch (e) {
        throw withoutKey(e)
      } finally {
        // Only the last call still running puts the saved setting back, so an overlapping call is not cut off mid-request.
        if (--modelCallsInFlight === 0) postTlsBypass(getSettings().skipTlsVerify)
      }
    },
    onSettingsTest: (form) => {
      const settings = connectionFor(form)
      return new Promise<string>((resolve, reject) => {
        const controller = new AbortController()
        const config: AiProviderConfig = { apiKey: settings.apiKey, model: settings.model, baseUrl: settings.baseUrl }
        let gotDelta = false
        streamForProvider(
          settings.provider,
          config,
          '',
          [{ role: 'user', text: 'Say "ok".' }],
          [],
          16,
          {
            onDelta: () => {
              if (gotDelta) return
              gotDelta = true
              controller.abort()
              resolve('Connection OK.')
            },
            onToolCall: () => {},
            signal: controller.signal,
          },
        )
          .then(() => {
            if (!gotDelta) resolve('Connection OK.')
          })
          .catch((e: unknown) => {
            // An abort triggered by our own success path above rejects too -
            // do not surface that as a failure.
            if (gotDelta) return
            reject(withoutKey(e))
          })
      })
    },
  })

  // Tell C# the starting editing mode. Without this it only ever hears about a mode
  // CHANGE, so until the user touched the menu each *Tools.ModeFor() fell back to its
  // Full Autonomy default and e.g. Word never turned TrackRevisions on in the UI's
  // default Track Changes mode (see `bootstrap.ts.md`).
  postMode(editingMode)
  showPolicyNotices()

  // Apply the persisted TLS-bypass preference on load too, not just after a
  // future Save - otherwise a user who enabled it last session would silently
  // go back to strict verification every time they reopen the document.
  postTlsBypass(getSettings().skipTlsVerify)

  // An explicit Light/Dark preference is known synchronously from localStorage,
  // so apply it immediately to avoid a flash of the wrong theme. 'default' has
  // no synchronous answer, so it waits for the async reply below (see
  // `bootstrap.ts.md`).
  if (currentThemePref !== 'default') ui.setTheme(currentThemePref)

  // Same idea for language - an explicit English/Hebrew preference is known
  // synchronously, so apply it immediately; 'default' waits for the async
  // reply below, same one-frame-flash tradeoff as theme.
  if (currentLangPref !== 'default') ui.setLang(currentLangPref)

  // A message sent while a run is already busy is queued here rather than
  // dropped, and dispatched in onDone below once the current run finishes.
  let pendingQueuedText: string | null = null

  let currentToolGroup: ReturnType<typeof ui.beginToolGroup> | null = null
  // The group only closes once text has genuinely streamed since it opened, so
  // back-to-back tool-only turns (no text between) share one incrementing group
  // instead of a separate box per turn (see `bootstrap.ts.md`).
  let textStreamedSinceGroup = false
  const activeSteps = new Map<string, ReturnType<ReturnType<typeof ui.beginToolGroup>['addStep']>>()
  function closeToolGroup(): void {
    currentToolGroup?.end()
    currentToolGroup = null
    textStreamedSinceGroup = false
  }

  // Sends a continuation instruction rather than re-running the user's
  // original prompt: the run may already have applied mutating tools to the
  // document, and replaying the prompt would apply them a second time.
  const CONTINUE_INSTRUCTION =
    'Your previous reply was cut off by the length limit. Continue exactly where it stopped. ' +
    'Do not repeat what you already wrote and do not re-apply any edits you already made.'

  // What the last model run was started with, so a failed run can be retried. A run that already changed the document is
  // not offered a retry: replaying it could apply the same edits twice (the loop drops a failed run from its history).
  let lastRunText = ''
  let lastRunTyped = ''
  let runMutated = false
  // `typed` is the user's own message behind this run, which memory is judged by; a continued reply still belongs to the last one.
  function startRun(text: string, typed?: string): void {
    lastRunText = text
    if (typed !== undefined) {
      lastRunTyped = typed
      memoryUpdater.add(redactModelKeys(typed))
    }
    runMutated = false
    loop.run(text)
  }
  // Takes the texts of the run that failed, not lastRunText and lastRunTyped: a later run may have replaced them by the time Retry is clicked.
  function retryRun(text: string, typed: string): void {
    if (loop.busy || directCallRunning) return
    ui.beginAssistantMessage()
    ui.setBusy(true)
    startRun(text, typed)
  }

  function continueRun(): void {
    if (loop.busy) return
    if (directCallRunning) {
      ui.showError(ui.translate('paletteBusy'))
      return
    }
    ui.beginAssistantMessage()
    ui.setBusy(true)
    // Not persisted to ChatStore as a user message - it is machine-generated
    // plumbing, not something the user typed, and would be confusing in
    // restored history.
    startRun(CONTINUE_INSTRUCTION)
  }

  // Only the user's own model API keys are redacted from what they type; tool inputs and results never are.
  function redactModelKeys(text: string): string {
    return Object.values(getSettings().ai.providers)
      .map((p) => p.apiKey)
      .filter((k): k is string => !!k && k.length >= 8)
      .reduce((out, k) => out.split(k).join('[REDACTED_API_KEY]'), text)
  }

  let directCallRunning = false
  // Bumped by New chat so a call that finishes afterwards is dropped, as AgentLoop does for model runs.
  let directCallGeneration = 0
  function runDirectCall(name: string, args: Record<string, unknown>, text: string): void {
    const call = { id: randomId(), name, input: args }
    const generation = directCallGeneration
    directCallRunning = true
    ui.addUserMessage(text)
    persistMessage('user', text)
    ui.setBusy(true, false)
    const group = ui.beginToolGroup()
    const step = group.addStep(name, args)
    void Promise.resolve(runTool(call))
      .catch((e: unknown): ToolExecution => ({ output: e instanceof Error ? e.message : String(e), isError: true, summary: name }))
      .then((execution) => {
        if (generation !== directCallGeneration) return
        // Release the panel first so a throw below can't leave it busy with every later message queued.
        directCallRunning = false
        ui.setBusy(false)
        step.complete({ output: execution.output, isError: execution.isError, mutated: execution.mutated })
        group.end()
        // The result is printed in the chat, not only kept inside the collapsed step.
        ui.endAssistantMessage(directResultText(name, execution.output, execution.isError))
        loop.recordToolExchange(text, call, execution)
        // A reply after the typed line keeps the exchange when the saved chat is restored (restore drops unanswered user lines).
        persistMessage('assistant', `${name}${execution.isError ? ' failed' : ''}: ${execution.output.replace(/\s+/g, ' ').slice(0, 200)}`)
        dispatchQueuedIfAny()
      })
  }

  // Dispatches a message queued via onSend while the previous run was busy -
  // the user bubble and persistence already happened at queue time, so this
  // only needs to start the model run (see `bootstrap.ts.md`).
  function dispatchQueuedIfAny(): void {
    if (pendingQueuedText === null) return
    const queued = pendingQueuedText
    pendingQueuedText = null
    ui.beginAssistantMessage()
    ui.setBusy(true)
    startRun(toModelText(queued, skills, loop.messages), queued)
  }

  const loop = new AgentLoop({
    transport: makeTransport(),
    toolset,
    redact: redactModelKeys,
    // Called every turn. The date line (todayContextLine()) is computed
    // fresh each call, on purpose - see its own comment. activeDocMessage
    // only changes at conversation-start boundaries - see beginConversation()
    // above - and is labeled explicitly as user-supplied so the model treats
    // it as standing instructions from the user, not as system policy.
    systemSuffix: () => '\n\n' + todayContextLine() + (promptContext ? '\n\n' + promptContext : '') + (activeDocMessage ? '\n\nDocument guidelines from the user:\n' + activeDocMessage : '') + catalogPrompt(skills) + memoryPrompt(memory),
    events: {
      onText: (text) => {
        textStreamedSinceGroup = true
        ui.updateAssistantMessage(text)
      },
      onToolStart: (call) => {
        // If text streamed into the current group's turn, this new tool
        // belongs in a FRESH group below that text - not appended into the
        // still-open group above it (which renders it out of chronological
        // order and leaves the midway reply unsealed, so a later turn's
        // streamed text overwrites it). Back-to-back tool-only turns (no text
        // between) still share one incrementing group.
        if (currentToolGroup && textStreamedSinceGroup) closeToolGroup()
        if (!currentToolGroup) currentToolGroup = ui.beginToolGroup()
        activeSteps.set(call.id, currentToolGroup.addStep(call.name, call.input))
      },
      onToolExecuted: (event) => {
        if (event.execution.mutated) runMutated = true
        activeSteps.get(event.call.id)?.complete({
          output: event.execution.output,
          isError: event.execution.isError,
          mutated: event.execution.mutated,
        })
        activeSteps.delete(event.call.id)
      },
      onTurnEnd: () => {
        // Only close here if text genuinely streamed since the group
        // opened - otherwise this was a back-to-back tool-only turn and the
        // group should stay open so the next turn's tools keep incrementing
        // the same count instead of starting a new box.
        if (textStreamedSinceGroup) closeToolGroup()
        // Freeze any midway reply as its own sealed bubble and bring the
        // thinking indicator back for the model-reasoning gap before the next
        // turn (onTurnEnd only fires for turns that called tools, so there is
        // always a next turn).
        ui.endTurn()
      },
      onDone: (result) => {
        closeToolGroup()
        const hasText = result.text.length > 0
        const finalText = hasText ? result.text : ui.translate('emptyReply')
        ui.endAssistantMessage(finalText)
        // A truncated turn that DID stream partial text keeps that text (set
        // above) and gets the notice appended below it, rather than being
        // treated as empty - `result.truncated`/`result.turnLimit` are
        // orthogonal to whether any text came through.
        if (result.truncated) ui.showNotice('truncated', () => continueRun())
        else if (result.turnLimit) ui.showNotice('turnLimit')
        ui.setBusy(false)
        // Persist only the model's actual text (or the localized empty
        // marker) - never the notice, which is UI state about this run, not
        // conversation content.
        persistMessage('assistant', finalText)
        dispatchQueuedIfAny()
      },
      onError: (error) => {
        closeToolGroup()
        const category = classifyError(error)
        const shown = category ? ui.translate(`err_${category}`) : error
        const placeholder = `[Error: ${shown}]`
        ui.endAssistantMessage('') // the red error line below is the only live display; the placeholder is for saved history
        persistMessage('assistant', placeholder)
        const retryText = runMutated ? '' : lastRunText
        const retryTyped = lastRunTyped
        ui.showError(shown, category ? error : undefined, retryText ? () => retryRun(retryText, retryTyped) : undefined)
        ui.setBusy(false)
        dispatchQueuedIfAny()
      },
    },
  })

  initBridge({
    onHistoryLoaded: (messages) => {
      ui.showHistoric(messages)
      // Saved "/skill" lines are expanded again, in order, so the model sees what it saw before the reload.
      const restored: Array<{ role: 'user' | 'assistant'; text: string }> = []
      for (const m of messages) restored.push({ role: m.role, text: m.role === 'user' ? toModelText(m.text, skills, restored as AgentMessage[]) : m.text })
      loop.restore(restored)
      memoryUpdater.reset(messages.filter((m) => m.role === 'user').map((m) => redactModelKeys(m.text)))
    },
    onSelectionChanged: (raw) => {
      latestSelectionContext = toSelectionContext(raw)
      ui.setSelectionScope(toSelectionScopeUpdate(raw))
    },
    // Task 8: "initial load" freezes the very first conversation's doc
    // message the moment it arrives (the pane's history/mode restore is
    // otherwise async too, so there is no earlier well-defined point to do
    // this at).
    onDocSettingsLoaded: (systemMessage) => {
      savedDocMessage = systemMessage
      ui.setDocSystemMessage(systemMessage)
      if (reloadDocOnly) { reloadDocOnly = false; return }
      beginConversation()
    },
    // Fires exactly once per pane lifetime - the one-shot reply to
    // requestOfficeTheme() below (see OfficeAi.Shared/OfficeTheme.cs; there
    // is no later push to handle, by design).
    onPaneChrome: (frameless) => ui.setFrameless(frameless, requestClosePane),
    onOfficeThemeLoaded: (officeTheme) => {
      lastKnownOfficeTheme = officeTheme
      if (currentThemePref === 'default') ui.setTheme(officeTheme)
    },
    // Fires exactly once per pane lifetime - the one-shot reply to
    // requestOfficeLanguage() below (see OfficeAi.Shared/OfficeLanguage.cs;
    // there is no later push to handle, by design).
    onOfficeLanguageLoaded: (officeLanguage) => {
      lastKnownOfficeLanguage = officeLanguage
      if (currentLangPref === 'default') ui.setLang(officeLanguage)
    },
    // Arrives when the host's lookup finishes (Outlook asks Exchange), possibly after the first turn; every later
    // turn's system prompt carries it.
    onPromptContextLoaded: (text) => {
      promptContext = text
    },
    // Grayed out until the reloaded page replaces this one; the draft survives in sessionStorage (chat-ui.ts).
    onSkillsReloading: (active) => ui.setLoadingSkills(active),
  })

  // Task 4: push the initial (scope-default, no override) tool registration
  // down to the settings view before the user ever opens it.
  ui.setToolScope(availableForMode(), availableForMode())

  requestHistory()
  requestDocSettings()
  requestOfficeTheme()
  requestPaneChrome()
  requestOfficeLanguage()
  requestPromptContext()

  function markSkillsChanged(): void {
    ui.showSkillsChanged()
  }

  return { skillsChanged: markSkillsChanged }
}
