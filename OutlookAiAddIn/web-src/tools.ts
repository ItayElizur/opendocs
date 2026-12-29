// Outlook add-in: Explorer-only, per-mailbox chat. Tool schemas mirror
// C:\dev\mcp-outlook as closely as the COM object model allows. Everything
// else (WebView2 bridge, settings, transport, chat-UI, AgentLoop) is shared.

const FOLDER = {
  type: 'string',
  description: 'Folder name: "inbox" (default), "sent", "drafts", "deleted", "junk", or any custom folder from list_folders - a bare name, or the full path as list_folders prints it for a subfolder (e.g. "[Gmail]\\Trash").',
}

const MESSAGE_ID = { type: 'string', description: 'Outlook EntryID from search_emails or the current selection.' }
// For the tools that also work on a meeting invitation sitting in the Inbox (search_emails shows type: meeting).
const MESSAGE_OR_MEETING_ID = { type: 'string', description: 'Outlook EntryID from search_emails or the current selection - an email, or a meeting invitation (type: meeting).' }

const EVENT_RECURRENCE = {
  type: 'object',
  description:
    'New events only. Makes this a recurring series. type is required: "daily", "weekly", "monthly", "monthlyNth"/"yearlyNth", or "yearly". If you omit days_of_week/day_of_month/instance/month_of_year for the type you chose, they default from start\'s own date - e.g. weekly defaults to start\'s day of week, monthly to start\'s day of month, monthlyNth/yearlyNth to start\'s day of week and which occurrence of it in the month start falls on. Pass them explicitly to override. interval defaults to 1 (every N days/weeks/months/years). At most one of count (end after N occurrences) or until (end by date) - omit both for no end date.',
  properties: {
    type: { type: 'string', enum: ['daily', 'weekly', 'monthly', 'monthlyNth', 'yearly', 'yearlyNth'] },
    interval: { type: 'number', description: 'Every N days/weeks/months/years. Default 1.' },
    days_of_week: { type: 'array', items: { type: 'string' }, description: 'e.g. ["monday","wednesday"] for weekly; exactly one day for monthlyNth/yearlyNth.' },
    day_of_month: { type: 'number', description: '1-31. Required for monthly and yearly.' },
    instance: { type: 'number', description: '1-4 for 1st-4th, 5 for "last". Required for monthlyNth/yearlyNth.' },
    month_of_year: { type: 'number', description: '1-12. Required for yearly and yearlyNth.' },
    count: { type: 'number', description: 'End after N occurrences. Mutually exclusive with until.' },
    until: { type: 'string', description: 'End by this date. Mutually exclusive with count.' },
  },
  required: ['type'],
}

// draft_event and send_event take the same arguments; action picks new / edit / cancel.
const EVENT_PROPS = {
  action: { type: 'string', enum: ['new', 'edit', 'cancel'], description: 'Default "new". "edit" and "cancel" act on an existing event and need event_id.' },
  event_id: { type: 'string', description: 'Required for edit and cancel (from list_events or get_event).' },
  occurrence_date: { type: 'string', description: 'For edit/cancel of a recurring event: the date of the single occurrence to act on (from list_events\' start value). Omit to act on the whole series. Cannot be combined with required_attendees/optional_attendees. Cancelling one occurrence cannot be undone.' },
  subject: { type: 'string' },
  start: { type: 'string', description: 'Date-time, e.g. "2026-09-01T14:00". For edit, must be given together with end.' },
  end: { type: 'string', description: 'Date-time. For edit, must be given together with start.' },
  location: { type: 'string' },
  body: { type: 'string' },
  required_attendees: { type: 'string', description: 'Comma-separated emails or "Name <email>". New: attendees make it a meeting. Edit: replaces the whole required-attendee list, omit to leave it unchanged; whole-series/non-recurring only.' },
  optional_attendees: { type: 'string', description: 'Comma-separated emails or "Name <email>". Same rules as required_attendees, for the optional list.' },
  recurrence: EVENT_RECURRENCE,
  store_id: { type: 'string', description: 'Only needed for an event_id from a shared calendar (see list_events\' store_id field). Whether the action succeeds depends entirely on your actual Outlook/Exchange permissions for that calendar.' },
}

export const ALL_OUTLOOK_TOOLS = [
  {
    name: 'insert_skill_email',
    description:
      'Puts an example email that a skill saved (its templates/email.msg) into a draft with its ORIGINAL formatting: fonts, colors and links as they were. Use it instead of retyping the email with edit_current_body, whose html cannot carry links or colors. In an email window it inserts at the top of the open draft (the signature and any quoted original stay below; the user can undo with Ctrl+Z) and fills the subject only when it is empty; in the main window it opens a new draft. Attaching works without the .msg too (path left out): attach true or files, taken from the skill\'s own folder. Pass attach true when the skill says the saved attachments should go with the email. Edit the text afterwards with edit_current_body (replace a passage). Read the file first with read_skill_file to know what it says.',
    inputSchema: {
      type: 'object',
      properties: {
        skill: { type: 'string', description: 'The skill name.' },
        path: { type: 'string', description: 'The .msg file of the skill, as listed when the skill loads, e.g. templates/email.msg. Leave it out to only attach files.' },
        attach: { type: 'boolean', description: 'true attaches every file the skill saved with its email (templates/email-attachments/) to the draft as real attachments. Default false.' },
        files: { type: 'array', items: { type: 'string' }, description: 'Paths of files of the skill to attach, as listed when the skill loads. Only files the skill holds: an attachment of a mailbox email is never copied into a skill or into a draft by another tool.' },
      },
      required: ['skill'],
    },
  },
  {
    name: 'insert_image',
    description:
      'Puts an image (png, jpg, jpeg, gif) from a full local path into an email body, inline. A file of a skill works: pass the full path read_skill_file gives. ' +
      'position: "start", "end" (default) or "after_text" with afterText (works in an open draft). widthPoints/heightPoints are optional (a wide image is shrunk to 400 pt), align left|center|right, altText. ' +
      'In the main window it opens a new draft with the image; in a draft window it adds to that draft.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Full local path of the image: a file of a skill (the path read_skill_file gives) or one saved by get_attachment; no other folder.' },
        position: { type: 'string', enum: ['start', 'end', 'after_text'] },
        afterText: { type: 'string' },
        widthPoints: { type: 'number' },
        heightPoints: { type: 'number' },
        align: { type: 'string', enum: ['left', 'center', 'right'] },
        altText: { type: 'string' },
      },
      required: ['path'],
    },
  },
  {
    name: 'add_attachment',
    description:
      'Attaches a file of any type to a draft. Only a file a skill holds (pass the full path read_skill_file gives) or one get_attachment saved can be attached. ' +
      'In the main window it opens a new draft with the file attached; in a draft window it adds to that draft. A file already attached by that name is not added again.',
    inputSchema: {
      type: 'object',
      properties: { path: { type: 'string', description: 'Full local path of the file.' } },
      required: ['path'],
    },
  },
  {
    name: 'remove_attachment',
    description:
      'Removes one file attachment from the draft in this window, by its file name (get_current_item lists the attachments). Only in a draft window. A picture shown in the body is not a file attachment and is refused: remove it from the body instead.',
    inputSchema: {
      type: 'object',
      properties: { name: { type: 'string', description: 'The attachment file name, e.g. report.pdf.' } },
      required: ['name'],
    },
  },
  {
    name: 'search_emails',
    description:
      'Lists or searches a folder, newest first. With no query/date/sender/recipient filter it simply lists the most recent messages using Outlook\'s fast table API (unread_only limits to unread). With filters it searches server-side (Outlook Restrict/DASL) by text (subject+body), date range, and/or sender, falling back to a capped scan only if the filter cannot be pushed down; recipient is matched client-side. Returns message_id (EntryID), subject, sender, received time, unread flag, and has_attachments.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Text matched against subject and body (contains).' },
        folder: FOLDER,
        start_date: { type: 'string', description: 'Only messages on/after this date (YYYY-MM-DD).' },
        end_date: { type: 'string', description: 'Only messages on/before this date (YYYY-MM-DD).' },
        sender: { type: 'string', description: 'Sender email or display-name fragment.' },
        recipient: { type: 'string', description: 'To/CC email or name fragment (client-side filter, capped scan).' },
        limit: { type: 'number', description: 'Max messages (default 20).' },
        unread_only: { type: 'boolean' },
      },
      required: [],
    },
  },
  {
    name: 'apply_search',
    description:
      "Applies a search to the user's actual Outlook window - navigates to the folder and runs the search there, so the user sees the same results you found. Use after search_emails once you know what's relevant; reuses the same query/date/sender filters.",
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Text matched against subject and body (contains).' },
        folder: FOLDER,
        start_date: { type: 'string', description: 'Only messages on/after this date (YYYY-MM-DD).' },
        end_date: { type: 'string', description: 'Only messages on/before this date (YYYY-MM-DD).' },
        sender: { type: 'string', description: 'Sender email or display-name fragment.' },
        scope: {
          type: 'string',
          enum: ['current_folder', 'subfolders', 'mailbox', 'all_mailboxes'],
          description:
            'How far to search beyond the given folder. "current_folder" (default) - just that folder. "subfolders" - that folder and its subfolders. "mailbox" - every folder in the current mailbox. "all_mailboxes" - every account configured in Outlook.',
        },
      },
      required: [],
    },
  },
  {
    name: 'get_email',
    description:
      'Full message (for a meeting invitation, also the start/end, location, organizer, attendees and your response): body (capped), To/CC recipients, conversation id/topic, importance, and an attachments list with each attachment\'s 1-based index, name, type, and size (feed the index to get_attachment).',
    inputSchema: { type: 'object', properties: { message_id: MESSAGE_OR_MEETING_ID, folder: FOLDER }, required: ['message_id'] },
  },
  {
    name: 'open_email',
    description: 'Opens a message in its own Outlook reading window (like double-clicking it) so the user can see it directly. Read-only.',
    inputSchema: { type: 'object', properties: { message_id: MESSAGE_OR_MEETING_ID, folder: FOLDER }, required: ['message_id'] },
  },
  {
    name: 'get_attachment',
    description:
      'Saves one attachment to a local file and returns its path. For text files and Office documents (.docx/.xlsx/.pptx) it also returns extracted_text. PDFs and images return the path only. OLE and linked attachments cannot be fetched.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: MESSAGE_ID,
        attachment_index: { type: 'number', description: '1-based index from get_email\'s attachments list.' },
        folder: FOLDER,
      },
      required: ['message_id', 'attachment_index'],
    },
  },
  {
    name: 'list_folders',
    description: 'Lists mail folders (with item and unread counts) in your own mailbox - not shared mailboxes, Public Folders, or SharePoint lists - for use as folder / destination arguments.',
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'create_folder',
    description: 'Creates a new mail folder in your own mailbox. Fails if a folder with that name already exists in the parent. Returns the folder name and folder_id; use the name as move_email destination. Creating a folder is a separate step from moving messages. Undo removes it (to Deleted Items) only while it is still empty.',
    inputSchema: {
      type: 'object',
      properties: { name: { type: 'string', description: 'New folder name (no backslash).' }, parent: { type: 'string', description: 'Parent folder name or path (see list_folders), or "\\" for the mailbox root beside Inbox. Default: Inbox.' } },
      required: ['name'],
    },
  },
  {
    name: 'rename_folder',
    description: 'Renames a mail folder. Fails if a sibling already has the new name, and for built-in folders (Inbox, Sent, Drafts, Deleted Items, ...).',
    inputSchema: {
      type: 'object',
      properties: { folder: { type: 'string', description: 'The existing folder: name or path as list_folders prints it.' }, name: { type: 'string', description: 'The new folder name (no backslash).' } },
      required: ['folder', 'name'],
    },
  },
  {
    name: 'move_folder',
    description: 'Moves a mail folder, with its contents, under another folder. Fails if the target already has a folder of that name, if the target is inside the folder itself, and for built-in folders. Cannot move into Deleted Items: use delete_folder.',
    inputSchema: {
      type: 'object',
      properties: { folder: { type: 'string', description: 'The existing folder: name or path as list_folders prints it.' }, parent: { type: 'string', description: 'The new parent folder (name or path, see list_folders), or "\\" for the mailbox root beside Inbox.' } },
      required: ['folder', 'parent'],
    },
  },
  {
    name: 'delete_folder',
    description: 'Deletes a mail folder by moving it, with its messages, to Deleted Items (not permanent; undo_last_action restores it). Requires Actions with approval mode or higher. Refuses built-in folders and folders already in Deleted Items. Ask the user before deleting a folder that holds messages.',
    inputSchema: {
      type: 'object',
      properties: { folder: { type: 'string', description: 'The existing folder: name or path as list_folders prints it.' } },
      required: ['folder'],
    },
  },
  {
    name: 'search_contacts',
    description:
      'Resolves a name or email fragment against Exchange via server-side ambiguous-name resolution (EWS ResolveName): your personal Contacts first, then the Global Address List. Each result line is "- Name <email>", or "- Name (Directory Label) <email>" when the directory\'s own display name differs from the person\'s actual name (e.g. an org-formatted label like "Department/Unit/Title") - the leading name is always the one to match against your query; the parenthesized label is just extra context, not a second candidate. A result with no parenthesized label and only a label-like name (e.g. a shared/role mailbox like "IT Helpdesk") has no separate person name available. Work, mobile and home phone numbers are appended as "[work ..., mobile ..., home ...]" when the directory has them. A query shaped like org/unit/person is a hierarchy: search the person (last segment) first, then org/unit/person, then org/unit, then org, stopping at the first query that returns at least one clear match (or once you have as many matches as the result limit). On-prem Exchange only; returns a clear error if Exchange cannot be reached.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Name or email fragment (2+ characters recommended).' },
        limit: { type: 'number', description: 'Default 10.' },
      },
      required: ['query'],
    },
  },
  {
    name: 'get_group_members',
    description:
      "Lists who is in an Exchange distribution group (one level). Pass the group's name or address; if the name matches several groups the call returns the candidates instead of guessing, so retry with one address. Members that are themselves groups end with [group]: call this again with that group's address to expand it. Personal contact groups and dynamic distribution groups cannot be expanded. On-prem Exchange only; returns a clear error if Exchange cannot be reached. Use search_contacts first when you only have a partial name: its results mark groups with [group].",
    inputSchema: {
      type: 'object',
      properties: {
        group: { type: 'string', description: "The group's name or email address." },
        limit: { type: 'number', description: 'Most members to list. Default 50; the result still says how many there are.' },
      },
      required: ['group'],
    },
  },
  {
    name: 'get_member_groups',
    description:
      "Lists the Exchange distribution groups a person (or another group) is a direct member of. Pass an exact name or email address; if it does not resolve to one address-book entry the call says so, then use search_contacts to find the address. Lists group names only. Runs inside Outlook, so it can be slow for someone in very many groups: at most 'limit' are listed, and the result gives the real total.",
    inputSchema: {
      type: 'object',
      properties: {
        member: { type: 'string', description: "The person's (or group's) name or email address." },
        limit: { type: 'number', description: 'Most groups to list. Default 50.' },
      },
      required: ['member'],
    },
  },
  {
    name: 'list_events',
    description:
      'Lists calendar events in a date range (expands recurring meetings). Returns event_id, subject, start/end, location, organizer, and your response status. Recurring instances share the master event_id. Pass mailbox to view someone else\'s calendar instead of your own, if they\'ve granted you access to it in Exchange - visibility depends on what sharing level they set (full details, free/busy only, or none); Outlook applies that automatically, but the exact behavior at each level hasn\'t been independently verified by this add-in. Shared-calendar results include a store_id field - pass it to get_event or any calendar-editing tool (draft_event/send_event with action edit or cancel, respond_meeting, draft_email with event_id, set_event_categories, set_event_availability) to act on that specific event. Whether the action actually succeeds is governed entirely by your real Outlook/Exchange permissions on that calendar, the same as if you\'d done it through Outlook\'s own UI - this add-in does not add its own extra restriction on top of that.',
    inputSchema: {
      type: 'object',
      properties: {
        start_date: { type: 'string', description: 'Range start, inclusive (YYYY-MM-DD). Default today.' },
        end_date: { type: 'string', description: 'Range end, inclusive (YYYY-MM-DD). Default +7 days.' },
        limit: { type: 'number', description: 'Default 50.' },
        mailbox: { type: 'string', description: 'Email address of the calendar owner to view. Omit to view your own calendar.' },
      },
      required: [],
    },
  },
  {
    name: 'get_event',
    description: 'Full calendar event: body, required/optional attendees, location, organizer, response status. Pass store_id (from list_events\' calendar_owner results) when event_id came from someone else\'s shared calendar - omit it for your own events. Whether this succeeds depends entirely on your actual Outlook/Exchange permissions for that calendar, the same as opening the event in Outlook itself.',
    inputSchema: {
      type: 'object',
      properties: { event_id: { type: 'string' }, store_id: { type: 'string', description: 'Only needed for an event_id from a shared calendar (see list_events\' store_id field).' } },
      required: ['event_id'],
    },
  },
  {
    name: 'find_meeting_slots',
    description:
      "Finds open meeting times for you plus one or more attendees, using their Outlook free/busy. Ranked by how many people are free (so a best partial match still comes back if nobody is free for the whole group). Uses your mailbox's work days (read from Exchange; Sun-Thu if that can't be read). Work hours are different: the mailbox's are often left at Outlook's default, so unless the user already gave hours, ask them to confirm their hours first and pass start_hour/end_hour. Feed a returned slot to draft_event.",
    inputSchema: {
      type: 'object',
      properties: {
        attendees: { type: 'string', description: 'Comma-separated emails (or "Name <email>") besides yourself. Required, except in a meeting window of its own, where leaving it out uses the attendees of the meeting open there.' },
        duration_minutes: { type: 'number' },
        start_date: { type: 'string', description: 'Range start (YYYY-MM-DD). Defaults to the work-week rule above.' },
        end_date: { type: 'string', description: 'Range end (YYYY-MM-DD).' },
        start_hour: { type: 'number', description: "Earliest hour to consider, as confirmed with the user. Without it, the mailbox's work-day start (often not set by the user), or 9 if that can't be read." },
        end_hour: { type: 'number', description: "Latest hour, exclusive, as confirmed with the user. Without it, the mailbox's work-day end (often not set by the user), or 18 if that can't be read." },
        limit: { type: 'number', description: 'Max slots to return (default 5).' },
      },
      required: ['duration_minutes'],
    },
  },
  {
    name: 'list_color_categories',
    description:
      'Lists the color tags (Outlook "Categories") available to apply to events, mail, or tasks - each with its name and color. Use this to see valid names before calling set_event_categories, or valid colors before set_category_color.',
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'list_tasks',
    description:
      'Lists tasks (open only by default) via Outlook\'s table API: real Tasks-folder tasks, plus emails flagged for follow-up ("mark as task") by default. Returns task_id, kind (task or flagged_email), subject, due/start dates, and completion state. flagged_email rows also include a folder name - pass it as update_task\'s folder param if the email isn\'t in your default mailbox.',
    inputSchema: {
      type: 'object',
      properties: {
        limit: { type: 'number', description: 'Default 50.' },
        include_completed: { type: 'boolean' },
        include_flagged_emails: { type: 'boolean', description: 'Include emails flagged for follow-up alongside real tasks. Default true.' },
      },
      required: [],
    },
  },
  {
    name: 'mark_email_read',
    description: 'Marks a message as read, or as unread with read: false.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: MESSAGE_OR_MEETING_ID,
        read: { type: 'boolean', description: 'true (default) marks it read; false marks it unread.' },
        folder: FOLDER,
      },
      required: ['message_id'],
    },
  },
  {
    name: 'flag_email_important',
    description: 'Sets a message\'s importance to High (important:true, default) or Normal (important:false).',
    inputSchema: {
      type: 'object',
      properties: { message_id: MESSAGE_OR_MEETING_ID, important: { type: 'boolean' }, folder: FOLDER },
      required: ['message_id'],
    },
  },
  {
    name: 'move_email',
    description: 'Moves a message to another folder. Returns the NEW message_id (EntryID changes on move).',
    inputSchema: {
      type: 'object',
      properties: { message_id: MESSAGE_ID, destination: { type: 'string', description: 'Target folder name (see list_folders).' }, folder: FOLDER },
      required: ['message_id', 'destination'],
    },
  },
  {
    name: 'delete_email',
    description: 'Moves a message (or any other item in a mail folder, such as a meeting invitation) to Deleted Items. permanent:true removes it for good, which is irreversible, requires Actions with approval mode or higher, and works only on an item already in Deleted Items - delete it without permanent first, then pass the message_id that call returns (the move changes the id), and ask the user before deleting permanently. Otherwise omit permanent or set it to false.',
    inputSchema: {
      type: 'object',
      properties: { message_id: MESSAGE_ID, permanent: { type: 'boolean' }, folder: FOLDER },
      required: ['message_id'],
    },
  },
  {
    name: 'undo_last_action',
    description:
      "Reverses YOUR most recent action in this chat (call repeatedly to step further back). Covers mark_email_read (read or unread), flag_email_important, move_email, create_folder (only while the folder is still empty), rename_folder, move_folder, delete_folder (moves it back out of Deleted Items), " +
      'delete_email (non-permanent - moves it back out of Deleted Items), create_task, update_task, set_reminder, set_email_reminder, set_event_categories, ' +
      'set_category_color, set_event_availability, send_event with action edit on a plain (non-meeting) event that is not becoming a meeting in that call - a non-recurring event, a single occurrence, or a whole recurring series\' subject/body/location only (not a time change), send_event with action cancel on a plain or already-canceled whole event (moved back out of Deleted Items), and send_event with action new without attendees (moved to Deleted Items). Sends, meeting invites, respond_meeting, send_event cancel on a still-active organized meeting, send_event cancel on any single occurrence (always, whether plain or meeting - Outlook has no API to restore a deleted occurrence), send_event edit whenever it sends an update or changes a whole recurring series\' time, and permanent deletes ' +
      "can't be reversed and block undo past them. Never touches changes the user made directly in Outlook, and refuses if the item was changed since. " +
      'A move changes message_id - use the one in the result.',
    inputSchema: { type: 'object', properties: {} },
  },
  {
    name: 'redo_last_action',
    description:
      'Re-applies the action most recently reversed by undo_last_action. Only available until you make a new change.',
    inputSchema: { type: 'object', properties: {} },
  },
  {
    name: 'respond_meeting',
    description: 'Responds to a meeting invitation - accept, tentative or decline - and notifies the organizer (unless silent is true). Pass message to add a comment to the response. To write to the organizer or attendees instead of responding, use draft_email with event_id.',
    inputSchema: {
      type: 'object',
      properties: {
        response: { type: 'string', enum: ['accept', 'tentative', 'decline'] },
        event_id: { type: 'string', description: 'A calendar event_id (list_events), or the id of a meeting invitation from search_emails (type: meeting).' },
        message: { type: 'string', description: 'Optional comment sent to the organizer along with the response. Not allowed with silent.' },
        silent: { type: 'boolean', description: 'Default false. true records your response in your own calendar without sending anything to the organizer.' },
        store_id: { type: 'string', description: 'Only needed for an event_id from a shared calendar (see list_events\' store_id field). Whether the action succeeds depends entirely on your actual Outlook/Exchange permissions for that calendar.' },
      },
      required: ['response', 'event_id'],
    },
  },
  {
    name: 'set_event_categories',
    description:
      'Colors a calendar event with one or more color tags (Outlook "Categories"), shown as a colored block on the event. Pass names from list_color_categories, comma-separated for more than one; an empty/omitted categories clears all tags from the event. A name not yet in the master list is auto-added with an arbitrary color - call set_category_color first to control it.',
    inputSchema: {
      type: 'object',
      properties: {
        event_id: { type: 'string' },
        categories: { type: 'string', description: 'Comma-separated color tag name(s), e.g. "Urgent, Travel". Omit or pass "" to clear.' },
        store_id: { type: 'string', description: 'Only needed for an event_id from a shared calendar (see list_events\' store_id field). Whether the action succeeds depends entirely on your actual Outlook/Exchange permissions for that calendar.' },
      },
      required: ['event_id'],
    },
  },
  {
    name: 'set_category_color',
    description: 'Creates a new color tag, or changes an existing one\'s color, in the shared master list used by set_event_categories.',
    inputSchema: {
      type: 'object',
      properties: {
        name: { type: 'string', description: 'Color tag name, e.g. "Urgent".' },
        color: {
          type: 'string',
          description: 'One of: None, Red, Orange, Peach, Yellow, Green, Teal, Olive, Blue, Purple, Maroon, Steel, Dark Steel, Gray, Dark Gray, Black, Dark Red, Dark Orange, Dark Peach, Dark Yellow, Dark Green, Dark Teal, Dark Olive, Dark Blue, Dark Purple, Dark Maroon.',
        },
      },
      required: ['name', 'color'],
    },
  },
  {
    name: 'set_event_availability',
    description:
      'Sets a calendar event\'s "Show As" availability (Free/Tentative/Busy/Out of Office/Working Elsewhere) - the same dropdown Outlook\'s appointment form shows. Nothing to do with color tags/categories.',
    inputSchema: {
      type: 'object',
      properties: {
        event_id: { type: 'string' },
        availability: { type: 'string', enum: ['free', 'tentative', 'busy', 'outOfOffice', 'workingElsewhere'] },
        store_id: { type: 'string', description: 'Only needed for an event_id from a shared calendar (see list_events\' store_id field). Whether the action succeeds depends entirely on your actual Outlook/Exchange permissions for that calendar.' },
      },
      required: ['event_id', 'availability'],
    },
  },
  {
    name: 'create_task',
    description: 'Creates a task in the default Tasks folder.',
    inputSchema: {
      type: 'object',
      properties: {
        subject: { type: 'string' },
        body: { type: 'string' },
        due_date: { type: 'string', description: 'YYYY-MM-DD or a full date-time.' },
        start_date: { type: 'string' },
        reminder_time: { type: 'string', description: 'Date-time for a reminder.' },
        importance: { type: 'string', enum: ['low', 'normal', 'high'] },
      },
      required: ['subject'],
    },
  },
  {
    name: 'update_task',
    description:
      'Updates an existing task, or a flagged-for-follow-up email (task_id from list_tasks\' "flagged_email" rows) - subject/status/percent_complete only apply to real tasks. Only the fields you pass change. mark_complete:true completes it.',
    inputSchema: {
      type: 'object',
      properties: {
        task_id: { type: 'string' },
        folder: { type: 'string', description: 'Only needed for a flagged email outside your default mailbox - use the folder name from its list_tasks row.' },
        subject: { type: 'string' },
        due_date: { type: 'string' },
        start_date: { type: 'string' },
        status: { type: 'string', enum: ['notStarted', 'inProgress', 'waiting', 'deferred', 'complete'] },
        percent_complete: { type: 'number' },
        mark_complete: { type: 'boolean' },
      },
      required: ['task_id'],
    },
  },
  {
    name: 'set_reminder',
    description: 'Sets (or clears) a reminder on an appointment or task, by its EntryID.',
    inputSchema: {
      type: 'object',
      properties: {
        item_id: { type: 'string', description: 'EntryID of an appointment or task.' },
        reminder_time: { type: 'string', description: 'Date-time. Required unless clear:true.' },
        clear: { type: 'boolean' },
      },
      required: ['item_id'],
    },
  },
  {
    name: 'set_email_reminder',
    description: 'Flags an email for follow-up with an optional due date and reminder time.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: MESSAGE_ID,
        due_date: { type: 'string', description: 'YYYY-MM-DD or date-time.' },
        reminder_time: { type: 'string', description: 'Date-time for the reminder pop-up.' },
        mark_interval: { type: 'string', enum: ['today', 'tomorrow', 'thisWeek', 'nextWeek', 'noDate'] },
        folder: FOLDER,
      },
      required: ['message_id'],
    },
  },
  {
    name: 'draft_email',
    description:
      'Opens an Outlook window, pre-filled, for the user to review and send - never sends anything itself. action "new" (default) starts a new email; "reply", "reply_all" and "forward" open Outlook\'s own reply, reply-all or forward of an existing email (message_id) or calendar meeting (event_id). For a forward, `to` is optional here - the user can fill it in.',
    inputSchema: {
      type: 'object',
      properties: {
        action: { type: 'string', enum: ['new', 'reply', 'reply_all', 'forward'], description: 'Default "new" (a brand-new email). "reply", "reply_all" and "forward" act on an existing item: pass message_id for an email, or event_id for a calendar meeting (its invitation email).' },
        message_id: MESSAGE_OR_MEETING_ID,
        event_id: { type: 'string', description: 'For reply/reply_all/forward of a calendar meeting instead of an email: a calendar event_id, or the id of a meeting invitation from search_emails (type: meeting). If the invitation email is gone (deleted, archived), reply and reply_all go as a new message to the organizer (and attendees) quoting the event, and forward attaches the event as iCalendar; replying to a meeting the user organizes fails.' },
        to: { type: 'string', description: 'Recipients, comma-separated. For new emails and forwards.' },
        subject: { type: 'string', description: 'New emails only.' },
        body: { type: 'string', description: 'Message text. Blank line = new paragraph. Write lists as lines starting "- " or "1. " (indent two spaces to nest) and they become real bullets/numbering; no markdown or HTML. For reply/forward it goes above the quoted original.' },
        folder: FOLDER,
        store_id: { type: 'string', description: 'Only needed for an event_id from a shared calendar (see list_events\' store_id field).' },
      },
      required: [],
    },
  },
  {
    name: 'draft_event',
    description:
      'Opens an Outlook calendar window for the user to review - never saves, sends or cancels anything itself. action "new" (default) opens a new appointment/meeting, pre-filled; with attendees it becomes a meeting request, and recurrence makes it a repeating series. action "edit" opens an existing event (event_id) with the requested changes already applied but unsaved - any combination of start+end (together), subject, body, location, required_attendees, optional_attendees, at least one. action "cancel" opens an existing event (event_id) unchanged, for the user to cancel it themselves (Cancel Meeting/Send Cancellation for a meeting they organize, Delete for a plain appointment). Edit and cancel only work on events the user organizes or plain appointments - for a meeting the user only attends, use respond_meeting (Actions with approval or above) or draft_email with event_id to write to the organizer. Omit occurrence_date to act on the whole series (or a non-recurring event); pass occurrence_date to target one occurrence - occurrence-level edits can only change start/end/subject/body/location, not attendees. To add/remove specific attendees while keeping others, read the current list with get_event first and pass the full new list.',
    inputSchema: { type: 'object', properties: EVENT_PROPS, required: [] },
  },
  {
    name: 'send_email',
    description:
      'Sends immediately - NO review window, no draft. Only available in Full autonomy. Same arguments as draft_email (action new/reply/reply_all/forward); `to` is required for new emails and forwards. Prefer draft_email unless the user clearly wants this sent right now, with no chance to review it first.',
    inputSchema: {
      type: 'object',
      properties: {
        action: { type: 'string', enum: ['new', 'reply', 'reply_all', 'forward'], description: 'Default "new" (a brand-new email). "reply", "reply_all" and "forward" act on an existing item: pass message_id for an email, or event_id for a calendar meeting (its invitation email).' },
        message_id: MESSAGE_OR_MEETING_ID,
        event_id: { type: 'string', description: 'For reply/reply_all/forward of a calendar meeting instead of an email: a calendar event_id, or the id of a meeting invitation from search_emails (type: meeting). If the invitation email is gone (deleted, archived), reply and reply_all go as a new message to the organizer (and attendees) quoting the event, and forward attaches the event as iCalendar; replying to a meeting the user organizes fails.' },
        to: { type: 'string', description: 'Recipients, comma-separated. For new emails and forwards.' },
        subject: { type: 'string', description: 'New emails only.' },
        body: { type: 'string', description: 'Message text. Blank line = new paragraph. Write lists as lines starting "- " or "1. " (indent two spaces to nest) and they become real bullets/numbering; no markdown or HTML. For reply/forward it goes above the quoted original.' },
        folder: FOLDER,
        store_id: { type: 'string', description: 'Only needed for an event_id from a shared calendar (see list_events\' store_id field).' },
      },
      required: [],
    },
  },
  {
    name: 'send_event',
    description:
      'Creates, edits or cancels a calendar event immediately - NO review window. Only available in Full autonomy. Same arguments as draft_event (action new/edit/cancel); start and end are required for new. A new event with attendees sends the invite right away; an edit that results in a meeting sends the update notice; cancelling a meeting the user organizes sends the cancellation notice, then removes it from the calendar. A plain appointment, or an already-canceled event, is just removed (nothing to notify) - cancel is the only way to dismiss an already-canceled event. Prefer draft_event unless the user clearly wants this done right now, with no chance to review it first. Edit and cancel refuse a meeting the user only attends (not the organizer) - use respond_meeting with response decline for those, or Outlook\'s own "Propose New Time" to suggest a new time. Cancelling a single occurrence can NEVER be undone, since Outlook has no API to restore a deleted occurrence.',
    inputSchema: { type: 'object', properties: EVENT_PROPS, required: [] },
  },
]

// The item window's own tools (ItemPaneHost.cs): they act on the email, appointment or meeting open in that window,
// never on an id.
const RECIPIENT_LIST = { type: 'array', items: { type: 'string' } }
export const ITEM_WINDOW_TOOLS = [
  {
    name: 'get_current_item',
    description:
      'Reads the email, appointment or meeting open in this window, in full: subject, every recipient or attendee with their kind (and each attendee\'s response), times, location, recurrence, reminder, show-as, categories, and the whole body as text (signature and quoted thread included). Call it before changing anything, and again when an edit says the text was not found, since the user may have typed since.',
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'edit_current_body',
    description:
      "Edits the body of the item in this window in place, keeping its formatting, signature and quoted original; the user can undo each edit with Ctrl+Z. Either replace a passage: find (copied exactly from get_current_item's body, line breaks as newlines) and replace_with (an empty string deletes it). Or add text: insert and at. WHERE TEXT CAN GO: at start is the very top of the body; at end is the end of the user's OWN text, just above the quoted original (the earlier email a reply answers or a forward carries) and above any signature Outlook added; at cursor is where the user's cursor is. A new sign-off or signature goes at end. Text is never added below the quoted original, and the quoted original (marked in get_current_item) belongs to someone else: a find that matches only text in it, or a cursor inside it, is refused. FORMATTING AND TABLES: plain insert/replace_with text has no formatting. For bold, italic, underline, lists or a table pass html instead of insert/replace_with (same find / at rules): a restricted subset, well-formed XHTML with no attributes - <p> <h1>-<h3> <ul>/<ol>/<li> (a nested list goes after the text of its <li>, with nothing after it, e.g. <ul><li>Dairy<ul><li>Milk</li></ul></li></ul>) <b> <i> <u> <br/>, and <table> with <tr> rows of <th>/<td> cells holding text (a table is how you add one; <th> cells are bold). To restyle text that is already there (font, size, colour, bold, italic, underline, strikethrough, highlight) pass find with format instead. Prefer html for whole paragraphs or blocks; to restyle a few words use format. Rewrite in several smaller edits rather than one huge one. Nothing is sent or saved.",
    inputSchema: {
      type: 'object',
      properties: {
        find: { type: 'string', description: 'The exact passage to replace, from the current body. Must appear once, or pass match.' },
        replace_with: { type: 'string', description: 'The new text for that passage. Line breaks as \n.' },
        match: { type: 'number', description: 'Which occurrence of find to replace, when it appears more than once (1 = first). Only after an error listed them.' },
        insert: { type: 'string', description: 'Text to add. Line breaks as \n.' },
        html: { type: 'string', description: 'Rich content instead of insert (with at) or replace_with (with find). It is block content: every <p>, list and table starts new paragraphs, so inside a sentence it splits the sentence; to change how a word or phrase looks use format instead. <p> <h1>-<h3> <ul>/<ol>/<li> <b> <i> <u> <br/> and <table> with <tr>/<th>/<td>. Well-formed XHTML, no attributes.' },
        format: {
          type: 'object',
          description: 'With find only: restyle that passage in place, leaving its text. Pass at least one property.',
          properties: {
            bold: { type: 'boolean' }, italic: { type: 'boolean' }, underline: { type: 'boolean' }, strike: { type: 'boolean' },
            font: { type: 'string', description: 'Font name, e.g. Calibri.' },
            size_pt: { type: 'number', description: 'Size in points.' },
            color: { type: 'string', description: 'Hex colour, e.g. #1F4E79.' },
            highlight: { type: 'string', description: 'none, yellow, brightGreen, turquoise, pink, blue, red, darkBlue, teal, green, violet, darkRed, darkYellow, gray50, gray25, black or white.' },
          },
        },
        at: { type: 'string', enum: ['start', 'end', 'cursor'], description: "Where to add insert: start = top of the body; end = end of the user's own text, above the quoted original and any signature Outlook added; cursor = the user's cursor." },
      },
      required: [],
    },
  },
  {
    name: 'set_current_fields',
    description:
      'Changes fields of the item in this window, never its body. Nothing is sent or saved: the user presses Send (or Send Update) themselves. For an email: subject, importance, recipients. For an appointment or meeting: subject, start, end, all_day, location, recurrence, reminder_minutes, show_as, categories, attendees (required, optional) and rooms (resource). Recipients change by name or address: add_recipients adds people under a kind, and adding someone already on the item under another kind moves them ("make Dana optional" is add_recipients {"optional": ["Dana"]}); remove_recipients takes them off. A name that does not resolve to exactly one person is reported, not guessed: then find the address with search_contacts. A meeting the user only attends cannot be changed.',
    inputSchema: {
      type: 'object',
      properties: {
        subject: { type: 'string' },
        importance: { type: 'string', enum: ['low', 'normal', 'high'], description: 'Email only.' },
        add_recipients: {
          type: 'object',
          description: 'Kind -> names or addresses. An email takes to, cc, bcc; a meeting takes required, optional, resource.',
          properties: { to: RECIPIENT_LIST, cc: RECIPIENT_LIST, bcc: RECIPIENT_LIST, required: RECIPIENT_LIST, optional: RECIPIENT_LIST, resource: RECIPIENT_LIST },
        },
        remove_recipients: { type: 'array', items: { type: 'string' }, description: 'Names or addresses to take off, whatever their kind.' },
        start: { type: 'string', description: 'Date-time, e.g. "2026-09-01T14:00". Alone, it moves the event and keeps its duration.' },
        end: { type: 'string', description: 'Date-time.' },
        all_day: { type: 'boolean' },
        location: { type: 'string' },
        recurrence: { ...EVENT_RECURRENCE, description: EVENT_RECURRENCE.description.replace('New events only. Makes this a recurring series.', 'Makes this appointment repeat, or changes how its series repeats.') },
        remove_recurrence: { type: 'boolean', description: 'true makes a series a single appointment again.' },
        reminder_minutes: { type: 'number', description: 'Minutes before the start; -1 turns the reminder off.' },
        show_as: { type: 'string', enum: ['free', 'tentative', 'busy', 'out_of_office', 'working_elsewhere'] },
        categories: { type: 'string', description: 'Color tags, comma-separated, from list_color_categories. "" clears them.' },
      },
      required: [],
    },
  },
  {
    name: 'read_main_chat',
    description:
      "Reads the main Outlook window's chat with the user (its last 20 messages since its last New chat, each cut to 2,000 characters). Call it only when the user refers to something discussed there, such as \"like we discussed\" or \"use what you found earlier\". Read-only.",
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
]
