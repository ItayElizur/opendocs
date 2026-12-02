# OutlookTools.Draft.cs

The item window's own tools: `get_current_item`, `edit_current_body`,
`set_current_fields`, `read_main_chat`, and the attendee default for
`find_meeting_slots`. `ItemPaneHost` calls them with the one item its pane
holds, after its own gate (see `ItemPaneHost.cs.md`). None takes an item id,
so the model in one window can never reach another window's draft.

## Why the body is edited through Word, not `HTMLBody`

A compose or meeting window's body is a Word document (`Inspector.EditorType`
is `olEditorWord`, and `Inspector.WordEditor` returned a Word `Document`,
measured on a live Outlook on 2026-11-28). Rewriting `HTMLBody` would lose the
signature's formatting, the quoted thread's layout, the cursor and the user's
Ctrl+Z. One `Range.Text` write per call keeps all of them, and is one step on
the window's own undo list.

## Finding the passage

The whole body is read once per call as `Range.Text`, with field codes and
hidden text included, so that every character has its document position.
`TextAnchors.Locate` does the whole mapping (unit-tested with table-cell marks and a field in the way); `EditCurrentBody` only turns its result into messages. It uses `TextAnchors.Clean(raw, keepBreaks: true)`, which drops what the reader does not see
(field codes, reference marks) and keeps paragraph marks as `\n`, so a passage
can span paragraphs. `TextAnchors.DocumentPositions` maps each kept character
back to a position; the one known exception to one character per position is
an end-of-cell mark (`\r\a`, one position), and HTML replies carry tables.

One check keeps an edit from landing anywhere else: after the match is mapped, the target range is read again and cleaned, and must equal the passage. If it does not, the call refuses. The map assumes one position per character, and a character Range.Text counts differently shifts every position after it, so a passage near the top is right even when the quoted thread further down holds such a character. An earlier version refused the whole body when the counts did not add up, and so refused a short Hebrew reply typed above a quoted thread; the mismatch is now only logged (`edit_current_body: body text maps to N positions but the story ends at M`), to find what the character is.

The body is read fresh at every call, so text the user typed elsewhere since
the model last read it does not move the edit. Text the user changed inside the
passage is simply not found, and the model is told to read the item again.

`get_current_item` returns the same cleaned text, so a passage the model copies
from it matches.

## Where text may go

A reply or forward holds the earlier email below the user's own text. An early version added a signature at the end of the body, which is below that earlier email: `at: end` meant the end of the whole document. The rule is now enforced here, not only asked of the model in the prompt:

- Outlook marks the earlier email with a hidden Word bookmark, `_MailOriginal`, and a signature it added with `_MailAutoSig` (read with `Bookmarks.ShowHidden`, which is restored afterwards). Confirmed read-only on a live reply: `_MailOriginal` started exactly at the "From:" line, and the paragraph above it was the user's empty line. A new email has neither, so its body is all the user's own text.
- `at: end` is the end of the user's own paragraphs: inside the paragraph just above the earliest of those bookmarks, or the end of the body when there are none. If that paragraph already has text, the new text goes on a new line after it, and if no paragraph sits above the boundary (the quote is at the very top, say after the user cleared the lines above it) the text ends its own line so it cannot run into the quote. The rule is `OfficeAi.Shared.BodyInsert.Plan`, a pure function with unit tests, not COM code. `at: start` is the top, on its own line when the first line is not empty.
- `at: cursor` is refused when the cursor is inside the quoted original.
- A `find` is searched for only in the user's own text. A passage that exists only in the quoted original is refused with a message saying so, so the model cannot edit someone else's email, and cannot be steered into it by what the email says.
- The result says where the text went (`after "..."`), and `get_current_item` puts a marker line where the quoted original starts.

If the bookmark is missing, which is not expected from Outlook's Word editor, the body is treated as all the user's own text and `end` is the end of the body; the failure is logged (`BookmarkStart`).
## Recipients

`RecipientEdits.Plan` (OfficeAi.Shared, unit-tested) works out the changes from
the recipient list as read: kind changes, then removals (highest index first),
then additions, which keeps every index valid while applying. Adding someone
already on the item under another kind moves them; the organizer is never
touched. Each new name goes through `Recipient.Resolve()`, which leaves an
unknown or ambiguous name unresolved; such a recipient is deleted again and
reported, so the model asks `search_contacts` or the user instead of guessing.
`search_contacts` itself is not called here: it is EWS-only and slow, and the
model can call it when it needs candidates.

## Appointments

Times, subject and location go through `draft_event`'s `ApplyEventFields`, so a
series moves through its `RecurrencePattern` (Outlook refuses `Start`/`End` on a
series). A start without an end keeps the duration. Recurrence reuses
`ReadRecurrence` and `ApplyRecurrence`, and attendee changes end in
`SyncMeetingStatus`, both shared with `draft_event`. `DescribeRecurrence` calls
`GetRecurrencePattern` only on a series, because on a single appointment that
call creates a pattern. A meeting the user only attends, or a canceled one, is
refused before anything changes.

Nothing is saved or sent. A sent meeting changed here keeps Outlook's own Send
Update step.
