# `WordTools.Insert.cs`

`insert_content` and `replace_blocks`: the model's `text` or restricted `html` becomes Word XML (`OfficeAi.Shared.WordXml`,
see `OfficeAi.Shared/WordXml.cs.md` for why XML and how the right-to-left runs are decided) and goes into the document with
one `Range.InsertXML` call. The old per-paragraph COM writers (`InsertHtmlFragment`, `WriteInlineNodes`, `NewParagraphAt`,
the add-in's own list templates) are gone, and so is `add_table`: an html `<table>` in `insert_content` replaces it.
There is no fallback path, a failed insert is reported as an error.

## Where the XML goes

- **In the middle** (`afterBlockIndex` before the last paragraph): at the start of the next paragraph, with an empty paragraph
  at the end of the XML that merges into it.
- **At the end**: a paragraph is added after the last one, cleared (list, style, direction, direct formatting, font), and
  the XML goes in without the empty tail. Not clearing it was a bug found live: the leftover paragraph inherited the old
  list, and merging it away turned the last new list item into item 3 of the old list.
- **`replace_blocks`**: validate first, delete the range, insert at its start. When the range reached the end, the emptied
  last paragraph is reused like the appended one. With Track Changes on the old paragraphs stay (struck through) and the
  new ones go before them.

## Lists

New lists are separate Word lists. When the content goes right after a list item, `JoinList` makes it continue that list:
plain `text` joins every new paragraph (as Enter does), an html list joins its top-level items when it is the first block and
is the same kind (bullet or number) as the item before it. The numbering is removed first and then the previous item's list
template is applied with "continue": applying it straight over the new list's own equivalent template is ignored by Word
(`CanContinuePreviousList` says reset; "four" stayed 1. while "five" joined). Items go to the list level of the item they follow; nested items of the new list (their own lists, with their own bullets or numbers) are not joined, they only move to the level below their parent (`ListItemPosition` carries each item's depth).
`replace_blocks` with `text` does the same with the list of the first replaced paragraph, so replacing list items with text
keeps them list items. It joins them the way the html case below does (assigning the replaced item's paragraph format): with
`ApplyListTemplate` a replaced sub-item (level 2, "a.") came out in a list of its own and the old sub-item after it was also "a.".
`replace_blocks` with `html` joins a leading html list of the same kind to the first replaced paragraph's list too (when
`preserveFormatting` is true), so the numbering does not restart at 1. This path does not use `ApplyListTemplate`: in a copy of a real
letter (items 2-3 of a 5-item numbered list replaced) `ApplyListTemplate(continue)` gave the new items a list of their own at every
combination of apply-to and behavior (they restarted at 1; removing the numbering of all new items first did not help either).
Assigning the replaced item's `ParagraphFormat` (copied with `Duplicate` before it is deleted) to the new paragraphs put them in the old
list, numbered 1 to 5, with the old items' indent, in the same Word instance. The level is not set again afterwards: setting `ListLevelNumber` reset the indent to the template's (36 pt against 21.45 pt on the old items). Checked live through the add-in on a real letter: middle items, the first item with an earlier list of the same template above (it did not join that list), and Track Changes on (the struck-through old items stay, the visible ones number on). A sub-item replaced with `text` failed in the same way and is fixed the same way (checked live afterwards); a nested list inside an `html` replacement was not tried.
Replacing list items also carries the old item's text size over (live: the old items were 16 pt by direct formatting, the new text came out in the style's
12 pt): `text` takes the old item's whole font, an html list only its size so its own bold, underline and links stay. Checked live through the add-in.

## Tables

An inserted table is followed by an empty paragraph Word adds even when text follows; it is deleted unless the table is the
last thing in the document.

## Text boxes

`edit_textbox` (add and edit) writes its text through `SetTextFrameText`: one paragraph per line, built as XML like `insert_content`'s
`text` and inserted with the same `InsertFragment` (the box's paragraph is emptied and cleared first, as for an append;
`InsertFragment` measures the text box's own story, not the document's). Hebrew gets the paragraph direction and the
right-to-left runs, an English line in a right-to-left document stays left to right. The old `Range.Text` write never
marked runs in a text box. Headers/footers are not moved: their text and fields are built from `FieldTokens` with
`Fields.Add`, and no insert into a header range was tried.

## Replace that fails after the delete

`replace_blocks` deletes the old paragraphs, then inserts. If Word refuses the insert, the error says the paragraphs were
deleted and tells the model to call `undo_last_action` first, because the paragraph numbers have shifted. (Not exercised: no
way was found to make Word refuse well-built XML. A lone surrogate cannot get here, the JSON layer rejects it first.)

## Checked in Word, not in the chat panel

Through `WordTools.Execute` in a hidden Word: end of an empty document, middle, start, after a list item and after a right-to-left
paragraph, list continuation (text and html), nested mixed lists with `read_blocks` read-back, a Hebrew table in the middle and a
table at the end, Hebrew bold, replace (html, text, list items, to the end, delete), one undo step, errors that change
nothing, Track Changes, a customised Heading 1, and speed (200 mixed paragraphs in about 5 s).
