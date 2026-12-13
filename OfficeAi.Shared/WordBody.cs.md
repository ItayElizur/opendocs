# `WordBody.cs` (text direction)

## Why `ApplyAutoDirection` exists

Hebrew written through the Word object model (`Range.Text`, a table cell, a text
box) comes out left-to-right and left-aligned. Word's editor flips direction while a
person types, but a COM write does not. Confirmed by hand with the mock server:
Hebrew into a body paragraph, a table cell, a text box and a SmartArt node all
stayed left-to-right. The direction is therefore decided per write from the
paragraph's own text with `Bidi.DetectDirection` (first strong letter, #110), the same detector
PowerPoint uses.

## Why only `ReadingOrder`, never `Alignment`

Checked against an installed Word with a throwaway document (alignment read back
after switching `ParagraphFormat.ReadingOrder`; 0 left, 1 center, 2 right, 3 justify):

| Alignment before | LTR to RTL | RTL to LTR |
|---|---|---|
| left | right | right |
| right | left | left |
| center | center | center |
| justify | justify | justify |

Setting `ReadingOrder` mirrors a left or right alignment and keeps a centered or
justified one, and setting the order a paragraph already has changes nothing. So
the helper writes `ReadingOrder` only. It needs no "currently right-to-left" guard
as PowerPoint does, and a deliberate center or justify survives in both directions.
`Range.Information` (character position) read back unreliably in a hidden window and
was ignored; only the alignment values were used.

## Why per paragraph

A range holding paragraphs of different direction reads `ParagraphFormat.ReadingOrder`
as `9999999` (undefined), and `replace_blocks` or `insert_content` can write several
paragraphs at once, so the text of each paragraph decides its own direction.
Neutral text (digits, punctuation, empty) changes nothing.

## Collapsed ranges and refused writes

A collapsed range (`replace_blocks` with empty text, an empty line in `insert_content`) has no
text of its own, and `Range.Paragraphs` on it returns the paragraph that now sits at that point.
Checked against an installed Word: an English paragraph set right-to-left, after the paragraph
before it was deleted this way, flipped to left-to-right and left-aligned. `ApplyAutoDirection`
therefore returns early when `Start == End`.

Each `ReadingOrder` write is wrapped in a `COMException` catch, because the text is already
written by then and a refused direction must not report a successful edit as an error. Setting
the order did not throw under Track Changes, in a text box (add and edit) or in a table cell, so
the catch is a guard that was never seen to fire.

## Not verified

Rendering of the result in a live document was not looked at by eye, and the add-in
build and every call site were not exercised against running Word.

## Spaces and punctuation next to Hebrew (`MarkRtlNeutrals`, #110)

Checked in a real Word with a rendered page: in a right-to-left paragraph written through `Range.Text`, the space
between "iPhone" and "הוא" sits at the wrong end of the English word, so the two words touch. Setting
`LanguageID`, `LanguageIDOther` or both to Hebrew on that space changed nothing. `Selection.RtlRun()` on it fixed it
(typing with a Hebrew keyboard marks the space the same way). Applied to every space, though, it also reorders
"(Q3 12%)", so only the characters `Bidi.RtlRunFlags` makes right-to-left runs are marked (`Bidi.RtlSpans`, unit tested):
the Latin group stays left to right. This is the rule `insert_content`'s XML uses; an earlier rule of its own for COM writes
was replaced by it (PowerPoint rendered five mixed lines the same with both; digits and the neutrals around them inside Hebrew
now get the mark too). `Range` has no `RtlRun`, hence the Selection, which is saved and
restored. Main-text paragraphs only: selecting in a header or text box would switch the view. Table cells are marked
too: a cell's `Range.Text` ends with the two characters "\r\a" but its range counts the end-of-cell mark once, which made
the length check in `MarkRtlNeutrals` fail and skip every cell (seen live: "iPhone הוא" in an `edit_table` cell kept the
space in the Latin run); the check now drops one character of that mark.

## Inserts no longer go through here

`insert_content` and `replace_blocks` write Word XML (`WordTools.Insert.cs`), where the paragraph direction and the
right-to-left runs are part of the XML (`Bidi.RtlRunFlags`), so they neither call `ApplyAutoDirection` nor use
`MarkRtlNeutrals`. Text boxes (`edit_textbox`) also write XML now (`SetTextFrameText` in `WordTools.Insert.cs`). This file's
helpers remain for the writers that set text with `Range.Text`: `edit_table` cells, content controls, footnotes/endnotes,
headers/footers.
