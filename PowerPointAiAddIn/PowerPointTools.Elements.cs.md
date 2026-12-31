# PowerPointTools.Elements.cs

## `MakeUniqueNameOnSlide`

siblingShapes defaults to null, meaning "resolve it from the shape's
own slide" (the common case for an ordinary slide shape, and the only
case CrossSlide.cs/DuplicateElement ever need). Pass it explicitly
(e.g. AddMasterElement passes target.Shapes) for a shape whose parent
is never a PowerPoint.Slide - a Slide Master/layout shape - where
ShapeSlide can never resolve one automatically; without this, dedup
silently no-ops for those shapes. Review finding: this used to be two
separate overloads and a caller could pick the wrong one (the 2-arg
overload silently skipped dedup for a master/layout shape for a full
round of development before being caught) - one method with a
defaultable parameter makes the common case's default safe
automatically instead of relying on the caller remembering which
overload fits.

## `ApplyAutoDirection`

Post-hoc fix (2026-08-26, user-reported): PowerPoint's TextRange
never auto-flips paragraph direction/alignment from the written
content. Typing in an editor can, but a COM write does not (Word's
object model behaves the same, checked by hand) - every write here
always came out left-to-right/left-aligned, even for Hebrew. Same bidi mismatch class as
chat-ui.ts's dir="auto" fix, but PowerPoint's COM object model has
no built-in "auto" direction - it has to be decided per write from
the text's own first strong letter, per paragraph (#110: a script-majority
count made a Hebrew sentence with many English words come out left-to-right).
The detection (Bidi.DetectDirection) lives in TextUtil since it's free of
COM types.

Left-to-right text used to leave an earlier Hebrew write in place: a
Hebrew text box overwritten with English stayed right-to-left and
right-aligned. Now clearly left-to-right text resets a paragraph that is
currently right-to-left (and a right alignment with it). Text with no
letters (digits, punctuation) changes nothing, and a paragraph that is
already left-to-right is never written to. Right-to-left text likewise
only flips a left alignment to right; a centered or justified paragraph
keeps its alignment in both directions.

## `ApplyBulletSetting`

User-reported bug: a placeholder from a layout like "Title and
Content" already renders its own native bullet per paragraph, so a
model that ALSO types a literal bullet character ("•"/"-"/"*") at
the start of each line ends up with two bullets per line. This
gives the model a real on/off switch instead, so it never needs to
embed a literal bullet character in the text. bulleted omitted
(the JSON property absent, not merely false) leaves the shape's
existing bullet setting untouched - matches prior behavior for
every existing caller that doesn't pass it.

## `SetElementStyle` - strikethrough omission

PP-20 Task 1 Step 2: strikethrough deliberately NOT implemented.
TextFrame (the older text model this file uses everywhere else)
has no Strikethrough member on this PIA. Excel's interop PIA
exposes TextFrame2/TextRange2 (the newer "DrawingML" text model,
used by ExcelTools.cs's chart formatting) with a Strikethrough
property, but Microsoft.Office.Interop.PowerPoint has no
TextFrame2 type or Shape.TextFrame2 member at all (confirmed:
absent from this PIA's own XML docs, and CS0234 - "TextRange2
does not exist in the namespace" - on a direct attempt). Per
this plan's own instruction: omit rather than ship a schema
field the handler can't back, or a `dynamic` call this
environment cannot runtime-verify.

## `ZOrderMap`

Post-hoc addition (2026-08-24, user-requested: "change the order
of an element" - stacking/z-order, distinct from set_element_
transform's position/size). Confirmed via reflection: Shape.ZOrder
(MsoZOrderCmd) is the real relative-move method; MsoZOrderCmd has
6 values total, of which the first 4 apply to slide shapes
(msoBringInFrontOfText/msoSendBehindText are for a shape's
position relative to body text, not meaningful for a slide's flat
z-order stack) - only those 4 are exposed.

## `DuplicateElement`

Shape.Duplicate() is a native in-place COM clone independent of
Shape.Type - unlike copy_element (move:true) (PowerPointTools.
CrossSlide.cs), it needs no shape-kind dispatch at all and works
uniformly for every kind, including groups/pictures/tables/charts/
SmartArt. Positioning of the duplicate by Duplicate() itself is
unverified, so this always computes the new position from the
ORIGINAL shape's Left/Top, never from the duplicate's own
post-Duplicate() position.

## `DuplicateElement` - independent offset axes

Each axis is independent: an explicit left/top is an exact
coordinate; an omitted one falls back to the DEFAULT OFFSET on
that axis, not to the original's exact coordinate. Review
finding: the previous either/or branching treated "left given,
top omitted" as "use exact left, but exact (unoffset) top too" -
a duplicate with only left set landed fully overlapping the
original vertically instead of keeping the normal offsetY gap.

## `DuplicateElement` - name collision

Real-user-confirmed (2026-09-22, live testing): Shape.Duplicate()
keeps the EXACT source Name (unlike a UI Ctrl+D/paste, which
auto-renames) - two shapes end up identically named, confusing
read_slide output. Dedupe it the same way an explicit
name would be, using the duplicate's own (source-inherited) name
as the "desired" one.

## Spaces and punctuation of a right-to-left paragraph (`MarkRtlNeutrals`, #110)

The language is the paragraph's own, by its first right-to-left letter (`Bidi.RtlLanguageId`: Hebrew 1037, Arabic 1025, Syriac 1114, Divehi 1125); tagging Arabic as Hebrew would make the spell checker underline it. A paragraph with no letters follows the previous paragraph's direction (`Bidi.Resolve`); the first one keeps the shape's own. SmartArt node text takes the same rules from `OfficeAi.Shared/SmartArtText.cs`, shared by Word and PowerPoint.


Checked in real PowerPoint with exported slide images: in a right-to-left paragraph written through `TextRange.Text`
the space between "iPhone" and "הוא" disappears (the words touch), a "(" before a Latin group lands on the wrong
side and the final period jumps. Setting `LanguageID` to Hebrew on those characters fixes it, as typing with a Hebrew
keyboard does; setting the complex-script font on them did nothing. Setting it on every neutral or on the whole
paragraph scrambles "Q3 12%", so `Bidi.RtlSpans` (unit tested; one call per stretch, the characters `Bidi.RtlRunFlags` makes right-to-left runs, the Latin group left out) picks only the characters that need it. Rendered again after the rule changed from a neutral-by-neutral one to `RtlRunFlags`: five mixed Hebrew/English lines looked the same.
The Latin runs (`Bidi.LatinSpans`) are set to English (1033) in the same pass. A Hebrew-default Office leaves the Hebrew language on all new text, and then "F-16 \"נץ\"" is drawn as "-16F" (the hyphen on the wrong side; also "iPhone 15-Pro" and "v2.1-beta" scrambled). Checked in real PowerPoint by exported slide images: starting from all-Hebrew text, marking only the right-to-left spans changed nothing; also marking the Latin spans English drew eight mixed lines (F-16, F/16, F.16, F:16, 16-F, X-35 F-16, A-B-12, iPhone 15-Pro with (v2.1-beta)) correctly.
Round 2, from a deck the maintainer built with the installed add-in: three more cases showed up. (1) `add_html_slide` set the whole paragraph to Hebrew *after* the runs were marked, wiping the English runs, so every `F-16` line was still wrong there; the language is now set first. (2) A left-to-right paragraph with a Hebrew word ("iPhone 15-Pro הוא (v2.1-beta) נץ", "Forward (הבא)") was never touched, so in a Hebrew-default Office its brackets were lost or flipped; `MarkLtrHebrew` sets it English and the Hebrew runs (`Bidi.RtlLetterRuns`) Hebrew. (3) Two English words with a Hebrew-language space between them ("X-35 F-16 נץ", typed by hand) read right to left word by word; the add-in keeps an English phrase together (as Word does), chosen by the maintainer, so the two differ by design. Checked in real PowerPoint by calling the built add-in's `SetText` and `MarkRtlInText` through reflection, from an all-Hebrew and an en-US start.
Word's equivalent is `RtlRun` (`OfficeAi.Shared/WordBody.cs.md`).
