# `WordXml.cs` and `HtmlFragment.cs`

## What they are

`HtmlFragment` parses and validates the restricted HTML the Word insert tools take (it is the only place the structure is checked: tags, list nesting, table shape; `WordXml` builds from the result and trusts it) (and turns plain text into one
`<p>` per line). `WordXml.Build` turns that into Word XML (a flat OPC package) for `Range.InsertXML`: paragraphs, headings,
lists with their own numbering definitions, tables, and b/i/u/br runs. Both are pure (no COM), so they are unit tested in
`WordXmlTests` and `BidiTests`.

## Why XML, not an HTML file and not per-paragraph COM calls

Measured in real Word with the same 200 mixed Hebrew/English paragraphs:

| route | time |
|---|---|
| per-paragraph COM calls plus `Selection.RtlRun` on the spaces and punctuation that need it | about 195 s |
| HTML written to a temp file and `Range.InsertFile` | 0.23 s |
| `Range.InsertXML` with the XML built here | 0.11 s |

The HTML route needs a temp file (antivirus and a redirected temp folder are real risks), brings the "Normal (Web)" style
and an extra trailing paragraph, and collapses double spaces. The XML route has none of that and lets this code decide
the right-to-left runs.

## The right-to-left run rule (`Bidi.RtlRunFlags`)

Word's own HTML import decides which characters of a right-to-left paragraph are `<w:rtl/>` runs. The same decision from
our XML is what makes "iPhone הוא" keep its space, brackets and the final period land on the right side, and "5 - 6" after
Hebrew read as Word types it. The rule was recovered by treating Word's import as the reference: only "Latin spans" are
left-to-right (a span starts at a Latin letter and runs over Latin letters, digits and neutrals followed by another Latin
letter or digit; a `%` right after a digit and a closing bracket whose opener is inside the span are included; `"` `'`
`<` `>` `&` always end a span and are right-to-left; digits outside a span are right-to-left). It was checked on 449
strings (random, every ASCII punctuation character in several positions, and hand-picked) with no mismatches; 188 of them
are kept as `BidiRunFixture` in the tests, captured from Word, and `Bidi.RtlRunFlags` must reproduce every row. A change to
the rule must keep that test green or re-capture the fixture from Word.

## Things Word does that the builder is written around

- **Style ids need a styles part.** `pStyle` `Heading1` is ignored unless the package has a `styles.xml` naming the style.
  With only names there (no formatting) the document's own style is used (a customised Heading 1 stays customised) and no
  styles are added.
- **`WordXml.Build` makes both variants up front** (`XmlForExistingParagraph`, `XmlForEmptyParagraph`), and the Word tools call it before they change anything. A fragment that cannot be built (a stray `<li>`, a table with no cells were two) used to fail after `replace_blocks` had deleted the range.
- **The last paragraph of the XML merges into the paragraph at the insertion point.** An insert at the start of an existing
  paragraph therefore ends with an empty paragraph, which merges and leaves that paragraph untouched. When appending, the
  Word tool adds a paragraph for the purpose, clears it, and inserts without the empty tail (left with the previous list,
  style or direction, that paragraph hands them to the last new paragraph).
- **Lists need a unique `w:nsid` per definition** and each `<ul>`/`<ol>` element gets its own numbering definition (nine
  levels, the add-in's own look: `1.` `a.` `i.`, disc / `o` / square, indents 18 pt per level). A nested list is its own
  list, so it restarts under each parent item while the outer items keep counting across it.
- **A table is followed by an empty paragraph** that Word adds even when text follows; the Word tool removes it unless the
  table is the last thing in the document.
- **Only right-to-left is written as direction.** A left-to-right paragraph takes the document's default
  direction; a paragraph with no letters follows the previous paragraph of the write (`Bidi.Resolve`; a table's number-only cell follows its table), and the first one keeps the default. Word drops an explicit `<w:bidi w:val="0"/>` on insert, so in a document whose Normal style is right to left the
  Word tool sets the reading order of Latin paragraphs by hand afterwards (`KeepLatinParagraphsLeftToRight`).
- **Schema order matters** for run properties (b, bCs, i, iCs, u, rtl) and paragraph properties (pStyle, numPr, bidi).
  The `bCs` / `iCs` twins are what Word draws a right-to-left run with.
