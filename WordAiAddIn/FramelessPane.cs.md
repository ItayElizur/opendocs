# FramelessPane.cs

Prototype. Office draws a title bar and border around every `CustomTaskPane` and offers no way to remove them. This hosts
the same `TaskPaneHost` in a borderless form instead.

## Turning it on

Install with `deploy\install.ps1 -App Word -CurrentUser -FramelessPane` (it sets the user environment variable `OPENDOCS_FRAMELESS_PANE=1`; `uninstall.ps1` removes it), or set the variable yourself. Then restart Word. The ribbon button still shows and hides it.

## The pane's own frame and Close button

Without Office's title bar the page draws the pane's edge itself: a 2 px accent-coloured border and a tinted header (chosen from the mockups, option D), plus a Close button in the header. The page learns it is frameless from the host (`load-pane-chrome` / `pane-chrome`, `TaskPaneHost.Frameless`), and the button sends `close-pane`, which hides the pane. The ribbon button shows it again. The floating look: the form is inset 6 px above, below and to the right so Word's own background shows around it, and its corners are cut with a window region (8 px). A region is not anti-aliased and has no shadow, so the corners are slightly rough; if they look bad in live Word, the fallback is no region and a neutral border.

## Unsupported parts

- `_WwF` is the class of Word's document-area window. It is not a public contract and can change between Word versions.
  If it is not found, the normal task pane is used.
- Word does not know the pane exists, so it restores the document area's width on every re-layout. A 100 ms timer
  narrows it again; expect some flicker while resizing.

## Known gaps

No undocking. The width is dragged by a 6 px strip on the pane's left edge (minimum 280 px at 96 dpi, at most 70% of the document area) and is remembered only until Word closes.

## To check in live Word (none of this has been run)

Typing in Hebrew and English, focus moving between document and chat, window resize and maximize, ribbon collapse,
Word's own side panes, two documents, a second monitor with a different scale, right-to-left Office UI (which side the
pane lands on), Reading mode, Protected View, and closing a document then cancelling.
