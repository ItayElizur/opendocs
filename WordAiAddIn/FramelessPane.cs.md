# FramelessPane.cs

Prototype. Office draws a title bar and border around every `CustomTaskPane` and offers no way to remove them. This hosts
the same `TaskPaneHost` in a borderless form instead.

## Turning it on

Set the user environment variable `OPENDOCS_FRAMELESS_PANE=1`, then restart Word. The ribbon button still shows and hides it.

## Unsupported parts

- `_WwF` is the class of Word's document-area window. It is not a public contract and can change between Word versions.
  If it is not found, the normal task pane is used.
- Word does not know the pane exists, so it restores the document area's width on every re-layout. A 100 ms timer
  narrows it again; expect some flicker while resizing.

## Known gaps

No splitter (fixed width), no undocking.

## To check in live Word (none of this has been run)

Typing in Hebrew and English, focus moving between document and chat, window resize and maximize, ribbon collapse,
Word's own side panes, two documents, a second monitor with a different scale, right-to-left Office UI (which side the
pane lands on), Reading mode, Protected View, and closing a document then cancelling.
