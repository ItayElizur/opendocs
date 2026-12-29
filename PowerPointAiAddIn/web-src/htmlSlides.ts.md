# htmlSlides.ts

Why `add_html_slide` converts in the pane, and the choices inside it. The host half is `PowerPointTools.HtmlSlides.cs.md`.

- **Frame, not the page.** The model's HTML is untrusted. It runs in `<iframe sandbox="allow-scripts">` (no `allow-same-origin`): an
  opaque origin, so it cannot read the pane, `localStorage` or the `chrome.webview` bridge. Checked in the spike (#239) that this works
  from the pane's non-secure origin (`http://appassets.local`). Replies come back by `postMessage`, accepted only from that frame's
  window and with its random token.
- **CSP in the frame:** `default-src 'none'`, scripts only with the frame's nonce, images/fonts/connections only `data:` and `blob:`.
  The converter text is read once with `fetch` (`web\dom-to-pptx.js`, linked from `shared/node_modules` by the csproj) and written
  into the frame as an inline nonce'd script, so nothing in the frame loads from a URL. `cleanHtml` also drops script, iframe,
  object, link, form controls, `on*` attributes and non-`data:` sources; the CSP is the real lock, the cleaning gives clear errors.
- **We set the slide size last** (`.slide{width:1920px;height:1080px}` after the model's css) so the model cannot change what the converter reads.
- **One retry** of a failed conversion, then the call returns an error that says the slide was skipped; no screenshot fallback (#245).
- **Checked:** five test decks (dark cards, KPI, Hebrew, chart picture, table) converted in desktop Edge headless with this exact
  frame and CSP, from a mapped non-secure host name; a hostile slide (script, handlers, remote image) ran nothing. **Not** checked in a real WebView2 pane.
