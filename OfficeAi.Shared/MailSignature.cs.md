# MailSignature.cs

Pure helpers (no COM) for putting the user's Outlook default signature into a draft (issue #80).

- Outlook keeps each signature as a Word-made `.htm` file in `%APPDATA%\Microsoft\Signatures`, with images in a `<name>_files` folder next to it. The file is a full HTML page with a `<style>` block in `<head>`; it may be ANSI (meta charset) or UTF-8/UTF-16 with a BOM, so `Decode` checks the BOM, then the meta charset.
- `Fragment` keeps the style block plus the body's inner HTML and turns relative `src` paths into absolute `file:///` URLs (Outlook embeds local files on send). A signature with no text and no image is treated as empty.
- Appointments and meeting forwards only have a plain `Body`, so `ToText` gives the signature as plain text there (images and formatting are lost by design).
- Order is fixed: the model's text, the user's signature, then the `— Created with OpenDocs` line last (issue #98). `Combine`/`CombineText` own that order.
- Registry values are UTF-16 bytes with a trailing NUL; `NameFromRegistry` decodes them.
- Why files instead of letting Outlook insert its auto-signature: the drafting tools set `HTMLBody` before `Display`, and Outlook only adds its automatic signature to a body it creates itself; calendar items never get one. Reading the file is the one path that works for mail and events alike. Not verified live: this machine had no signature configured when written.
