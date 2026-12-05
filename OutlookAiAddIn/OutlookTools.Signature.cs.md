# OutlookTools.Signature.cs

Finds the signature the user set as Outlook's default and returns it as HTML (or text for appointments). Issue #80.

- Which signature: per-account values under `HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles\<profile>\9375CFF0413111d3B88A00104B2A6676\<n>` (`New Signature`, `Reply-Forward Signature`, UTF-16 bytes), for the account whose `Email` equals the current user's SMTP address; otherwise the global `HKCU\...\Common\MailSettings` values `NewSignature` / `ReplySignature`. An account value that exists but is empty means "none" and is not overridden by the global one.
- New mail, events and meetings use the new-message signature. Replies built by us from an event (no invitation email) use the reply/forward one.
- Plain `reply`/`forward` of an email keep Outlook's own signature: `Reply()`/`Forward()` already insert it (its `_MailAutoSig` block, above the quoted original), so we do not add a second one. The model's text goes on top and the OpenDocs line right after Outlook's signature (`MailSignature.InsertBeforeQuote`); with no such signature the line follows the model text.
- Signature pictures: `SetHtmlBody` attaches each `file:///` picture as a hidden inline attachment with a content id and points the HTML at it (`MailSignature.EmbedImages`); if attaching fails the picture stays a link and the draft is still made.
- Any failure (no setting, file missing, unreadable) gives an empty signature and the draft is made without it.
- Known limit: the account is matched on the default store's user, not on the account a message will actually be sent from.
- Checked in a live Outlook (an IMAP account) with a text new-mail signature and an image reply signature: the right signature is picked per account, new mail is model text, signature, OpenDocs line, a reply and a forward are model text, signature, OpenDocs line, quoted original, the image is one inline embedded picture. Not checked: sending to a real recipient, an Exchange profile, a second account, the Hebrew/RTL case.
