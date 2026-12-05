# OutlookTools.Signature.cs

Finds the signature the user set as Outlook's default and returns it as HTML (or text for appointments). Issue #80.

- Which signature: per-account values under `HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles\<profile>\9375CFF0413111d3B88A00104B2A6676\<n>` (`New Signature`, `Reply-Forward Signature`, UTF-16 bytes), for the account whose `Email` equals the current user's SMTP address; otherwise the global `HKCU\...\Common\MailSettings` values `NewSignature` / `ReplySignature`. An account value that exists but is empty means "none" and is not overridden by the global one.
- New mail, events and meetings use the new-message signature. Replies built by us from an event (no invitation email) use the reply/forward one.
- Plain `reply`/`forward` of an email keep Outlook's own signature: `Reply()`/`Forward()` already insert it, so we do not add a second one. In that case the OpenDocs line sits above Outlook's signature, because we prepend to the existing HTML and cannot locate the signature block in it reliably.
- Any failure (no setting, file missing, unreadable) gives an empty signature and the draft is made without it.
- Known limit: the account is matched on the default store's user, not on the account a message will actually be sent from.
- Not verified against a live Outlook: no signature was configured on the development machine, and nothing here has been run against a real signature file, an Exchange profile, or the Hebrew/RTL case.
