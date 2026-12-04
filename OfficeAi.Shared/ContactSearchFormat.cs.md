## ContactMatch

```
// One search_contacts match. FullName and DisplayName are tracked
// separately (both sourced from the same EWS NameResolution/Contact, see
// OutlookEws.cs's FullNameFrom/DisplayNameFrom) because they can disagree:
// a directory's DisplayName is often org-formatted (e.g. "Dept/Unit/Title")
// and can look nothing like the person's actual name, while FullName
// (GivenName + Surname) is what a query like "John Doe" will actually
// match against. Confirmed live 2026-10-01: an agent saw only a
// display-name-only result that didn't resemble the query and wrongly
// concluded the search had failed, even though the match was correct.
```

## ContactSearchFormat.FormatLine

```
// FullName leads when available (it's what the caller's query
// actually matches against); DisplayName is a parenthetical hint,
// shown only when it adds information beyond the name already
// shown. A match with no name at all (shouldn't happen in
// practice - OutlookEws's DisplayNameFrom always falls back to
// the email itself) still renders without throwing.
```

## ContactMatch phone fields and the bracket suffix

```
// BusinessPhone, MobilePhone and HomePhone come from the same EWS
// returnContactDetails resolution (Contact.PhoneNumbers, see OutlookEws.cs's
// PhoneFrom); there is no extra call. FormatLine appends them as
// " [work X, mobile Y, home Z]", each part only when non-empty, and no
// brackets at all when there are none, so a match without phones renders
// exactly as it did before phones existed.
//
// Format dedupes by lowercased email (name fallback). When the same person
// appears twice (Contacts first, then the GAL), the first entry is kept, but
// its empty phone fields are filled from the later one; a phone the first
// entry already has is never overwritten. Without this, a Contacts entry with
// no numbers would hide the GAL's. Whether the GAL actually returns
// PhoneNumbers is not verified against live Exchange.
//
// The numbers go into the tool result and so into the transcript sent to the
// model provider; there is no redaction layer. See docs/tools/outlook.md.
```
