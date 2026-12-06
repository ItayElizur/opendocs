# ExchangeContacts.cs

## Class-level comment - why this file exists

search_contacts over EWS ResolveName, shared by all four add-ins. Outlook passes the endpoint it already
knows; Word, Excel and PowerPoint have no mail account, so `RunToolAsync` takes the signed-in Windows
user's address from their Active Directory entry (`UserPrincipal.Current`, `mail`, else the UPN) and runs
Autodiscover on it. The AD lookup is not covered by EWS's own timeout (off the VPN it can hang), so it is
bounded separately at 15 seconds.

Auth is `ExchangeService.UseDefaultCredentials` (Windows Integrated Auth as the signed-in user). No stored
credentials, no impersonation. On-prem Exchange only. This file has no `using Microsoft.Office.Interop.Outlook`:
the two namespaces collide on Contact, EmailAddress, Folder, Task, Item, ...

The static constructor ORs in TLS 1.2: EWS over HTTPS to on-prem Exchange fails with "The underlying
connection was closed: An unexpected error occurred on a send" when the process's default security protocol
does not offer it (the .NET Framework default and the EWS Managed API 2.2 vintage can both leave it off).

## `ResolveNames`

Queries Contacts and the Directory (GAL) separately and merges both, rather than the single-call
ResolveNameSearchLocation.ContactsThenDirectory this used to use. ContactsThenDirectory short-circuits:
Exchange's ANR match against a personal Contacts folder only checks DisplayName (not
GivenName/Surname/company/etc.), and if that phase returns anything at all, the fuller GAL ANR (which does
cover first/last name) never runs - confirmed as the cause of search_contacts matching display name only.
ContactSearchFormat.Format (the caller) already dedupes by email/name and applies the limit, so merging both
lists here is safe.

## `DisplayNameFrom`

The directory's own display name - may be org-formatted (e.g. a GAL entry whose AD displayName attribute
reads "Dept/Unit/Title") and look nothing like the person's actual name. Kept separate from FullNameFrom
specifically so a caller can show both when they disagree - confirmed live 2026-10-01: an agent saw only this
field, it didn't resemble the searched name, and it wrongly concluded the search had failed even though the
match was correct.
