# SkillEmailTemplate.cs

Decisions for issue #203 (an email saved with a skill):

- The copy is text (`templates/email.md`: `Subject: ...`, a blank line, the plain-text body), not `.msg`/`.eml`. A `.msg` carries recipients, headers, attachments and routing data and would be over 256 KB with one attachment; text is read back by `read_skill_file` with no new reader.
- Recipients and attachments are never copied. Attachment names are not listed because nothing about them is stored.
- The text itself can still hold other people's data: addresses typed in it (signature, "contact x@y") and quoted earlier messages. Those are listed and need `confirmedEmailContents`.
- The quoted-message check only knows English Outlook headers. Shortcut: widen the patterns when other languages matter.
- Loading it into a new draft is the existing `draft_email` (subject and body from the file), so no new reader tool.
