# SkillEmailTemplate.cs

Decisions for issue #203 (an email saved with a skill):

- The copy is the email itself: `templates/email.msg` (what `MailItem.SaveAs` writes, with its attachments taken out) and each attachment as a file of its own under `templates/email-attachments/`. The owner chose this over text only (an earlier version stored `templates/email.md`, subject and body).
- Attachments are separate files because a skill file is at most 256 KB (the marketplace's limit) and one attachment inside the `.msg` would pass it. Taken out of the `.msg`, each attachment is read by the reader that already exists for its type (Office files by structure, PDF by text, `.msg` through Outlook).
- Kept: `.msg .docx .xlsx .pptx .pdf`, at most 256 KB each, at most 10 per email. Everything else (images, zip, macro-enabled and old Office formats) is left out and named in the confirm list. Shortcut: widen the list when another type is wanted and has a reader.
- The `.msg` holds sender, recipients and the attachments' names, so there is always one confirm: the first call is refused with subject, from, to, cc and the kept / left-out attachments, and `confirmedEmailContents` repeats it. The body is not scanned any more.
- Loading means the model reads the files (`read_skill_file`); they are attached to a draft only when `insert_skill_email` is called with `attach: true` (added after the first live use: sending the saved mail to yourself should attach the presentation).
- Files reach a skill only through `save_skill`. `get_attachment` once had a `save_dir` that let the model drop an attachment straight into a skill folder (found live: the attachment was in the skill but `email.msg` and the history entry were not); the argument is gone.
- Texts from the email that go into the model's reply (subject, names) lose control characters and are capped at 200 characters.
