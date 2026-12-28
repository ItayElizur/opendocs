# OutlookTools.Skill.cs

- The attachments are saved first, then the message with `SaveAs`, then the `.msg` is reopened with `Session.OpenSharedItem`, its attachments are deleted in memory and it is saved under a new name that replaces the first. The mailbox item is never changed. NOT VERIFIED AGAINST LIVE OUTLOOK: whether `SaveAs` of the reopened item drops the attachments as expected, and the `SaveAsFile` of an embedded message, were not run.
- An attachment that is an embedded message (`olEmbeddeditem`) is stored as `.msg`; a link or OLE object has no file and is left out.
- `read_skill_file` on a `.msg` runs here on the UI thread (it is COM), not in the background like the other file types.
