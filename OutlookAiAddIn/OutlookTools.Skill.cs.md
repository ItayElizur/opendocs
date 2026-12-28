# OutlookTools.Skill.cs

- The attachments are saved first, then the message with `SaveAs`, then the `.msg` is reopened with `Session.OpenSharedItem`, its attachments are deleted in memory and it is saved under a new name that replaces the first. The mailbox item is never changed. Checked by hand in Outlook 16 on a throwaway message (never saved or sent): 332 KB with 3 attachments became 10 KB with 0, subject and Hebrew body intact; `SaveAsFile` wrote the files. NOT VERIFIED AGAINST LIVE OUTLOOK: a message stored in a mailbox, an embedded message with content (the test one had none, `SaveAsFile` wrote a 4.6 KB empty one), and the flow through the add-in.
- An attachment that is an embedded message (`olEmbeddeditem`) is stored as `.msg`; a link or OLE object has no file and is left out.
- `read_skill_file` on a `.msg` runs here on the UI thread (it is COM), not in the background like the other file types.
