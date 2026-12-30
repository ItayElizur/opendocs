# OutlookTools.Attachments.cs

- `get_attachment` saves only into `%LOCALAPPDATA%\OpenDocs\Outlook\Attachments\`. It had an optional `save_dir`, and in a live test the model used it to write an email's attachment straight into a skill's folder (the path comes back from `load_skill`), around `save_skill`: no `.msg`, no history entry, no confirm list. The tool is a read tool, so it also ran in Read only mode, and the folder could have been any folder on the machine. The argument was removed; skills get files through `save_skill` only.
