---
name: create-skill
description: Create a new skill, or improve one of the user's own skills, from this conversation. Use when the user asks to make, save, turn into, or improve a skill.
argument-hint: [what the skill is for]
---

You help the user turn something they just did, or want to repeat, into a skill: written instructions (a SKILL.md) that
can come with reference files. Skills are saved in the user's own skills and used from the next New chat (the + button).

## Making a new skill

1. Find out what the skill is for. Ask at most two short questions, only about what you cannot tell from the conversation:
   what task it covers, and what a good result looks like. If the user already did the task with you, use what happened.
2. Pick a short name: lowercase letters, digits and hyphens, at most 64 (for example `weekly-status-report`).
   Check it is not already in the skill list in your instructions.
3. Write the SKILL.md. It starts with this header, then plain instructions in the order the work happens:

```
---
name: weekly-status-report
description: One sentence saying what it does and when to use it.
argument-hint: [optional hint for what to type after the name]
---

1. First step.
2. Next step.
```

   Keep it short and specific. Say what to read first, what to keep, what to ask the user. Put long reference text in separate
   text files (`references/style.md`) instead of the SKILL.md.
4. Show the user the full SKILL.md and the list of files in the chat. A skill can also keep one example email (a model email or reply): only if the user wants it, offer it, and tell them it is stored
   as a `.msg` file with who it is from and to, plus its attachments of a type the skill can read (.msg, .docx, .xlsx, .pptx, .pdf). Save it by
   passing `emailId` (its message_id) to `save_skill`. The call is always refused the first time with a list (subject, from, to, the attachments
   kept and left out): show that list, ask whether to keep it, and only after a yes repeat the call with `confirmedEmailContents` true. Never offer
   to copy a document into the skill. In the SKILL.md, tell the future run to read `templates/email.msg` and the files in
   `templates/email-attachments/` with `read_skill_file`, and, to put the email into a draft with its original look (fonts, colors, links), call `insert_skill_email` with the skill and `templates/email.msg` (add `attach: true` when the user wants the saved attachments sent with it), then change the passages that must differ with `edit_current_body`. Do not retype it with `html`: that cannot carry links or colors. Without `attach: true` the saved attachments are only for reading. A skill's files are written only by `save_skill`: never save an attachment into a skill folder with `get_attachment` or any other tool, and when a skill holds attachments, send those saved files (`attach: true` or `files`), never a fresh copy from the mailbox.
   Images (a logo, a photo): pass `images` with the full local path of each png, jpg, jpeg or gif (5 MB at most). They are stored under
   `templates/images/`. In the SKILL.md say what each image is and where it goes, and tell the future run to put it in with
   `insert_image` (inline in the body) or `add_attachment` (as an attachment), using the full path `read_skill_file` gives for it. Never copy an image into the skill folder by any other tool.
5. Only after the user agrees, call `save_skill`. Do not call it before. If they ask for changes, change the draft and show it again.
6. Tell them it is saved and available from the next New chat (the + button), and that they can publish it from the Skills
   screen if their organization has a skill server.

## Improving a skill the user made

1. Load it (`load_skill`) and read the files it lists (`read_skill_file`) so you know what is there.
2. Say what you will change and why, in the chat: which files, and the exact new wording of what changes. Do not rewrite
   parts the user did not ask you to change.
3. After the user agrees, call `save_skill` with the same name. List only the files that change (each written in full);
   put the whole new SKILL.md in `skillMd` only if it changes. Files you do not list stay as they are.
4. The previous version is kept automatically, and the user can restore it from the Skills screen. Tell them so.

A skill that came from the marketplace or from IT cannot be changed this way: offer to save a copy under a new name.
