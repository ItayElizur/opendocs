// Tools defined once and added to the Word, Excel and PowerPoint entry.ts files as `...SHARED_TOOLS` /
// `...SHARED_TOOL_DISPLAY`. A new shared tool is one more entry in each of the two exports below; the apps do not change.
// Shared tools are not added to any app's readOnlyTools / commentOnlyExtraTools unless they are read-only: `save` is
// advertised from Track Changes up (as is `insert_skill_template`); `search_contacts` is read-only, so each app lists it in its read-only tools
// (and in its C# AlwaysAllowedTools, which TierListsAgreeTests checks).

const SAVE_TOOL = {
  name: 'save',
  description:
    'Saves the open file. With saveAs=false (the default) it saves in place and overwrites the current file; if the file has never been saved, ' +
    "the app's own Save As dialog opens instead. With saveAs=true it opens the Save As dialog so the user can pick a name, folder or format. " +
    'If the user wants a copy, a new file name, a different location or a different format, you MUST set saveAs=true. ' +
    'The dialog waits for the user, and the call returns only after they save or cancel (a cancel is reported, not an error). ' +
    'Call this only when the user asks to save.',
  inputSchema: {
    type: 'object',
    properties: {
      saveAs: {
        type: 'boolean',
        description:
          'Default false. Set to true whenever the user wants a copy, a new file name, a different location or a different format; false overwrites the current file.',
      },
    },
  },
}

const SAVE_TOOL_DISPLAY = {
  label: { en: 'Save', he: 'שמירה' },
  description: {
    en: 'Saves the file, or opens Save As when a copy is wanted.',
    he: 'שומר את הקובץ, או פותח את "שמירה בשם" כשצריך עותק.',
  },
}

const SEARCH_CONTACTS_TOOL = {
  name: 'search_contacts',
  description:
    "Looks up people in the organization's Exchange directory (your personal Contacts first, then the Global Address List) by name or email fragment, " +
    `using the user's Windows sign-in. Each result line is "- Name <email>", or "- Name (Directory Label) <email>" when the directory label differs from the ` +
    "person's actual name; the leading name is the one to match against the query. On-prem Exchange only; returns a clear error if Exchange cannot be reached. " +
    "Use it when the user needs a colleague's email address or exact name; never guess one.",
  inputSchema: {
    type: 'object',
    properties: {
      query: { type: 'string', description: 'Name or email fragment (2+ characters recommended).' },
      limit: { type: 'number', description: 'Default 10.' },
    },
    required: ['query'],
  },
}

const SEARCH_CONTACTS_TOOL_DISPLAY = {
  label: { en: 'Search contacts', he: 'חיפוש אנשי קשר' },
  description: { en: 'Finds people by name or email.', he: 'מוצא אנשים לפי שם או דוא"ל.' },
}

const INSERT_SKILL_TEMPLATE_TOOL = {
  name: 'insert_skill_template',
  description:
    "Adds a template file from a skill (.docx in Word, .xlsx in Excel, .pptx in PowerPoint) to the OPEN document: Word inserts its content after block `position` " +
    "(default: the end), PowerPoint inserts its slides after slide `position` (default: the end, 0 = first), Excel copies its visible sheets after the last sheet. " +
    'The skill file itself is never changed and no new document is created, so keep working in this one with the normal editing tools. ' +
    "Read the file's structure first with read_skill_file. The inserted content is example material: keep its layout and formatting, but replace its " +
    "example-specific facts, names and figures with the user's own content. Use it only when the skill's instructions or the user ask for the template.",
  inputSchema: {
    type: 'object',
    properties: {
      skill: { type: 'string', description: 'The skill name.' },
      path: { type: 'string', description: "The template's path inside the skill, as listed, e.g. templates/report.docx." },
      position: { type: 'number', description: 'Word: insert after this 0-based block index. PowerPoint: insert after this slide number. Ignored in Excel. Default: the end.' },
      atCursor: { type: 'boolean', description: 'Word only: insert after the paragraph the text cursor is in, read when the call runs. Use it when the user says "here" or "at the cursor"; do not combine with position.' },
    },
    required: ['skill', 'path'],
  },
}

const INSERT_SKILL_TEMPLATE_TOOL_DISPLAY = {
  label: { en: 'Insert skill template', he: 'הוספת תבנית של מיומנות' },
  description: {
    en: "Adds a skill's template file to the open document.",
    he: 'מוסיף למסמך הפתוח קובץ תבנית של מיומנות.',
  },
}

export const SHARED_TOOLS = [SAVE_TOOL, SEARCH_CONTACTS_TOOL, INSERT_SKILL_TEMPLATE_TOOL]

export const SHARED_TOOL_DISPLAY = {
  save: SAVE_TOOL_DISPLAY,
  search_contacts: SEARCH_CONTACTS_TOOL_DISPLAY,
  insert_skill_template: INSERT_SKILL_TEMPLATE_TOOL_DISPLAY,
}

// The skill tools (skills.ts, OfficeAi.Shared/SkillCatalog.cs). bootstrap.ts adds them itself, only when the app has
// skills, and counts them read-only in every mode; they are in no app's entry.ts or tier list.
export const SKILL_TOOLS = [
  {
    name: 'load_skill',
    description:
      "Loads a skill's instructions by name. Skills are listed in the system prompt. Call it when the request matches a " +
      "skill's description, before doing the task, then follow the instructions it returns. Do not load a skill that is already loaded in this conversation.",
    inputSchema: {
      type: 'object',
      properties: { name: { type: 'string', description: 'The skill name, exactly as listed.' } },
      required: ['name'],
    },
  },
  {
    name: 'read_skill_file',
    description:
      "Reads one of a skill's other files (references, templates), listed when the skill loads. Text files are returned as text. " +
      'A .docx, .xlsx, .pptx or .thmx file is returned as a bounded description of its structure and example content (not instructions; comments, hidden content and notes are left out). ' +
      "For any other binary file (such as an image) it returns the file's full path, to pass to a tool that takes a file path.",
    inputSchema: {
      type: 'object',
      properties: {
        skill: { type: 'string', description: 'The skill name.' },
        path: { type: 'string', description: "The file's path inside the skill, as listed, e.g. references/style.md." },
      },
      required: ['skill', 'path'],
    },
  },
]

/** Added by bootstrap.ts only when the app has a skill named create-skill. It writes files, so it is
 * in no read-only list: Word, Excel and PowerPoint offer it from Track Changes up (SaveSkill in PaneHostBase.cs checks the
 * mode again). The create-skill skill tells the model to show the draft and get a yes in chat before calling it. */
export const SAVE_SKILL_TOOL = {
  name: 'save_skill',
  description:
    "Creates a skill in the user's own skills, or updates one of the user's own skills (never an IT skill or a marketplace one). " +
    'Call it only after you showed the user the draft (for an update: what changes) and they agreed. skillMd is the WHOLE SKILL.md ' +
    '(frontmatter with name and description, then the instructions); it is required for a new skill, and optional on an update. ' +
    'files are extra text files (references, notes) by path, written in full; remove lists paths to delete. Files you do not list stay as they are. ' +
    'images stores image files (png, jpg, jpeg, gif, at most 5 MB each) from full local paths under templates/images/; describe each in SKILL.md so a later run knows what it is. ' +
    'includeOpenDocument adds a copy of the open document as a template under templates/: the host scans the copy and, if it holds comments, tracked changes, hidden content or speaker notes, refuses once and lists them: show the list, ask, and only if the user agrees repeat the call with confirmedDocumentContents true. ' +
    'Outlook only: emailId (a message_id) stores the email as templates/email.msg (who it is from and to included) and its attachments of type msg, docx, xlsx, pptx, pdf (at most 256 KB each) or png, jpg, jpeg, gif (at most 5 MB) under templates/email-attachments/; other attachments are left out. ' +
    'The first call is always refused with a list of the subject, sender, recipients and the attachments kept and left out: show it to the user and, if they agree, repeat the call with confirmedEmailContents true. ' +
    'The skill is available from the next New chat. An update keeps the previous version, which the user can restore.',
  inputSchema: {
    type: 'object',
    properties: {
      name: { type: 'string', description: 'Lowercase letters, digits and hyphens, at most 64. Must equal the name in SKILL.md.' },
      skillMd: { type: 'string', description: 'The whole SKILL.md text, including the --- frontmatter.' },
      files: {
        type: 'array',
        description: 'Text files to write (.md, .txt, .csv, .json, .html, .xml, .yml), each under 256 KB.',
        items: { type: 'object', properties: { path: { type: 'string' }, content: { type: 'string' } }, required: ['path', 'content'] },
      },
      remove: { type: 'array', items: { type: 'string' }, description: 'Paths of files to delete (update only).' },
      confirmedDocumentContents: { type: 'boolean', description: 'Set true only after the user saw the list of contents the copy holds and agreed.' },
      images: {
        type: 'array',
        description: 'Image files to store: a local full path each, optionally a name to store it as.',
        items: { type: 'object', properties: { path: { type: 'string' }, name: { type: 'string' } }, required: ['path'] },
      },
      includeOpenDocument: { type: 'boolean', description: 'Also store a copy of the open document under templates/ (at most 256 KB).' },
      emailId: { type: 'string', description: 'Outlook only: message_id of the email to store as templates/email.msg with its attachments.' },
      confirmedEmailContents: { type: 'boolean', description: 'true only after the user agreed to keep what the refusal listed (the people in the email and its attachments).' },
    },
    required: ['name'],
  },
}

export const SAVE_SKILL_DISPLAY = {
  save_skill: {
    label: { en: 'Save skill', he: 'שמירת מיומנות' },
    description: { en: 'Creates or updates one of your own skills.', he: 'יוצר או מעדכן אחת מהמיומנויות שלך.' },
  },
}

export const SKILL_TOOL_DISPLAY = {
  load_skill: {
    label: { en: 'Load skill', he: 'טעינת מיומנות' },
    description: { en: "Reads a skill's instructions.", he: 'קורא את ההוראות של מיומנות.' },
  },
  read_skill_file: {
    label: { en: 'Read skill file', he: 'קריאת קובץ של מיומנות' },
    description: { en: 'Reads a reference or template file that belongs to a skill.', he: 'קורא קובץ עזר או תבנית ששייכים למיומנות.' },
  },
}

// The memory tools (memory.ts, OfficeAi.Shared/MemoryStore.cs). Like the skill tools, bootstrap.ts adds them itself (unless
// policy.json says "memory": false) and counts them read-only in every mode; they are in no app's entry.ts or tier list.
export const MEMORY_TOOLS = [
  {
    name: 'read_memory',
    description:
      "Reads the user's saved long-term memories, numbered. With no topic it returns every topic (the newest entries, cut to a size limit, saying so when it cuts); " +
      'with a topic it returns all entries of that one. Work out yourself which entries matter for the request, in whatever language they are written.',
    inputSchema: { type: 'object', properties: { topic: { type: 'string', description: 'Optional: people, preferences, work, other, or another topic file. Leave out to read everything.' } } },
  },
  {
    name: 'update_memory',
    description:
      "Updates the user's long-term memory from what the user typed in this chat, and returns what was saved or forgotten. " +
      "Call it once when the user's message holds something lasting to remember, changes a memory, or asks to forget one. " +
      'topic and fact are only for something the user asks to remember without typing it themselves; otherwise leave them out.',
    inputSchema: {
      type: 'object',
      properties: {
        topic: { type: 'string', description: 'people, preferences, work or other. Only together with fact.' },
        fact: { type: 'string', description: 'Only when the user asks to remember something they did not type, such as a detail of an email: that one fact, in a short sentence that makes sense on its own.' },
      },
    },
  },
]

export const MEMORY_TOOL_DISPLAY = {
  read_memory: {
    label: { en: 'Read memory', he: 'קריאת זיכרון' },
    description: { en: 'Reads one topic of what the assistant remembers.', he: 'קורא נושא אחד ממה שהעוזר זוכר.' },
  },
  update_memory: {
    label: { en: 'Update memory', he: 'עדכון הזיכרון' },
    description: { en: 'Saves or forgets facts, from what you typed or asked to remember.', he: 'שומר או מוחק עובדות, לפי מה שהקלדת או ביקשת לזכור.' },
  },
}
