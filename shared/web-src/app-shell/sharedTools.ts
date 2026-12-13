// Tools defined once and added to the Word, Excel and PowerPoint entry.ts files as `...SHARED_TOOLS` /
// `...SHARED_TOOL_DISPLAY`. A new shared tool is one more entry in each of the two exports below; the apps do not change.
// Shared tools are not added to any app's readOnlyTools / commentOnlyExtraTools unless they are read-only: `save` is
// advertised from Track Changes up; `search_contacts` is read-only, so each app lists it in its read-only tools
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

export const SHARED_TOOLS = [SAVE_TOOL, SEARCH_CONTACTS_TOOL]

export const SHARED_TOOL_DISPLAY = { save: SAVE_TOOL_DISPLAY, search_contacts: SEARCH_CONTACTS_TOOL_DISPLAY }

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
      "For a binary file (such as an image) it returns the file's full path, to pass to a tool that takes a file path.",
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
    name: 'search_memory',
    description: "Searches the user's saved long-term memories (all topics) for any of the words in the query.",
    inputSchema: { type: 'object', properties: { query: { type: 'string', description: 'Words to look for, e.g. a name or a subject.' } }, required: ['query'] },
  },
  {
    name: 'read_memory',
    description: 'Reads every entry of one memory topic, numbered.',
    inputSchema: { type: 'object', properties: { topic: { type: 'string', description: 'A topic name, e.g. people, preferences, work, other.' } }, required: ['topic'] },
  },
  {
    name: 'save_memory',
    description:
      'Saves one short, stable fact to long-term memory (people, preferences, work or other). One fact per call, one line, written so it makes sense on its own. ' +
      'Follow the memory rules in the system prompt, and tell the user what you saved.',
    inputSchema: {
      type: 'object',
      properties: {
        topic: { type: 'string', description: 'people, preferences, work or other.' },
        fact: { type: 'string', description: 'The fact, at most 1000 characters.' },
      },
      required: ['topic', 'fact'],
    },
  },
  {
    name: 'forget_memory',
    description:
      'Removes one memory. Give the topic, the entry number and its exact text as read_memory or search_memory showed it; ' +
      'if the entry has changed since, nothing is removed.',
    inputSchema: {
      type: 'object',
      properties: {
        topic: { type: 'string', description: 'The topic the entry is in.' },
        number: { type: 'integer', description: "The entry's number." },
        text: { type: 'string', description: "The entry's exact text." },
      },
      required: ['topic', 'number', 'text'],
    },
  },
]

export const MEMORY_TOOL_DISPLAY = {
  search_memory: {
    label: { en: 'Search memory', he: 'חיפוש בזיכרון' },
    description: { en: 'Looks through what the assistant remembers about you.', he: 'מחפש במה שהעוזר זוכר עליך.' },
  },
  read_memory: {
    label: { en: 'Read memory', he: 'קריאת זיכרון' },
    description: { en: 'Reads one topic of what the assistant remembers.', he: 'קורא נושא אחד ממה שהעוזר זוכר.' },
  },
  save_memory: {
    label: { en: 'Remember', he: 'שמירה בזיכרון' },
    description: { en: 'Saves a fact to the assistant\'s memory on this computer.', he: 'שומר עובדה בזיכרון של העוזר במחשב הזה.' },
  },
  forget_memory: {
    label: { en: 'Forget', he: 'מחיקה מהזיכרון' },
    description: { en: 'Removes one fact from the assistant\'s memory.', he: 'מסיר עובדה אחת מהזיכרון של העוזר.' },
  },
}
