import { startAddIn, SHARED_TOOLS, SHARED_TOOL_DISPLAY } from '@officeai/app-shell'
import { READER_TOOLS, ALL_TOOLS } from './tools'
import { POWERPOINT_TOOL_DISPLAY, STARTERS } from './display'
import { SYSTEM_PROMPT } from './prompt'
import { prepareHtmlSlide } from './htmlSlides'

// PowerPoint add-in entry point: wires this app's tools (tools.ts), UI text (display.ts) and system prompt
// (prompt.ts) into the shared app shell (@officeai/app-shell), which holds everything else - the WebView2 bridge,
// settings, transport, chat-UI mount and AgentLoop event plumbing.

startAddIn({
  tools: [...ALL_TOOLS, ...SHARED_TOOLS],
  toolDisplay: { ...POWERPOINT_TOOL_DISPLAY, ...SHARED_TOOL_DISPLAY },
  systemPrompt: SYSTEM_PROMPT,
  starters: STARTERS,
  // 'search_contacts' is the shared tool (SHARED_TOOLS); PowerPointTools.cs lists it too.
  readOnlyTools: [...READER_TOOLS.map((t) => t.name), 'search_contacts'],
  // FT-2 Task 4/5: the current slide/shape/text selection is injected into
  // per-turn context as slideIndex/shapeIndex (see PowerPointAiAddIn/
  // TaskPaneHost.cs's OnSelectionChanged) and the scope-hint pill reads
  // "Whole deck" rather than Word's "Whole document" when nothing is selected.
  // Not offered to a model that cannot view images (Settings, "This model can view images").
  pictureTools: ['view_slide'],
  prepareCalls: { add_html_slide: prepareHtmlSlide },
  useSelectionContext: true,
  scopeUnit: 'deck',
  // PowerPoint has no tracked changes, so the trackChanges slot is "Edits with approval": every tool, asking before each
  // call as policy.json sets (the shipped file asks before every change). Full autonomy never asks.
  modeOverrides: {
    trackChanges: {
      label: { en: 'Edits with approval', he: 'עריכה באישור' },
      description: { en: "Any edit; asks for your approval as your organization's policy sets", he: 'כל עריכה; מבקש את אישורך לפי מדיניות הארגון' },
    },
  },
})
