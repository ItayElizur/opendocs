import './chat-ui.css'
import { AI_PROVIDERS, canViewImages, type AiProviderId, type ReasoningEffort } from '@officeai/ai-provider'
import { continueList } from './list-continue'
export { mountMarketplace, type MarketplaceHost, type MarketplaceView, type InstalledSkillInfo, type OfficeApp, type HostReply } from './marketplace'
import { closestName, filterSkills, filterTools, paletteState, parseDirectCall, scanArgs, schemaParams, findDirectToken, findSkillMentions, skillTokenAt, suggestTool, validateArgs, type PaletteSkill, type PaletteState, type SkillToken } from './tool-palette'

export { findSkillMentions } from './tool-palette'

export type EditingMode = 'readOnly' | 'commentOnly' | 'trackChanges' | 'fullAutonomy'

export type ModeOverrides = Partial<Record<EditingMode, { label: { en: string; he: string }; description: { en: string; he: string } }>>

export type Lang = 'en' | 'he'

/** 'en'/'he' are explicit overrides; 'default' follows Office's own UI
 * display language, read once at pane startup (see
 * OfficeAi.Shared/OfficeLanguage.cs) - not re-checked while the pane stays
 * open. Mirrors the theme preference's exact shape/resolution philosophy. */
export type LangPref = Lang | 'default'

const STRINGS: Record<string, Record<Lang, string>> = {
  panelTitle:           { en: 'OpenDocs', he: 'אופן דוקס' },
  inputPlaceholder:     { en: 'Ask OpenDocs to edit this document...', he: 'בקש מ-אופן דוקס לערוך את המסמך...' },
  send:                 { en: 'Send', he: 'שלח' },
  stop:                 { en: 'Stop', he: 'עצור' },
  paletteUnknownKey:    { en: 'not a parameter of this tool', he: 'אינו פרמטר של הכלי' },
  paletteNoParams:      { en: '(no parameters)', he: '(ללא פרמטרים)' },
  stopDirect:           { en: "A direct tool call can't be stopped", he: 'לא ניתן לעצור הרצה ישירה של כלי' },
  newChat:              { en: 'New chat', he: 'שיחה חדשה' },
  settings:             { en: 'Settings', he: 'הגדרות' },
  closePane:            { en: 'Close pane', he: 'סגור חלונית' },
  conversation:         { en: 'Conversation', he: 'שיחה' },
  marketplace:          { en: 'Skills', he: 'כישורים' },
  skillsChanged:        { en: 'Your skills changed. Start a new chat (+) to use them.', he: 'הכישורים שלך השתנו. התחל שיחה חדשה (+) כדי להשתמש בהם.' },
  closeBanner:          { en: 'Close', he: 'סגור' },
  loadingSkills:        { en: 'Loading your skills…', he: 'טוען את הכישורים שלך…' },
  settingsBaseUrl:      { en: 'API Base URL', he: 'כתובת בסיס API' },
  settingsApiKey:       { en: 'API Key', he: 'מפתח API' },
  showApiKey:           { en: 'Show API key', he: 'הצג מפתח API' },
  hideApiKey:           { en: 'Hide API key', he: 'הסתר מפתח API' },
  settingsModel:        { en: 'Model name', he: 'שם המודל' },
  modelNeedKey:         { en: 'Enter an API key first', he: 'הזינו תחילה מפתח API' },
  modelNeedUrl:         { en: 'Enter the Base URL first', he: 'הזינו תחילה את כתובת הבסיס' },
  modelStatusNeedKey:   { en: 'The model list loads once a key is entered.', he: 'רשימת המודלים נטענת לאחר הזנת מפתח.' },
  modelStatusNeedUrl:   { en: 'The model list loads once the Base URL is entered.', he: 'רשימת המודלים נטענת לאחר הזנת כתובת הבסיס.' },
  modelLoading:         { en: 'Loading models…', he: 'טוען מודלים…' },
  modelLoaded:          { en: '{n} models loaded.', he: '{n} מודלים נטענו.' },
  modelChoose:          { en: 'Choose a model', he: 'בחרו מודל' },
  modelType:            { en: 'Type the model name', he: 'הקלידו את שם המודל' },
  modelFailed:          { en: 'Could not load models: {why}. Type the model name, or try again.', he: 'לא ניתן לטעון מודלים: {why}. הקלידו את שם המודל או נסו שוב.' },
  modelOther:           { en: 'Other (type a name)…', he: 'אחר (הקלדת שם)…' },
  modelPickFromList:    { en: 'Choose from the list', he: 'בחירה מהרשימה' },
  refreshModels:        { en: 'Refresh model list', he: 'רענן רשימת מודלים' },
  settingsViewImages:   { en: 'This model can view images', he: 'המודל הזה יכול לראות תמונות' },
  settingsViewImagesNote: { en: 'Lets the assistant look at pictures of your slides. Leave it off for a text-only model: it may refuse the message.', he: 'מאפשר לעוזר להסתכל על תמונות של השקופיות. השאר כבוי עבור מודל טקסט בלבד: הוא עלול לדחות את ההודעה.' },
  settingsSkipTls:      { en: 'Skip TLS certificate verification (insecure - testing only)', he: 'דלג על אימות אישור TLS (לא מאובטח - לבדיקות בלבד)' },
  settingsLanguage:     { en: 'Language', he: 'שפה' },
  langDefault:          { en: 'Default', he: 'ברירת מחדל' },
  langDefaultNote:      { en: "Default follows Office's own display language, checked once when the panel opens.", he: 'ברירת המחדל עוקבת אחר שפת התצוגה של Office, נבדקת פעם אחת עם פתיחת החלונית.' },
  save:                 { en: 'Save', he: 'שמור' },
  historySep:           { en: 'Earlier conversation', he: 'שיחה קודמת' },
  // Chip-dock's own "start over" chip (distinct from the composer's `newChat`
  // header button, which this chip calls into via the same onNewChat) - see
  // showHistoric()/resetToEmpty() for when the dock itself is shown/hidden.
  newConversationChip:  { en: 'New conversation', he: 'שיחה חדשה' },
  scopeWholeDoc:        { en: 'Whole document', he: 'כל המסמך' },
  emptyTitle:           { en: 'What can I help with?', he: 'איך אפשר לעזור?' },
  modeReadOnly:         { en: 'Read only', he: 'קריאה בלבד' },
  modeReadOnlyDesc:     { en: 'AI can only read, never edit', he: 'הבינה יכולה רק לקרוא, לא לערוך' },
  modeCommentOnly:      { en: 'Comment only', he: 'הערות בלבד' },
  modeCommentOnlyDesc:  { en: 'Adds comments, no content edits', he: 'מוסיפה הערות בלבד, ללא עריכת תוכן' },
  modeTrackChanges:     { en: 'Track changes', he: 'מעקב אחר שינויים' },
  modeTrackChangesDesc: { en: 'Edits as reviewable revisions', he: 'עריכות כתיקונים לאישור' },
  modeFullAutonomy:     { en: 'Full autonomy', he: 'אוטונומיה מלאה' },
  modeFullAutonomyDesc: { en: 'Edits applied directly', he: 'עריכות מוחלות ישירות' },
  noticeTruncated:      { en: 'The reply was cut off by the length limit.', he: 'התשובה נקטעה עקב מגבלת האורך.' },
  noticeTurnLimit:      { en: 'The tool-step limit for this request was reached.', he: 'הגעת למגבלת שלבי הכלים לבקשה זו.' },
  noticeContinue:       { en: 'Continue', he: 'המשך' },
  retry:                { en: 'Retry', he: 'נסה שוב' },
  emptyReply:           { en: '(no reply)', he: '(אין תשובה)' },
  thinking:             { en: 'Thinking', he: 'חושב' },
  settingsProvider:     { en: 'Provider', he: 'ספק' },
  testConnection:       { en: 'Test connection', he: 'בדוק חיבור' },
  testTesting:          { en: 'Testing...', he: 'בודק...' },
  testSuccess:          { en: 'Connection OK.', he: 'החיבור תקין.' },
  sectionConnection:    { en: 'Connection', he: 'חיבור' },
  sectionBehaviour:     { en: 'Model behaviour', he: 'התנהגות המודל' },
  sectionEditing:       { en: 'Editing and tools', he: 'עריכה וכלים' },
  sectionGuidelines:    { en: 'Document guidelines', he: 'הנחיות למסמך' },
  sectionGuidelinesMemory: { en: 'Guidelines and memory', he: 'הנחיות וזיכרון' },
  sectionAppearance:    { en: 'Appearance and language', he: 'מראה ושפה' },
  sectionAdvanced:      { en: 'Advanced', he: 'מתקדם' },
  summarySet:           { en: 'Set', he: 'הוגדר' },
  summaryNotSet:        { en: 'Not set', he: 'לא הוגדר' },
  summaryToolsOn:       { en: 'Developer tools on', he: 'כלי מפתחים פעילים' },
  summaryToolsOff:      { en: 'Developer tools off', he: 'כלי מפתחים כבויים' },
  summaryTools:         { en: 'Tools: {n}', he: 'כלים: {n}' },
  managedNote:          { en: 'Your organization manages this connection. You can choose the model here or from the chat.', he: 'החיבור מנוהל על ידי הארגון. את המודל אפשר לבחור כאן או מהצ׳אט.' },
  managedSummary:       { en: 'Managed by your organization', he: 'מנוהל על ידי הארגון' },
  modelMenu:            { en: 'Model', he: 'מודל' },
  modelNone:            { en: 'No models listed. Set one in Settings.', he: 'אין מודלים ברשימה. אפשר להגדיר מודל בהגדרות.' },
  backToChat:           { en: 'Back to conversation', he: 'חזרה לשיחה' },
  settingsScreenTitle:  { en: 'Settings', he: 'הגדרות' },
  sectionLanguage:      { en: 'Language', he: 'שפה' },
  sectionScope:         { en: 'Edit scope', he: 'היקף עריכה' },
  sectionTools:         { en: 'Tools', he: 'כלים' },
  // Machine-authored Hebrew, pending native-speaker review (same flag as the
  // existing FT-1/FT-2 strings above).
  sectionTheme:         { en: 'Theme', he: 'ערכת נושא' },
  themeNote:            { en: "Default follows Office's own theme setting, checked once when the panel opens.", he: 'ברירת המחדל עוקבת אחר ערכת הנושא של Office, נבדקת פעם אחת עם פתיחת החלונית.' },
  themeLight:           { en: 'Light', he: 'בהיר' },
  themeDark:            { en: 'Dark', he: 'כהה' },
  themeDefault:         { en: 'Default', he: 'ברירת מחדל' },
  sectionReasoning:     { en: 'Reasoning effort', he: 'מאמץ חשיבה' },
  reasoningNote:        { en: "Not every model supports every tier - unsupported choices are ignored by the model, not an error.", he: 'לא כל מודל תומך בכל רמה - בחירה לא נתמכת פשוט מתעלמת מהמודל, ואינה שגיאה.' },
  reasoningDefault:     { en: 'Default', he: 'ברירת מחדל' },
  reasoningOff:         { en: 'Off', he: 'כבוי' },
  reasoningLow:         { en: 'Low', he: 'נמוך' },
  reasoningMedium:      { en: 'Medium', he: 'בינוני' },
  reasoningHigh:        { en: 'High', he: 'גבוה' },
  reasoningXHigh:       { en: 'Extra high', he: 'גבוה במיוחד' },
  sectionDeveloper:     { en: 'Developer tools', he: 'כלי פיתוח' },
  sectionMemory:        { en: 'Memory', he: 'זיכרון' },
  memoryNote:           { en: 'The assistant can remember facts you tell it, as notes you can read and edit in a folder. Memories are stored only on this computer, but the ones the assistant reads are sent to your AI provider with the conversation.', he: 'העוזר יכול לזכור עובדות שסיפרת לו, כהערות שאפשר לקרוא ולערוך בתיקייה. הזיכרונות נשמרים רק במחשב הזה, אבל אלה שהעוזר קורא נשלחים לספק הבינה המלאכותית שלך יחד עם השיחה.' },
  openMemoryFolder:     { en: 'Open memory folder', he: 'פתיחת תיקיית הזיכרון' },
  developerToolsLabel:  { en: 'Enable the ! tool palette', he: 'הפעל את לוח הכלים !' },
  developerToolsNote:   { en: 'Type ! at the start of a message to run any tool directly, without the model. The editing mode still limits which tools run.', he: 'הקלד ! בתחילת הודעה כדי להריץ כלי ישירות, בלי המודל. מצב העריכה עדיין מגביל אילו כלים רצים.' },
  confirmGenericTitle:  { en: 'Allow this action?', he: 'לאשר את הפעולה?' },
  confirmMemoryTitle:   { en: 'Save this to memory?', he: 'לשמור את זה בזיכרון?' },
  confirmField_memory:  { en: 'To remember', he: 'לזכור' },
  confirmField_action:  { en: 'Action', he: 'פעולה' },
  confirmField_what:    { en: 'What it does', he: 'מה זה עושה' },
  modeDisabledByPolicy: { en: 'Turned off by your administrator', he: 'כובה על ידי מנהל המערכת' },
  confirmField_type:    { en: 'Type', he: 'סוג' },
  confirmField_subject: { en: 'Subject', he: 'נושא' },
  confirmField_from:    { en: 'From', he: 'מאת' },
  confirmField_to:      { en: 'To', he: 'אל' },
  confirmField_date:    { en: 'Date', he: 'תאריך' },
  confirmField_start:   { en: 'Starts', he: 'התחלה' },
  confirmField_end:     { en: 'Ends', he: 'סיום' },
  confirmField_response: { en: 'Response', he: 'תגובה' },
  confirmField_change:  { en: 'Change', he: 'שינוי' },
  confirmType_mail:     { en: 'Email', he: 'דוא"ל' },
  confirmType_meetingRequest: { en: 'Meeting invitation', he: 'הזמנה לפגישה' },
  confirmType_meetingResponse: { en: 'Meeting response', he: 'תגובה לפגישה' },
  confirmType_meetingCancellation: { en: 'Meeting cancellation', he: 'ביטול פגישה' },
  confirmType_event:    { en: 'Event', he: 'אירוע' },
  confirmType_task:     { en: 'Task', he: 'משימה' },
  confirmType_other:    { en: 'Item', he: 'פריט' },
  confirmApprove:       { en: 'Approve', he: 'אשר' },
  confirmDeny:          { en: 'Deny', he: 'דחה' },
  confirmApproved:      { en: 'Approved', he: 'אושר' },
  confirmDeclined:      { en: 'Declined', he: 'נדחה' },
  allModesDisabled:     { en: 'Your administrator has turned off every editing mode, so the assistant cannot read or change anything here.', he: 'מנהל המערכת כיבה את כל מצבי העריכה, ולכן העוזר אינו יכול לקרוא או לשנות דבר כאן.' },
  err_context:          { en: 'The conversation is too long for the model. Start a new chat or remove attachments.', he: 'השיחה ארוכה מדי עבור המודל. התחל שיחה חדשה או הסר קבצים מצורפים.' },
  err_rateLimit:        { en: 'Too many requests. Try again in a few minutes.', he: 'יותר מדי בקשות. נסה שוב בעוד כמה דקות.' },
  err_credits:          { en: 'Out of credits or quota. Check your account or gateway.', he: 'נגמרו הקרדיטים או המכסה. בדוק את החשבון או את השער.' },
  err_overloaded:       { en: 'The model service is busy or unavailable. Try again shortly.', he: 'שירות המודל עמוס או אינו זמין. נסה שוב בעוד רגע.' },
  err_connect:          { en: 'Cannot reach the model server. Check your network and the Base URL.', he: 'לא ניתן להתחבר לשרת המודל. בדוק את הרשת ואת כתובת הבסיס.' },
  err_auth:             { en: 'The API key is invalid or lacks access.', he: 'מפתח ה-API אינו תקין או חסרה לו הרשאה.' },
  err_timeout:          { en: 'The model did not respond in time. Try again.', he: 'המודל לא הגיב בזמן. נסה שוב.' },
  err_cancelled:        { en: 'Stopped.', he: 'נעצר.' },
  err_model:            { en: 'Model not found or not available to your account. Check the model name in the settings.', he: 'המודל לא נמצא או שאינו זמין לחשבון שלך. בדוק את שם המודל בהגדרות.' },
  err_empty:            { en: 'The model returned nothing. Try again.', he: 'המודל לא החזיר תוכן. נסה שוב.' },
  paletteTitle:         { en: 'Direct call', he: 'קריאה ישירה' },
  paletteRun:           { en: 'runs the call without the model', he: 'מריץ את הקריאה בלי המודל' },
  paletteOf:            { en: 'of', he: 'מתוך' },
  paletteRead:          { en: 'Read', he: 'קריאה' },
  paletteWrite:         { en: 'Write', he: 'כתיבה' },
  paletteNavigate:      { en: 'navigate', he: 'ניווט' },
  paletteComplete:      { en: 'complete', he: 'השלמה' },
  paletteRunKey:        { en: 'run', he: 'הרצה' },
  paletteClose:         { en: 'close', he: 'סגירה' },
  paletteNoMatch:       { en: 'No tool matches', he: 'אין כלי תואם' },
  paletteNoMatchHint:   { en: 'Type ! alone to list every tool.', he: 'הקלד ! לבד כדי לראות את כל הכלים.' },
  paletteUnknown:       { en: 'Unknown tool', he: 'כלי לא מוכר' },
  paletteUnknownHint:   { en: 'It has no signature, so Enter will not run it.', he: 'אין לו חתימה, ולכן Enter לא יריץ אותו.' },
  paletteDidYouMean:    { en: 'Did you mean', he: 'התכוונת ל' },
  paletteBlocked:       { en: 'Not available in the current mode', he: 'לא זמין במצב הנוכחי' },
  paletteBlockedHint:   { en: 'Change the edit mode first. The add-in refuses this tool otherwise.', he: 'שנה קודם את מצב העריכה. אחרת התוסף ידחה את הכלי.' },
  paletteBadArgs:       { en: 'Arguments do not match the signature', he: 'הארגומנטים לא תואמים לחתימה' },
  skillPaletteTitle:    { en: 'Skills', he: 'מיומנויות' },
  skillNoMatch:         { en: 'No skill matches', he: 'אין מיומנות תואמת' },
  skillNoMatchHint:     { en: 'Type / alone to list every skill.', he: 'הקלד / לבד כדי לראות את כל המיומנויות.' },
  paletteBusy:          { en: 'Wait for the current run to finish before a direct call.', he: 'המתן לסיום ההרצה הנוכחית לפני קריאה ישירה.' },
  sectionDocMessage:    { en: 'App guidelines', he: 'הנחיות לאפליקציה' },
  reloadDocMessage:     { en: 'Reload the saved guidelines (replaces what is in the box)', he: 'טען מחדש את ההנחיות השמורות (מחליף את מה שבתיבה)' },
  scopeNote:            { en: 'Applies immediately and resets tool registration below.', he: 'חל מיידית ומאפס את רישום הכלים למטה.' },
  docMessagePlaceholder:{ en: 'Background and guidelines for every document in this app - included at the start of every new conversation.', he: 'רקע והנחיות לכל המסמכים באפליקציה הזו - ייכלל בתחילת כל שיחה חדשה.' },
  docMessageSaveNote:   { en: 'Applies at the start of the next New chat, not the current conversation.', he: 'חל בתחילת השיחה החדשה הבאה, לא בשיחה הנוכחית.' },
  savedNote:            { en: 'Saved', he: 'נשמר' },
  toolOutOfScopeHint:   { en: 'Not available in the current edit scope - change the scope above to enable.', he: 'לא זמין בהיקף העריכה הנוכחי - שנה את ההיקף למעלה כדי לאפשר.' },
  toolsAvailable:       { en: 'Available', he: 'זמינים' },
  toolsOutOfScope:      { en: 'Out of scope', he: 'מחוץ להיקף' },
  discardChangesConfirm:{ en: 'Discard unsaved changes?', he: 'לבטל שינויים שלא נשמרו?' },
  discardKeep:          { en: 'Keep editing', he: 'המשך לערוך' },
  discardYes:           { en: 'Discard', he: 'בטל שינויים' },
  lastToolRefused:      { en: 'At least one tool must stay registered.', he: 'לפחות כלי אחד חייב להישאר רשום.' },
  // FT-2 Task 5: per-app "no selection" wording and the selection pill's
  // small localized vocabulary (Excel's extent words, PowerPoint's counts).
  scopeWholeSheet:      { en: 'Whole sheet', he: 'כל הגיליון' },
  scopeWholeDeck:       { en: 'Whole deck', he: 'כל המצגת' },
  scopeSelectionPrefix: { en: 'Selection: "', he: 'בחירה: "' },
  scopeColumn:          { en: 'column', he: 'עמודה' },
  scopeColumns:         { en: 'columns', he: 'עמודות' },
  scopeRow:             { en: 'row', he: 'שורה' },
  scopeRowsWithData:    { en: 'rows with data', he: 'שורות עם נתונים' },
  scopeWithData:        { en: 'with data', he: 'עם נתונים' },
  scopeEmpty:           { en: 'empty', he: 'ריק' },
  scopeAreas:           { en: 'areas', he: 'אזורים' },
  scopeCells:           { en: 'cells', he: 'תאים' },
  scopeSlide:           { en: 'slide', he: 'שקופית' },
  scopeSlides:          { en: 'slides', he: 'שקופיות' },
  scopeShape:           { en: 'shape', he: 'צורה' },
  scopeShapes:          { en: 'shapes', he: 'צורות' },
  scopeCharts:          { en: 'charts', he: 'תרשימים' },
  scopePictures:        { en: 'pictures', he: 'תמונות' },
  scopeTextIn:          { en: 'text in', he: 'טקסט ב' },
  // Post-hoc addition (2026-08-24, user-reported): Word table/chart/SmartArt
  // selection nouns, so the pill shows a real pointer instead of nothing.
  scopeTable:           { en: 'Table', he: 'טבלה' },
  scopeChart:           { en: 'Chart', he: 'תרשים' },
  scopeSmartArt:        { en: 'SmartArt', he: 'SmartArt' },
  // Outlook: mailbox scope + selected-mail pill.
  scopeWholeMailbox:    { en: 'Whole mailbox', he: 'כל תיבת הדואר' },
  scopeEmail:           { en: 'Selected email', he: 'הודעה נבחרת' },
  scopeEmails:          { en: 'emails', he: 'הודעות' },
  // Outlook item window: the one draft or event the pane belongs to, before it has a subject.
  scopeThisDraft:       { en: 'This draft', he: 'הטיוטה הזו' },
  scopeThisEvent:       { en: 'This event', he: 'האירוע הזה' },
  // Outlook calendar view: the selected appointment, else the dates on screen.
  scopeSelectedEvent:   { en: 'Selected event', he: 'אירוע נבחר' },
  scopeCalendar:        { en: 'Calendar', he: 'לוח שנה' },
  scopeCalendars:       { en: 'calendars', he: 'לוחות שנה' },
  // Issue #82: the pill's "x" - work on the whole scope until the selection changes.
  dismissContext:       { en: 'Ignore this selection until it changes', he: 'התעלם מהבחירה עד שתשתנה' },
}

/** The structured facts of an Excel/PowerPoint selection (FT-2 Task 5); bootstrap.ts
 * classifies the raw C# payload into one of these, and this component renders/
 * localizes the words itself (see `chat-ui.ts.md`). */
export type SelectionExtent =
  | { kind: 'cell'; address: string }
  | { kind: 'range'; address: string; rows: number; cols: number }
  | { kind: 'wholeColumn'; col: string; dataRows: number | null }
  | { kind: 'wholeColumns'; firstCol: string; lastCol: string; cols: number; dataRows: number | null }
  | { kind: 'wholeRow'; row: number }
  | { kind: 'multiArea'; areaCount: number; cellCount: number }
  | { kind: 'slides'; count: number }
  | { kind: 'shapes'; count: number; primaryName: string | null; noun?: 'charts' | 'pictures' }
  | { kind: 'shapeText'; shapeName: string | null }
  | { kind: 'wordObject'; objectKind: 'table' | 'chart' | 'smartart'; objectIndex: number }
  | { kind: 'mailSelection'; count: number; subject: string }
  | { kind: 'outlookItem'; itemKind: 'mail' | 'appointment'; subject: string }
  | { kind: 'calendarEvent'; subject: string }
  | { kind: 'calendarView'; firstDate: string; lastDate: string; calendars: string[] }

export interface SettingsSavePayload {
  provider: AiProviderId
  apiKey: string
  model: string
  baseUrl: string
  skipTlsVerify: boolean
  /** whether tools may show this provider's model pictures; saved with the provider */
  viewImages: boolean
  /** 'en'/'he'/'default', Save-gated like every other field here - see chat-ui.ts's Language section. */
  lang: LangPref
  /** 'light'/'dark'/'default', Save-gated like every other field here - see chat-ui.ts's Theme section. */
  theme: 'light' | 'dark' | 'default'
  /** only present when saved from the settings view */
  docSystemMessage?: string
  /** only present when saved from the full settings view (FT-1) - registration itself already took effect live via onToolRegistrationChange; this is an echo for symmetry with the other fields */
  registeredTools?: string[]
  /** only present when saved from the full settings view, same gating as docSystemMessage above - global, not per-provider */
  reasoningEffort?: ReasoningEffort
  /** only present when saved from the full settings view, same gating as docSystemMessage above */
  developerTools?: boolean
}

/** One tool's UI-only display info (FT-1 Task 5) - distinct from the tool's
 * model-facing JSON-schema `description`, which stays English and is tuned
 * for the model, not the user. */
export interface ToolDisplayEntry {
  name: string
  label: { en: string; he: string }
  description: { en: string; he: string }
  /** The model-facing JSON schema, for the "!" palette's signature and argument check. */
  inputSchema?: Record<string, unknown>
  /** Lowest editing mode that offers this tool, for the "!" palette's pill. */
  minMode?: EditingMode
}

export interface InitialSettings {
  /** The administrator locked the connection: the fields are hidden and left empty, and the host fills them in. */
  managed?: boolean
  provider?: AiProviderId
  apiKey?: string
  model?: string
  baseUrl?: string
  skipTlsVerify?: boolean
  /** per-provider saved values, so switching providers restores that provider's own key/model */
  providers?: Record<string, { apiKey: string; model: string; baseUrl?: string; viewImages?: boolean }>
  /** Seeds the Theme section's selected button. Defaults to 'default' if omitted. */
  theme?: 'light' | 'dark' | 'default'
  /** Seeds the Language toggle's selected button. Defaults to 'default' if omitted. */
  lang?: LangPref
  /** Seeds the Reasoning effort section's selected button. Defaults to 'default' if omitted. */
  reasoningEffort?: ReasoningEffort
  /** Seeds the Developer tools checkbox. Defaults to false if omitted. */
  developerTools?: boolean
}

export interface ModelListRequest {
  provider: AiProviderId
  baseUrl: string
  apiKey: string
  skipTlsVerify: boolean
}

export interface ChatUIOptions {
  onSend: (text: string) => void
  /** Runs `!tool({...})` without the model. Return false when it cannot start (e.g. a run is in flight); the typed text then stays in the box. Only called while Developer tools is on. */
  onDirectCall?: (name: string, args: Record<string, unknown>, text: string) => boolean
  /** Stops the in-flight run; the send button becomes a stop button while busy. Omit to leave it disabled while busy instead (see `chat-ui.ts.md`). */
  onStop?: () => void
  onNewChat: () => void
  /** The reload button beside the app guidelines: asks the host for the saved text again (another window may have changed it). */
  onReloadDocMessage?: () => void
  onModeChange: (mode: EditingMode) => void
  onSettingsSave: (settings: SettingsSavePayload) => void
  /** The composer's model button picked another model of the saved provider; the host persists it. */
  onModelChange?: (provider: AiProviderId, model: string) => void
  /** Tries connecting with the form's current (unsaved) values; resolves with a short success message, rejects with the error text. */
  onSettingsTest?: (settings: SettingsSavePayload) => Promise<string>
  /** The provider's own model list for the form's current (unsaved) values (issue #212). `refresh` skips the host's cache. Rejects with a short reason. Omit it and the model field stays a plain text box. */
  onListModels?: (request: ModelListRequest, refresh: boolean) => Promise<string[]>
  starters: Array<{ en: string; he: string }>
  /** The user clicked the pill's "x": the host stops sending the selection to the model until setSelectionScope() is called again (issue #82). */
  onDismissSelection?: () => void
  /** Every tool this app implements, for the full settings view's tool list (FT-1). Omit to leave the section empty. */
  tools?: ToolDisplayEntry[]
  /** The skills the user may call with "/name", for the "/" list. Picking one only fills the box; onSend gets the text. */
  skills?: PaletteSkill[]
  /** Long-term memory is on: the settings screen gets an "Open memory folder" button. Omit when the administrator turned memory off. */
  memory?: { openFolder: () => void }
  /** Fires immediately when a tool is toggled on/off in the settings view - registration takes effect right away, not gated behind Save. */
  onToolRegistrationChange?: (registered: string[]) => void
  // Pre-fills the settings form on mount (e.g. from the host app's own
  // persisted storage) so the user doesn't see blank fields every time they
  // reopen the document, even though a value was saved previously.
  initialSettings?: InitialSettings
  /** FT-2 Task 5: which "no selection" wording the scope-hint pill shows - defaults to 'doc' (Word). Excel passes 'sheet', PowerPoint 'deck', Outlook 'mailbox'. */
  scopeUnit?: 'doc' | 'sheet' | 'deck' | 'mailbox'
  /** Restricts the editing-mode menu to this subset, in this order. Defaults to all four modes; an empty list hides the mode menu (every mode switched off by policy). Outlook passes ['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy'] with its own meaning per mode (see modeOverrides). */
  modes?: EditingMode[]
  /** Modes the administrator's policy switches off: shown grayed out in the menu and settings, not selectable. With
   * none left selectable, the mode button is hidden. */
  disabledModes?: EditingMode[]
  /** Per-app override of a mode's label/description, falling back to the shared STRINGS
   * entry when a mode has no override (e.g. Outlook relabels commentOnly/trackChanges
   * for mail - see `chat-ui.ts.md`). */
  modeOverrides?: ModeOverrides
  /** The mode a fresh session starts in, when it's in `modes` - see defaultModeFor(). Defaults to 'trackChanges'. */
  defaultMode?: EditingMode
  /** Tool names that send/create something externally with no review step (e.g. Outlook's send_email) - their completed step renders with a distinct marker instead of the routine .ai-applied-tag. */
  autoSendTools?: string[]
  /** The Marketplace screen (marketplace.ts), mounted into its own view. Omit for no marketplace button. */
  marketplace?: (el: HTMLElement) => { show(): void; setLang(lang: Lang): void }
}

export interface ToolStepHandle {
  complete(result: { output: string; isError?: boolean; mutated?: boolean }): void
}

export interface ToolGroupHandle {
  addStep(toolName: string, input: Record<string, unknown>): ToolStepHandle
  end(): void
}

export interface ConfirmSpec {
  title: string
  /** Labelled facts about the item, one per line; each value is shown in the reading direction of its own text. */
  rows: Array<{ label: string; value: string }>
  /** Styled as a warning: the action cannot be undone. */
  danger?: boolean
}

export interface ChatUIHandle {
  addUserMessage(text: string): void
  beginAssistantMessage(): void
  updateAssistantMessage(cumulativeText: string): void
  endAssistantMessage(finalText: string): void
  /** One model turn (that called tools) finished; the run continues. Seals any
   *  midway reply so it can't be overwritten, and shows the thinking indicator
   *  again for the reasoning gap before the next turn. */
  endTurn(): void
  beginToolGroup(): ToolGroupHandle
  /** Shows an Approve/Deny card in the chat and resolves true only on Approve. Resolves false on Deny, Escape, or when `signal` aborts (Stop, New chat). */
  confirmAction(spec: ConfirmSpec, signal?: AbortSignal): Promise<boolean>
  /** stoppable=false (a direct tool call) keeps the stop button visible but inert, with a hover note saying why */
  setBusy(busy: boolean, stoppable?: boolean): void
  /** `detail` (the raw error) rides along as the hover title. `onRetry`, when passed, adds a Retry button that fires once and then removes itself. */
  showError(message: string, detail?: string, onRetry?: () => void): void
  resetToEmpty(): void
  showHistoric(messages: Array<{ role: 'user' | 'assistant'; text: string }>): void
  /** `preview` is Word's quoted-text-excerpt form; `extent` is Excel/PowerPoint's
   * structured, already-classified selection (FT-2 Task 5), rendered as-is with no
   * quoting/ellipsis. At most one of the two is set at a time (see `chat-ui.ts.md`). */
  setSelectionScope(selection: { hasSelection: boolean; preview?: string; extent?: SelectionExtent } | null): void
  /**
   * Non-error, in-transcript informational row (PP-4) - distinct from
   * showError, which is red/alarming. `onContinue`, when passed, renders a
   * button that fires once and then removes itself.
   */
  showNotice(kind: 'truncated' | 'turnLimit', onContinue?: () => void): void
  /** Shows the "skills changed, start a new chat" banner above the chat (again, if the user had closed it). */
  showSkillsChanged(): void
  /** While the host reloads the page with changed skills: the message box, Send and New chat are grayed out. */
  setLoadingSkills(on: boolean): void
  /** Looks up a STRINGS entry in the panel's current language - exposed so a
   * host app's shell (bootstrap.ts) can localize its own strings (e.g. the
   * "(no reply)" fallback) without duplicating this table. */
  translate(key: string): string
  /** FT-1 Task 4: pushes down which tools are in-scope for the current editing mode and which are currently registered. Called once after mount and again on every mode change. */
  setToolScope(available: string[], registered: string[]): void
  /** populates the app-guidelines textarea once the async load-doc-settings round trip resolves. */
  setDocSystemMessage(message: string): void
  /** Opens the settings view programmatically, as the gear button does. */
  openSettings(): void
  /**
   * Paints the already-resolved binary theme - the host (bootstrap.ts) has
   * already turned a 'default' preference into a real light/dark answer
   * using Office's theme before calling this; chat-ui.ts never resolves
   * 'default' itself, since it has no access to Office's registry state.
   */
  /** Word's frameless prototype: the pane has no title bar of its own, so show a frame and a Close button. `onClose` hides the pane. */
  setFrameless(on: boolean, onClose?: () => void): void
  setTheme(theme: 'light' | 'dark'): void
  /**
   * Paints the already-resolved binary language - the host (bootstrap.ts)
   * has already turned a 'default' preference into a real en/he answer
   * using Office's own UI display language before calling this; chat-ui.ts
   * never resolves 'default' itself, since it has no access to Office's
   * object model.
   */
  setLang(lang: Lang): void
}

const MODES: EditingMode[] = ['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy']

// The mode menu (composer) and the scope control (settings) both render from
// this list. `options.modes` narrows it per app - Outlook drops Comment only /
// Track changes, which have no meaning for mail. Order follows the passed list.
export function resolveModes(requested?: EditingMode[]): EditingMode[] {
  if (!requested || requested.length === 0) return MODES
  return requested.filter((m) => MODES.indexOf(m) !== -1)
}

// The safe, useful starting mode for a fresh session - not Full Autonomy,
// which every app previously defaulted straight into with no explicit user
// choice. `preferred` lets an app pick which of its own modes is "the least
// permissive one still worth defaulting to" (Word/Excel/PowerPoint: their
// real trackChanges tier; Outlook: its own commentOnly-as-"Draft only"
// tier) without hardcoding one mode name for every app.
export function defaultModeFor(modes: EditingMode[], preferred: EditingMode = 'trackChanges'): EditingMode {
  return modes.includes(preferred) ? preferred : (modes[0] ?? 'readOnly') // no modes: the narrowest, as a placeholder
}

function modeStringKey(mode: EditingMode): string {
  return 'mode' + mode.charAt(0).toUpperCase() + mode.slice(1)
}

function modeMenuItemsHtml(modes: EditingMode[], selected: EditingMode, disabled: Set<EditingMode>): string {
  return modes
    .map((mode) => {
      const key = modeStringKey(mode)
      const sel = mode === selected ? ' selected' : ''
      const off = disabled.has(mode) ? ' disabled" aria-disabled="true" data-t-title="modeDisabledByPolicy' : ''
      return (
        `<div class="ai-mode-menu-item${sel}${off}" data-mode="${mode}">` +
        `<span data-t="${key}">${STRINGS[key]?.en ?? mode}</span>` +
        `<span class="desc" data-t="${key}Desc">${STRINGS[key + 'Desc']?.en ?? ''}</span></div>`
      )
    })
    .join('')
}

// The header's "conversation" button: always shown, highlighted while the chat is on screen.
const CHAT_ICON = '<svg width="14" height="14" viewBox="0 0 16 16" xmlns="http://www.w3.org/2000/svg" aria-hidden="true"><rect x="1.5" y="2.5" width="13" height="8" rx="1.8" fill="currentColor"/><polygon points="4,10.5 4,13.3 7.2,10.5" fill="currentColor"/></svg>'
const MARKET_ICON = '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" xmlns="http://www.w3.org/2000/svg" aria-hidden="true"><path d="M2.5 5.5h11l-1 8.5h-9z"/><path d="M5.5 5.5V4a2.5 2.5 0 0 1 5 0v1.5"/></svg>'

function escapeHtml(s: string): string {
  const div = document.createElement('div')
  div.textContent = s
  // innerHTML escapes & < > but not quotes; a quote in a link URL must not close the href attribute.
  return div.innerHTML.replace(/"/g, '&quot;')
}

// Renders a practical subset of markdown (headings, bold/italic/code spans,
// links, unordered/ordered lists, tables, blockquotes, fenced code blocks,
// horizontal rules) for assistant messages. Every character of the model's
// raw text passes through escapeHtml before it lands in the output - the
// only real tags in the result are ones this function builds around markdown
// syntax it recognizes, so a literal "<script>" (or any other HTML) in the
// model's response renders as visible text instead of being parsed/executed.
// The model sometimes answers with the small HTML subset the editing tools take (p h1-h3 ul ol li b i u br table tr th td,
// no attributes). Those exact tags, and only those, are turned into the markdown the renderer below already draws, so the
// DOM still gets nothing but tags this file builds. A tag with an attribute, or any other tag, stays visible text. Fenced
// blocks and `code spans` are left alone. (#232)
// <ul>/<ol>/<li> as markdown list lines, nested lists indented two spaces per level. Only when the tags pair up exactly (a list
// opened inside a list item, every tag closed); otherwise they are left alone and stay visible text.
function listsToMarkdown(s: string): string {
  const tag = /<(\/?)(ul|ol|li)>/gi
  const tokens = [...s.matchAll(tag)]
  const open: string[] = []
  for (const t of tokens) {
    const name = t[2]!.toLowerCase()
    if (!t[1]) open.push(name)
    else if (open.pop() !== name) return s
  }
  if (open.length > 0 || tokens.length === 0) return s
  const lists: Array<{ ordered: boolean; n: number }> = []
  // Space around the tags is layout only; a blank line inside a list would end it.
  return s.replace(/\s*(<\/?(?:ul|ol|li)>)\s*/gi, '$1').replace(tag, (_m, close: string, name: string) => {
    name = name.toLowerCase()
    if (name === 'li') {
      if (close || lists.length === 0) return ''
      const l = lists[lists.length - 1]!
      return '\n' + '  '.repeat(lists.length - 1) + (l.ordered ? ++l.n + '. ' : '- ')
    }
    if (!close) {
      lists.push({ ordered: name === 'ol', n: 0 })
      return lists.length === 1 ? '\n\n' : ''
    }
    lists.pop()
    return lists.length === 0 ? '\n\n' : ''
  })
}

export function allowlistedHtmlToMarkdown(src: string): string {
  const kept: string[] = []
  const hold = (s: string): string => '\u0000' + (kept.push(s) - 1) + '\u0000'
  const convert = (chunk: string): string => {
    let s = chunk.replace(/`[^`\n]*`/g, hold)
    s = s.replace(/<table>([\s\S]*?)<\/table>/gi, (_m, body: string) => {
      const rows = [...body.matchAll(/<tr>([\s\S]*?)<\/tr>/gi)].map((r) =>
        [...r[1]!.matchAll(/<t[hd]>([\s\S]*?)<\/t[hd]>/gi)].map((c) => c[1]!.replace(/\s*\n\s*/g, ' ').replace(/\|/g, '\\|').trim()))
      if (rows.length === 0 || rows[0]!.length === 0) return _m
      const line = (cells: string[]): string => '| ' + cells.join(' | ') + ' |'
      return '\n\n' + [line(rows[0]!), line(rows[0]!.map(() => '---')), ...rows.slice(1).map(line)].join('\n') + '\n\n'
    })
    s = listsToMarkdown(s)
    s = s.replace(/<h([1-3])>([\s\S]*?)<\/h\1>/gi, (_m, n: string, h: string) => '\n\n' + '#'.repeat(Number(n)) + ' ' + h.trim() + '\n\n')
    s = s.replace(/<p>([\s\S]*?)<\/p>/gi, '\n\n$1\n\n')
    s = s.replace(/<br\s*\/?>/gi, '\n')
    s = s.replace(/<(b|strong)>([\s\S]*?)<\/\1>/gi, '**$2**').replace(/<(i|em)>([\s\S]*?)<\/\1>/gi, '*$2*')
    // The few entities a model writes in HTML; one pass, so &amp;lt; stays the text &lt;. The renderer escapes the result again.
    s = s.replace(/&(amp|lt|gt|quot|#39);/g, (_m, e: string) => ({ amp: '&', lt: '<', gt: '>', quot: '"', '#39': "'" })[e]!)
    return s.replace(/\u0000(\d+)\u0000/g, (_m, i: string) => kept[Number(i)]!)
  }
  const out: string[] = []
  let chunk: string[] = []
  let fence: string | null = null
  const flush = (): void => { if (chunk.length) out.push(convert(chunk.join('\n'))); chunk = [] }
  for (const line of src.replace(/\r\n?/g, '\n').split('\n')) {
    const m = line.match(/^\s*(`{3,}|~{3,})/)
    if (fence === null && m) { flush(); fence = m[1]![0]!; out.push(line) }
    else if (fence !== null) { out.push(line); if (m && m[1]![0] === fence) fence = null }
    else chunk.push(line)
  }
  flush()
  return out.join('\n')
}

// `converted`: src already went through allowlistedHtmlToMarkdown (a blockquote's inner call), so its entities are not decoded twice.
export function renderMarkdown(src: string, converted = false): string {
  const lines = (converted ? src : allowlistedHtmlToMarkdown(src)).split('\n')

  function inline(text: string): string {
    let s = escapeHtml(text)
    // Code spans are set aside first, so nothing below (bold, <u>, links) reaches into them.
    const codes: string[] = []
    s = s.replace(/`([^`]+)`/g, (_m, code: string) => '\u0000' + (codes.push(`<code>${code}</code>`) - 1) + '\u0000')
    s = s.replace(/\*\*([^\s*][^*]*?)\*\*/g, '<strong>$1</strong>')
    s = s.replace(/\*([^\s*][^*]*?)\*/g, '<em>$1</em>')
    s = s.replace(/(?<![A-Za-z0-9_])_([^\s_][^_]*?)_(?![A-Za-z0-9_])/g, '<em>$1</em>')
    s = s.replace(/&lt;u&gt;(.*?)&lt;\/u&gt;/gi, '<u>$1</u>')
    s = s.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, '<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>')
    return s.replace(/\u0000(\d+)\u0000/g, (_m, i: string) => codes[Number(i)]!)
  }

  const isTableSepLine = (line: string): boolean =>
    /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/.test(line) && line.includes('-')
  const isFence = (line: string): boolean => /^\s*(`{3,}|~{3,})/.test(line)
  const isHeading = (line: string): boolean => /^#{1,6}\s+/.test(line)
  const isRule = (line: string): boolean => /^(-{3,}|\*{3,}|_{3,})\s*$/.test(line.trim())
  const isBlockquote = (line: string): boolean => /^>\s?/.test(line)
  const isUl = (line: string): boolean => /^\s*[-*+]\s+/.test(line)
  const isOl = (line: string): boolean => /^\s*\d+[.)]\s+/.test(line)
  const isTableStart = (line: string, next: string | undefined): boolean =>
    line.includes('|') && next !== undefined && isTableSepLine(next)
  const isBlockStart = (line: string, next: string | undefined): boolean =>
    !line.trim() || isFence(line) || isHeading(line) || isRule(line) || isBlockquote(line) ||
    isUl(line) || isOl(line) || isTableStart(line, next)

  const splitRow = (line: string): string[] => {
    let row = line.trim()
    if (row.startsWith('|')) row = row.slice(1)
    if (row.endsWith('|')) row = row.slice(0, -1)
    return row.split(/(?<!\\)\|/).map((c) => c.trim().replace(/\\\|/g, '|'))
  }

  const out: string[] = []
  let i = 0
  while (i < lines.length) {
    const line = lines[i]!

    if (!line.trim()) {
      i++
      continue
    }

    if (isFence(line)) {
      const marker = line.trim()[0]!
      const codeLines: string[] = []
      i++
      while (i < lines.length && !new RegExp(`^\\s*${marker}{3,}\\s*$`).test(lines[i]!)) {
        codeLines.push(lines[i]!)
        i++
      }
      i++ // skip closing fence, or run off the end if the stream hasn't closed it yet
      out.push(`<pre><code>${escapeHtml(codeLines.join('\n'))}</code></pre>`)
      continue
    }

    const heading = line.match(/^(#{1,6})\s+(.*)$/)
    if (heading) {
      const level = heading[1]!.length
      out.push(`<h${level}>${inline(heading[2]!.trim())}</h${level}>`)
      i++
      continue
    }

    if (isRule(line)) {
      out.push('<hr>')
      i++
      continue
    }

    if (isTableStart(line, lines[i + 1])) {
      const headCells = splitRow(line)
      i += 2
      const bodyRows: string[][] = []
      while (i < lines.length && lines[i]!.trim() && lines[i]!.includes('|')) {
        bodyRows.push(splitRow(lines[i]!))
        i++
      }
      const thead = `<tr>${headCells.map((c) => `<th>${inline(c)}</th>`).join('')}</tr>`
      const tbody = bodyRows.map((r) => `<tr>${r.map((c) => `<td>${inline(c)}</td>`).join('')}</tr>`).join('')
      out.push(`<table><thead>${thead}</thead><tbody>${tbody}</tbody></table>`)
      continue
    }

    if (isBlockquote(line)) {
      const quoteLines: string[] = []
      while (i < lines.length && isBlockquote(lines[i]!)) {
        quoteLines.push(lines[i]!.replace(/^>\s?/, ''))
        i++
      }
      out.push(`<blockquote>${renderMarkdown(quoteLines.join('\n'), true)}</blockquote>`)
      continue
    }

    if (isUl(line) || isOl(line)) {
      // One block of list lines; a deeper indent nests, a numbered list that does not start at 1 keeps its start.
      let html = ''
      const open: Array<{ indent: number; tag: string }> = []
      const closeList = (): void => { html += `</li></${open.pop()!.tag}>` }
      while (i < lines.length && (isUl(lines[i]!) || isOl(lines[i]!))) {
        const m = lines[i]!.match(/^(\s*)(?:[-*+]|(\d+)[.)])\s+(.*)$/)!
        const indent = m[1]!.replace(/\t/g, '    ').length
        const tag = m[2] === undefined ? 'ul' : 'ol'
        while (open.length && indent < open[open.length - 1]!.indent) closeList()
        const top = open[open.length - 1]
        if (top && indent === top.indent) {
          if (top.tag === tag) html += '</li>'
          else closeList()
        }
        if (!top || indent !== top.indent || top.tag !== tag) {
          html += tag === 'ol' && Number(m[2]) !== 1 ? `<ol start="${Number(m[2])}">` : `<${tag}>`
          open.push({ indent, tag })
        }
        html += `<li>${inline(m[3]!)}`
        i++
      }
      while (open.length) closeList()
      out.push(html)
      continue
    }

    const paraLines: string[] = []
    while (i < lines.length && !isBlockStart(lines[i]!, lines[i + 1])) {
      paraLines.push(lines[i]!)
      i++
    }
    out.push(`<p>${paraLines.map(inline).join('<br>')}</p>`)
  }

  return out.join('')
}

function truncateForDisplay(s: string, max: number): string {
  return s.length > max ? s.slice(0, max) + '…' : s
}

/** Inline cap for a tool's rendered output; longer outputs get a "show all" toggle. */
const TOOL_OUTPUT_PREVIEW_CHARS = 2_000

// ---- Caret visual-line measurement, for the ArrowUp/ArrowDown history-recall
// gate below (caretCollapsedAtFirstLine/caretCollapsedAtLastLine). Mirrors the
// standard "textarea-caret-position" technique: clone the textarea's box model
// into a hidden same-width div and read where a marker span renders (see
// `chat-ui.ts.md` for why plain '\n'-counting doesn't work here). ----
const MIRROR_CSS_PROPS = [
  'boxSizing', 'paddingTop', 'paddingRight', 'paddingBottom', 'paddingLeft',
  'borderTopWidth', 'borderRightWidth', 'borderBottomWidth', 'borderLeftWidth',
  'fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'fontVariant', 'letterSpacing',
  'lineHeight', 'textIndent', 'textTransform', 'wordSpacing', 'tabSize',
  'direction', 'textAlign',
] as const

let caretMirrorDiv: HTMLDivElement | null = null

// Created lazily on first use and reused for the panel's lifetime (a plain
// module-level singleton - never recreated per keystroke, and there's only
// ever one composer textarea per pane).
function getCaretMirrorDiv(): HTMLDivElement {
  if (!caretMirrorDiv) {
    const div = document.createElement('div')
    div.style.position = 'absolute'
    div.style.visibility = 'hidden'
    div.style.top = '0'
    div.style.left = '0'
    div.style.overflow = 'hidden'
    div.style.whiteSpace = 'pre-wrap'
    div.style.wordWrap = 'break-word'
    div.style.wordBreak = 'break-word'
    document.body.appendChild(div)
    caretMirrorDiv = div
  }
  return caretMirrorDiv
}

// Returns the pixel offsetTop of the visual line that position `pos` in
// `textarea.value` renders on (same number for two positions on the same visual
// line, different otherwise - hard '\n' or soft wrap alike; see `chat-ui.ts.md`).
// Copies direction/textAlign from the textarea's *computed* style so RTL
// messages measure correctly too.
function measureCaretLineTop(textarea: HTMLTextAreaElement, pos: number): number {
  const div = getCaretMirrorDiv()
  const style = window.getComputedStyle(textarea)
  for (const prop of MIRROR_CSS_PROPS) {
    div.style[prop as any] = style[prop as any]
  }
  // clientWidth (not the computed CSS width) so a visible vertical
  // scrollbar - which narrows the textarea's actual text-wrapping column -
  // is accounted for too.
  div.style.width = `${textarea.clientWidth}px`

  div.textContent = ''
  div.appendChild(document.createTextNode(textarea.value.slice(0, pos)))
  const marker = document.createElement('span')
  marker.textContent = '​' // zero-width space: gives the span real geometry even at a line boundary
  div.appendChild(marker)
  div.appendChild(document.createTextNode(textarea.value.slice(pos) || '.'))
  return marker.offsetTop
}

// Exposed so tests can stub the measurement: jsdom doesn't perform real text
// layout (offsetTop is always 0), so tests reassign `.measure` to a fake
// per-position line map instead (see `chat-ui.ts.md`).
export const caretLineMeasurement = { measure: measureCaretLineTop }

// Shared by emptyStateHtml and chipDockHtml below so the two starter lists
// (inline pills, dock chips) can't drift apart from independently-edited
// copies of the same map/escape logic. Both are keyboard-activatable
// (tabindex + role="button"): see the keydown delegation next to their click
// handlers further down.
function starterItemsHtml(options: ChatUIOptions, currentLang: Lang, className: string): string {
  return options.starters
    .map((s) => `<div class="${className}" tabindex="0" role="button">${escapeHtml(s[currentLang])}</div>`)
    .join('')
}

function emptyStateHtml(options: ChatUIOptions, currentLang: Lang): string {
  const pills = starterItemsHtml(options, currentLang, 'ai-starter')
  const title = escapeHtml(STRINGS.emptyTitle[currentLang])
  return `<div class="ai-chat-empty"><img class="ai-chat-empty-bg" src="chat-empty-bg.svg" alt="" /><div class="ai-chat-empty-title" data-t="emptyTitle">${title}</div><div class="ai-starters">${pills}</div></div>`
}

// The reopened-conversation chip dock (see showHistoric()); lives outside the
// scrolling .ai-chat column so it can't be crushed toward zero height the way
// .ai-chat-empty can be (see `chat-ui.ts.md`). Reuses options.starters, plus
// one extra "New conversation" chip.
function chipDockHtml(options: ChatUIOptions, currentLang: Lang): string {
  const chips = starterItemsHtml(options, currentLang, 'ai-chip')
  const newConvoLabel = escapeHtml(STRINGS.newConversationChip[currentLang])
  // "New conversation" leads the dock - it's the action most people reopening
  // an old conversation actually want, and with overflow-x scrolling a
  // trailing chip could need a scroll to even reach.
  return `<div class="ai-chip chip-newconvo" tabindex="0" role="button">${newConvoLabel}</div>${chips}`
}

export function mountChatUI(root: HTMLElement, options: ChatUIOptions): ChatUIHandle {
  const menuModes = resolveModes(options.modes)
  const disabledModes = new Set(options.disabledModes ?? [])
  const enabledModes = menuModes.filter((m) => !disabledModes.has(m))
  const defaultMode: EditingMode = defaultModeFor(enabledModes, options.defaultMode ?? 'trackChanges')
  root.innerHTML = `
    <div class="ai-dock">
      <div class="ai-panel">
      <div class="ai-panel-header">
        <div class="ai-panel-title"><img class="ai-logo" src="logo.png" alt="" /><span data-t="panelTitle">OpenDocs</span></div>
        <div class="ai-header-actions">
          <button class="ai-header-btn" data-t-title="newChat">+</button>
          <button class="ai-header-btn" data-t-title="conversation" aria-current="page">${CHAT_ICON}</button>
          ${options.marketplace ? `<button class="ai-header-btn" data-t-title="marketplace">${MARKET_ICON}</button>` : ''}
          <button class="ai-header-btn" data-t-title="settings">&#9881;</button>
          <span class="ai-header-sep" hidden></span>
          <button class="ai-header-btn ai-close-pane" data-t-title="closePane" hidden>&#10005;</button>
        </div>
      </div>
      <div class="ai-banner" id="skillsBanner" role="status" hidden><span class="ai-banner-text" data-t="skillsChanged"></span><button type="button" class="ai-banner-x" data-t-title="closeBanner">&times;</button></div>
      <div class="ai-chat"></div>
      <div class="ai-chip-dock" id="chipDock" hidden></div>
      <div class="ai-settings-view" id="settingsView">
        <div class="ai-settings-body">
        <h3 class="ai-settings-heading" data-t="settingsScreenTitle">Settings</h3>
        <details class="ai-acc" data-acc="connection">
          <summary><span class="ai-acc-head"><span class="ai-acc-title" data-t="sectionConnection"></span><span class="ai-acc-sum" dir="auto"></span></span></summary>
          <div class="ai-settings-panel${options.initialSettings?.managed ? ' managed' : ''}" id="settingsPanel">
          ${options.initialSettings?.managed ? '<p class="ai-settings-section-note" data-t="managedNote"></p>' : ''}
          <div class="ai-field"><label data-t="settingsProvider">Provider</label><select class="ai-settings-provider"></select></div>
          <div class="ai-field ai-field-baseurl"><label data-t="settingsBaseUrl">API Base URL</label><input data-field="baseUrl" type="text" /></div>
          <div class="ai-field"><label data-t="settingsApiKey">API Key</label><div class="ai-secret"><input data-field="apiKey" type="password" /><button type="button" class="ai-secret-toggle" data-secret-toggle data-t-title="showApiKey" aria-pressed="false"><svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/><line class="ai-secret-slash" x1="3" y1="3" x2="21" y2="21"/></svg></button></div></div>
          <div class="ai-field ai-field-model">
            <label data-t="settingsModel">Model name</label>
            <div class="ai-model-row">
              <select class="ai-settings-model-select" hidden></select>
              <input class="ai-settings-model-input" data-field="model" type="text" data-t-placeholder="modelType" />
              <button type="button" class="ai-model-refresh" data-t-title="refreshModels" hidden><svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 11a8 8 0 1 0-2.3 5.7"/><path d="M20 4v7h-7"/></svg></button>
            </div>
            <div class="ai-model-status" role="status"></div>
          </div>
          <div class="ai-field ai-field-checkbox">
            <label data-t-title="settingsViewImagesNote"><input type="checkbox" data-field="viewImages" /> <span data-t="settingsViewImages">This model can view images</span></label>
          </div>
          <div class="ai-field ai-field-checkbox">
            <label><input type="checkbox" data-field="skipTlsVerify" /> <span data-t="settingsSkipTls">Skip TLS certificate verification (insecure - testing only)</span></label>
          </div>
          <button class="ai-btn-secondary ai-test-btn" data-t="testConnection" type="button">Test connection</button>
          <div class="ai-settings-test-result" id="settingsTestResult" role="status"></div>
          </div>
        </details>
        <details class="ai-acc" data-acc="behaviour">
          <summary><span class="ai-acc-head"><span class="ai-acc-title" data-t="sectionBehaviour"></span><span class="ai-acc-sum" dir="auto"></span></span></summary>
        <div class="ai-settings-section">
          <h4 data-t="sectionReasoning">Reasoning effort</h4>
          <p class="ai-settings-section-note" data-t="reasoningNote">Not every model supports every tier - unsupported choices are ignored by the model, not an error.</p>
          <div class="ai-lang-toggle ai-lang-toggle-wrap" id="reasoningToggle">
            <button class="active" data-reasoning-choice="default" data-t="reasoningDefault">Default</button>
            <button data-reasoning-choice="off" data-t="reasoningOff">Off</button>
            <button data-reasoning-choice="low" data-t="reasoningLow">Low</button>
            <button data-reasoning-choice="medium" data-t="reasoningMedium">Medium</button>
            <button data-reasoning-choice="high" data-t="reasoningHigh">High</button>
            <button data-reasoning-choice="xhigh" data-t="reasoningXHigh">Extra high</button>
          </div>
        </div>
        </details>
        <details class="ai-acc" data-acc="editing">
          <summary><span class="ai-acc-head"><span class="ai-acc-title" data-t="sectionEditing"></span><span class="ai-acc-sum" dir="auto"></span></span></summary>
        <div class="ai-settings-section">
          <h4 data-t="sectionScope">Edit scope</h4>
          <p class="ai-settings-section-note" data-t="scopeNote">Applies immediately and resets tool registration below.</p>
          <div class="ai-scope-control" id="scopeControl"></div>
        </div>
        <div class="ai-settings-section">
          <h4><span data-t="sectionTools">Tools</span> <span class="ai-tools-count" id="toolsCount"></span></h4>
          <div class="ai-tools-list" id="toolsList"></div>
        </div>
        </details>
        <details class="ai-acc" data-acc="guidelines">
          <summary><span class="ai-acc-head"><span class="ai-acc-title" data-t="${options.memory ? 'sectionGuidelinesMemory' : 'sectionGuidelines'}"></span><span class="ai-acc-sum" dir="auto"></span></span></summary>
        <div class="ai-settings-section">
          <h4 class="ai-doc-heading"><span data-t="sectionDocMessage">App guidelines</span> <button type="button" class="ai-header-btn" id="docReloadBtn" data-t-title="reloadDocMessage" aria-label="Reload">&#8635;</button></h4>
          <textarea class="ai-doc-message" id="docMessageInput" data-t-placeholder="docMessagePlaceholder" maxlength="8192"></textarea>
          <p class="ai-settings-section-note" data-t="docMessageSaveNote">Applies at the start of the next New chat, not the current conversation.</p>
        </div>
        ${options.memory ? `<div class="ai-settings-section">
          <h4 data-t="sectionMemory">Memory</h4>
          <p class="ai-settings-section-note" data-t="memoryNote">The assistant can remember facts you tell it, as notes you can read and edit in a folder. Memories are stored only on this computer, but the ones the assistant reads are sent to your AI provider with the conversation.</p>
          <button class="ai-btn-secondary" id="openMemoryFolder" data-t="openMemoryFolder" type="button">Open memory folder</button>
        </div>` : ''}
        </details>
        <details class="ai-acc" data-acc="appearance">
          <summary><span class="ai-acc-head"><span class="ai-acc-title" data-t="sectionAppearance"></span><span class="ai-acc-sum" dir="auto"></span></span></summary>
        <div class="ai-settings-section">
          <h4 data-t="settingsLanguage">Language</h4>
          <p class="ai-settings-section-note" data-t="langDefaultNote">Default follows Office's own display language, checked once when the panel opens.</p>
          <div class="ai-lang-toggle" id="langToggle">
            <button data-lang="en">English</button>
            <button data-lang="he">עברית</button>
            <button class="active" data-lang="default" data-t="langDefault">Default</button>
          </div>
        </div>
        <div class="ai-settings-section">
          <h4 data-t="sectionTheme">Theme</h4>
          <p class="ai-settings-section-note" data-t="themeNote">Default follows Office's own theme setting, checked once when the panel opens.</p>
          <div class="ai-lang-toggle" id="themeToggle">
            <button data-theme-choice="light" data-t="themeLight">Light</button>
            <button data-theme-choice="dark" data-t="themeDark">Dark</button>
            <button class="active" data-theme-choice="default" data-t="themeDefault">Default</button>
          </div>
        </div>
        </details>
        <details class="ai-acc" data-acc="advanced">
          <summary><span class="ai-acc-head"><span class="ai-acc-title" data-t="sectionAdvanced"></span><span class="ai-acc-sum" dir="auto"></span></span></summary>
        <div class="ai-settings-section">
          <h4 data-t="sectionDeveloper">Developer tools</h4>
          <p class="ai-settings-section-note" data-t="developerToolsNote">Type ! at the start of a message to run any tool directly, without the model. The editing mode still limits which tools run.</p>
          <label class="ai-checkbox-row"><input type="checkbox" data-field="developerTools" /> <span data-t="developerToolsLabel" data-bang>Enable the ! tool palette</span></label>
        </div>
        </details>
        </div>
        <div class="ai-settings-view-actions">
          <div class="ai-discard-bar" id="discardBar" role="alert" hidden>
            <span data-t="discardChangesConfirm">Discard unsaved changes?</span>
            <div class="ai-discard-buttons">
              <button class="ai-btn-secondary ai-discard-yes" id="discardYes" data-t="discardYes" type="button">Discard</button>
              <button class="ai-btn-primary" id="discardKeep" data-t="discardKeep" type="button">Keep editing</button>
            </div>
          </div>
          <button class="ai-btn-secondary" id="settingsViewBack" data-t="backToChat" type="button">Back to conversation</button>
          <div class="ai-settings-saved-note" id="settingsSavedNote" data-t="savedNote">Saved</div>
          <button class="ai-btn-primary" id="settingsViewSave" data-t="save">Save</button>
        </div>
      </div>
      <div class="ai-market-view" id="marketView"></div>
      <div class="ai-composer">
        <div class="ai-palette" id="palette" hidden></div>
        <div class="ai-input-box">
          <span class="ai-scope-hint"><span class="dot"></span><span class="label" id="scopeHintLabel">Whole document</span><button type="button" class="ai-scope-x" id="scopeHintX" data-t-title="dismissContext" hidden>&times;</button></span>
          <div class="ai-textarea-wrap">
            <div class="ai-textarea-mirror" aria-hidden="true" hidden></div>
            <textarea class="ai-textarea" rows="1" dir="auto" placeholder="Ask OpenDocs to edit this document..." data-t-placeholder="inputPlaceholder"></textarea>
          </div>
          <div class="ai-input-footer">
            <div style="position: relative;">
              <button class="ai-mode-btn"><span class="dot"></span><span id="modeBtnLabel">Full autonomy</span></button>
              <div class="ai-mode-menu" id="modeMenu">${modeMenuItemsHtml(menuModes, defaultMode, disabledModes)}</div>
            </div>
            <div class="ai-model-picker">
              <button class="ai-model-btn" type="button" aria-haspopup="true" aria-expanded="false"><span class="ai-model-btn-label" dir="ltr"></span><span aria-hidden="true">&#9662;</span></button>
              <div class="ai-model-menu" id="modelMenu" hidden></div>
            </div>
            <div class="ai-send-group">
              <button class="ai-stop-btn" data-t-title="stop" hidden>&#9632;</button>
              <button class="ai-send-btn" data-t-title="send">&#10148;</button>
            </div>
          </div>
        </div>
      </div>
      </div>
    </div>
  `

  const chatEl = root.querySelector<HTMLDivElement>('.ai-chat')!
  const chipDockEl = root.querySelector<HTMLDivElement>('#chipDock')!
  const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
  const allSkills = options.skills ?? []
  const toolNames = (options.tools ?? []).map((tool) => tool.name)
  // Declared here, not with the palette below: applyStrings() reaches syncSkillMirror() before that code runs.
  let developerTools = options.initialSettings?.developerTools ?? false
  const mirrorEl = root.querySelector<HTMLDivElement>('.ai-textarea-mirror')!
  textarea.addEventListener('scroll', () => { mirrorEl.scrollTop = textarea.scrollTop })
  const sendBtn = root.querySelector<HTMLButtonElement>('.ai-send-btn')!
  const stopBtn = root.querySelector<HTMLButtonElement>('.ai-stop-btn')!
  const newChatBtn = root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!
  const settingsBtn = root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!
  const chatBtn = root.querySelector<HTMLButtonElement>('[data-t-title="conversation"]')!
  const marketBtn = root.querySelector<HTMLButtonElement>('[data-t-title="marketplace"]')
  const marketView = options.marketplace?.(root.querySelector<HTMLDivElement>('#marketView')!)
  // Closing it only hides the reminder: the next New chat still loads the changed skills (the host checks the folders).
  const skillsBanner = root.querySelector<HTMLDivElement>('#skillsBanner')!
  skillsBanner.querySelector('.ai-banner-x')!.addEventListener('click', () => { skillsBanner.hidden = true })
  const modeBtn = root.querySelector<HTMLButtonElement>('.ai-mode-btn')!
  const modeMenu = root.querySelector<HTMLDivElement>('#modeMenu')!
  const modeBtnLabel = root.querySelector<HTMLSpanElement>('#modeBtnLabel')!
  const scopeHintLabel = root.querySelector<HTMLSpanElement>('#scopeHintLabel')!
  const scopeHintX = root.querySelector<HTMLButtonElement>('#scopeHintX')!

  const dockEl = root.querySelector<HTMLDivElement>('.ai-dock')!

  // PP-6: provider + model controls. Two model elements share one slot in the
  // layout - only one carries data-field="model" at a time (toggled in
  // applyProviderUI), so a plain `[data-field="model"]` read/write (used by
  // Save and by the initial-settings prefill) always finds exactly the
  // active one, regardless of whether the current provider needs a select
  // (has models) or a free-text input (Custom).
  const providerSelect = root.querySelector<HTMLSelectElement>('.ai-settings-provider')!
  const baseUrlField = root.querySelector<HTMLDivElement>('.ai-field-baseurl')!
  const modelSelect = root.querySelector<HTMLSelectElement>('.ai-settings-model-select')!
  const modelInput = root.querySelector<HTMLInputElement>('.ai-settings-model-input')!
  const apiKeyInput = root.querySelector<HTMLInputElement>('[data-field="apiKey"]')!
  const apiKeyToggle = root.querySelector<HTMLButtonElement>('[data-secret-toggle]')!

  // The eye button next to the API key: shows or hides it. The key goes back to hidden whenever the settings are
  // saved or the settings view is opened again.
  function setApiKeyVisible(visible: boolean): void {
    apiKeyInput.type = visible ? 'text' : 'password'
    apiKeyToggle.setAttribute('aria-pressed', String(visible))
    apiKeyToggle.classList.toggle('shown', visible)
    apiKeyToggle.dataset.tTitle = visible ? 'hideApiKey' : 'showApiKey' // applyStrings keeps the label in the chosen language
    const label = t(visible ? 'hideApiKey' : 'showApiKey')
    apiKeyToggle.title = label
    apiKeyToggle.setAttribute('aria-label', label)
  }
  apiKeyToggle.addEventListener('click', () => setApiKeyVisible(apiKeyInput.type === 'password'))

  providerSelect.innerHTML = AI_PROVIDERS.map((p) => `<option value="${p.id}">${escapeHtml(p.label)}</option>`).join('')

  // Remembered per-provider values, so switching providers and back restores
  // that provider's own key/model rather than showing blank fields - seeded
  // from initialSettings.providers, falling back to each provider's default
  // model and an empty key for one never configured before.
  const rememberedProviders = new Map<string, { apiKey: string; model: string; baseUrl?: string; viewImages?: boolean }>()
  for (const p of AI_PROVIDERS) {
    const saved = options.initialSettings?.providers?.[p.id]
    rememberedProviders.set(p.id, saved ?? { apiKey: '', model: '', baseUrl: p.needsBaseUrl ? '' : undefined })
  }

  const baseUrlInput = root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!
  const modelRefreshBtn = root.querySelector<HTMLButtonElement>('.ai-model-refresh')!
  const modelStatusEl = root.querySelector<HTMLDivElement>('.ai-model-status')!
  // The model the form holds, kept while the control is rebuilt (loading, loaded, failed) so Save never drops it.
  let chosenModel = ''
  const managed = options.initialSettings?.managed === true
  let modelRequest = 0 // a later request makes an earlier answer stale
  type ModelView = { kind: 'idle' | 'needs' | 'loading' } | { kind: 'ready' | 'typing'; list: string[] } | { kind: 'failed'; why: string }
  let lastModelView: ModelView = { kind: 'idle' }
  // t() reads tables that are built further down, so the first model view is drawn there, once they exist.
  let stringsReady = false
  const OTHER_MODEL = '__other__' // the dropdown's last entry: the user types a name the list does not have

  function modelInputsReady(): boolean {
    if (managed) return true // the host fills in the url and key
    const meta = AI_PROVIDERS.find((p) => p.id === providerSelect.value) ?? AI_PROVIDERS[0]!
    return (meta.needsBaseUrl ? baseUrlInput.value : apiKeyInput.value).trim() !== ''
  }

  // Two controls share the model slot; only the shown one carries data-field="model" (see the note above).
  function useModelSelect(select: boolean): void {
    modelSelect.hidden = !select
    modelInput.hidden = select
    const on = select ? modelSelect : modelInput
    const off = select ? modelInput : modelSelect
    on.setAttribute('data-field', 'model')
    off.removeAttribute('data-field')
  }

  function showModel(view: ModelView): void {
    lastModelView = view
    const needsUrl = (AI_PROVIDERS.find((p) => p.id === providerSelect.value) ?? AI_PROVIDERS[0]!).needsBaseUrl === true
    modelStatusEl.className = 'ai-model-status'
    modelStatusEl.textContent = ''
    if (!options.onListModels) {
      // A host with no model list: the plain text box, as for any endpoint that cannot list.
      useModelSelect(false)
      modelInput.value = chosenModel
      modelRefreshBtn.hidden = true
      return
    }
    modelRefreshBtn.hidden = false
    modelRefreshBtn.disabled = view.kind === 'needs' || view.kind === 'loading'
    // Managed: only listed names, never a typed one (the host would reject one outside the policy's list).
    if (view.kind === 'failed' && !managed) {
      useModelSelect(false)
      modelInput.value = chosenModel
      modelStatusEl.classList.add('error')
      modelStatusEl.textContent = t('modelFailed').replace('{why}', view.why)
      return
    }
    if (view.kind === 'typing') {
      // The user chose to type a name although a list is loaded; the link goes back to the list.
      useModelSelect(false)
      modelInput.value = chosenModel
      const back = document.createElement('button')
      back.type = 'button'
      back.className = 'ai-link'
      back.textContent = t('modelPickFromList')
      back.addEventListener('click', () => showModel({ kind: 'ready', list: view.list }))
      modelStatusEl.replaceChildren(back)
      return
    }
    useModelSelect(true)
    modelSelect.disabled = view.kind !== 'ready'
    const names = view.kind === 'ready' ? view.list.slice() : []
    // A model already saved (or set by policy.json's aiDefaults) stays selectable even when the list lacks it.
    if (chosenModel && !names.includes(chosenModel)) names.push(chosenModel)
    const placeholder = view.kind === 'needs' ? t(needsUrl ? 'modelNeedUrl' : 'modelNeedKey') : view.kind === 'loading' ? t('modelLoading') : t('modelChoose')
    modelSelect.innerHTML = '<option value="">' + escapeHtml(placeholder) + '</option>' + names.map((m) => '<option value="' + escapeHtml(m) + '">' + escapeHtml(m) + '</option>').join('') + (view.kind === 'ready' && !managed ? '<option value="' + OTHER_MODEL + '">' + escapeHtml(t('modelOther')) + '</option>' : '')
    modelSelect.value = chosenModel
    if (view.kind === 'failed') {
      modelStatusEl.classList.add('error')
      modelStatusEl.textContent = t('modelFailed').replace('{why}', view.why)
    } else if (view.kind === 'needs') modelStatusEl.textContent = t(needsUrl ? 'modelStatusNeedUrl' : 'modelStatusNeedKey')
    else if (view.kind === 'loading') modelStatusEl.textContent = t('modelLoading')
    else if (view.kind === 'ready') modelStatusEl.textContent = t('modelLoaded').replace('{n}', String(view.list.length))
  }

  async function loadModels(refresh: boolean): Promise<void> {
    const request = ++modelRequest
    if (!options.onListModels) return
    if (!modelInputsReady()) { showModel({ kind: 'needs' }); return }
    showModel({ kind: 'loading' })
    try {
      const list = await options.onListModels(
        {
          provider: providerSelect.value as AiProviderId,
          baseUrl: baseUrlInput.value,
          apiKey: apiKeyInput.value,
          skipTlsVerify: root.querySelector<HTMLInputElement>('[data-field="skipTlsVerify"]')!.checked,
        },
        refresh,
      )
      if (request === modelRequest) showModel({ kind: 'ready', list })
    } catch (e) {
      if (request === modelRequest) showModel({ kind: 'failed', why: e instanceof Error ? e.message : String(e) })
    }
  }

  function applyProviderUI(providerId: string, load = true): void {
    const meta = AI_PROVIDERS.find((p) => p.id === providerId) ?? AI_PROVIDERS[0]!
    const slot = rememberedProviders.get(providerId) ?? { apiKey: '', model: '', baseUrl: '' }

    providerSelect.value = meta.id
    baseUrlField.hidden = !meta.needsBaseUrl
    // Always set (not just when visible) so a hidden field never leaks a
    // stale value from a previously-selected provider into the Save payload.
    root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!.value = meta.needsBaseUrl ? (slot.baseUrl ?? '') : ''

    apiKeyInput.placeholder = meta.keyPlaceholder
    apiKeyInput.value = slot.apiKey
    root.querySelector<HTMLInputElement>('[data-field="viewImages"]')!.checked = canViewImages(meta.id, slot)

    chosenModel = slot.model
    modelRequest++ // an answer still on its way belongs to the previous provider
    const view: ModelView = modelInputsReady() ? { kind: 'idle' } : { kind: 'needs' }
    if (stringsReady) showModel(view)
    else lastModelView = view
    if (load && options.onListModels) void loadModels(false)
  }

  providerSelect.addEventListener('change', () => applyProviderUI(providerSelect.value))
  baseUrlInput.addEventListener('change', () => { if (options.onListModels) void loadModels(false) })
  apiKeyInput.addEventListener('change', () => { if (options.onListModels) void loadModels(false) })
  modelRefreshBtn.addEventListener('click', () => { void loadModels(true) })
  modelSelect.addEventListener('change', () => {
    if (modelSelect.value === OTHER_MODEL && lastModelView.kind === 'ready') {
      showModel({ kind: 'typing', list: lastModelView.list })
      modelInput.focus()
    } else chosenModel = modelSelect.value
  })
  modelInput.addEventListener('input', () => { chosenModel = modelInput.value })

  // 'custom' matches this repo's actual default provider (settings.ts), and
  // is also the only sane fallback for the pre-PP-6 flat-settings shape a
  // caller might still pass with no `provider` field at all - that old shape
  // was always a single OpenAI-compatible endpoint, i.e. today's Custom slot.
  const DEFAULT_PROVIDER = 'custom'

  if (options.initialSettings) {
    const init = options.initialSettings
    const providerId = init.provider ?? DEFAULT_PROVIDER
    if (init.apiKey || init.model || init.baseUrl) {
      rememberedProviders.set(providerId, { apiKey: init.apiKey ?? '', model: init.model ?? '', baseUrl: init.baseUrl, viewImages: rememberedProviders.get(providerId)?.viewImages })
    }
    applyProviderUI(providerId, false)
    if (init.skipTlsVerify) root.querySelector<HTMLInputElement>('[data-field="skipTlsVerify"]')!.checked = true
  } else {
    applyProviderUI(DEFAULT_PROVIDER, false)
  }


  let currentLang: Lang = 'en'
  let lastSelection: { hasSelection: boolean; preview?: string; extent?: SelectionExtent } | null = null
  let selectionDismissed = false
  const WHOLE_SCOPE_KEYS: Record<string, string> = { doc: 'scopeWholeDoc', sheet: 'scopeWholeSheet', deck: 'scopeWholeDeck', mailbox: 'scopeWholeMailbox' }
  const wholeScopeKey = WHOLE_SCOPE_KEYS[options.scopeUnit ?? 'doc']!

  chatEl.innerHTML = emptyStateHtml(options, currentLang)
  chipDockEl.innerHTML = chipDockHtml(options, currentLang)

  // Permanent trailing element, present for every conversation (not just a
  // reopened one) - see updateEndBufferActive()/appendToChat() below. Created
  // once here and only ever moved (never recreated), so its 'active' state
  // (and the CSS transition riding on it) survives every chatEl.innerHTML
  // rewrite below (resetToEmpty, the language-switch empty-state refresh).
  const endBufferEl = document.createElement('div')
  endBufferEl.className = 'ai-chat-end-buffer'
  chatEl.appendChild(endBufferEl)

  // Built once at mount from options.modeOverrides (modeCommentOnly/
  // modeCommentOnlyDesc/etc. keys, same shape as STRINGS) - t() checks this
  // before the shared STRINGS table, so an app's per-mode relabeling (e.g.
  // Outlook's commentOnly -> "Draft only") applies without touching the
  // strings every other app reads.
  const modeOverrideStrings: Partial<Record<string, Record<Lang, string>>> = {}
  if (options.modeOverrides) {
    for (const mode of Object.keys(options.modeOverrides) as EditingMode[]) {
      const ov = options.modeOverrides[mode]
      if (!ov) continue
      modeOverrideStrings[modeStringKey(mode)] = ov.label
      modeOverrideStrings[modeStringKey(mode) + 'Desc'] = ov.description
    }
  }

  function t(key: string): string {
    return modeOverrideStrings[key]?.[currentLang] ?? STRINGS[key]?.[currentLang] ?? key
  }
  stringsReady = true
  showModel(lastModelView)

  function applyStrings(): void {
    root.querySelectorAll<HTMLElement>('[data-t]').forEach((el) => {
      el.textContent = t(el.dataset.t!)
      if (el.dataset.bang !== undefined) {
        const [before = '', ...rest] = el.textContent.split('!')
        const bang = document.createElement('b')
        bang.className = 'ai-bang'
        bang.textContent = '!'
        el.replaceChildren(before, bang, rest.join('!'))
      }
    })
    root.querySelectorAll<HTMLElement>('[data-t-title]').forEach((el) => {
      const s = t(el.dataset.tTitle!)
      el.title = s
      el.setAttribute('aria-label', s)
    })
    root.querySelectorAll<HTMLTextAreaElement>('[data-t-placeholder]').forEach((el) => {
      el.placeholder = t(el.dataset.tPlaceholder!)
    })
    updateTextareaDir()
    if (stringsReady) showModel(lastModelView) // the model control's own words follow the language too
  }

  // dir="auto" only inspects the textarea's own value, never its placeholder
  // (spec behavior) - so an empty Hebrew-UI box still showed the placeholder
  // LTR. Pin dir to the current language while empty, and hand back to
  // "auto" (real bidi detection) as soon as there's typed content to judge.
  function updateTextareaDir(): void {
    textarea.dir = textarea.value ? 'auto' : currentLang === 'he' ? 'rtl' : 'ltr'
    syncSkillMirror()
  }

  function coloured(cls: string, text: string): HTMLSpanElement {
    const span = document.createElement('span')
    span.className = cls
    span.textContent = text
    return span
  }

  // The coloured spans of a message: every "/name" of a known skill (teal) and, when direct calls are on, the "!tool" of
  // a direct call (magenta). The transcript always colours both, since a sent call stays in the history.
  function colourNodes(text: string, withDirect: boolean, tail = ''): Node[] {
    const marks = findSkillMentions(text, allSkills.map((s) => s.name)).map((m) => ({ start: m.start, end: m.end, cls: 'skill-tok' }))
    const direct = withDirect ? findDirectToken(text, toolNames) : null
    if (direct) marks.unshift({ ...direct, cls: 'direct-tok' })
    const nodes: Node[] = []
    let at = 0
    for (const m of marks) {
      nodes.push(document.createTextNode(text.slice(at, m.start)), coloured(m.cls, text.slice(m.start, m.end)))
      at = m.end
    }
    nodes.push(document.createTextNode(text.slice(at) + tail))
    return nodes.length > 1 ? nodes : []
  }

  // A textarea cannot colour part of its text, so while a skill or direct-call token is there the mirror behind it draws
  // the whole text and the textarea's own text is made transparent (.has-skill). With no token the mirror is hidden and
  // the textarea is untouched.
  function syncSkillMirror(): void {
    // The trailing zero-width space keeps a final newline from collapsing, so the mirror wraps like the textarea.
    const nodes = colourNodes(textarea.value, developerTools, '​')
    mirrorEl.hidden = nodes.length === 0
    textarea.classList.toggle('has-skill', nodes.length > 0)
    if (nodes.length === 0) return
    mirrorEl.replaceChildren(...nodes)
    mirrorEl.dir = textarea.dir
    mirrorEl.scrollTop = textarea.scrollTop
  }

  // FT-2 Task 5: renders an Excel/PowerPoint extent - the localized words
  // live here (not in the shell), so a language switch relocalizes the pill
  // for free via refreshScopeHint() below, same as everything else.
  function buildExtentLabel(extent: SelectionExtent): string {
    switch (extent.kind) {
      case 'cell':
        return extent.address
      case 'range':
        return `${extent.address} · ${extent.rows}×${extent.cols}`
      case 'wholeColumn':
        return extent.dataRows === null
          ? `${t('scopeColumn')} ${extent.col} · ${t('scopeEmpty')}`
          : `${t('scopeColumn')} ${extent.col} · ${extent.dataRows} ${t('scopeRowsWithData')}`
      case 'wholeColumns':
        return extent.dataRows === null
          ? `${t('scopeColumns')} ${extent.firstCol}–${extent.lastCol} · ${t('scopeEmpty')}`
          : `${t('scopeColumns')} ${extent.firstCol}–${extent.lastCol} · ${extent.dataRows}×${extent.cols} ${t('scopeWithData')}`
      case 'wholeRow':
        return `${t('scopeRow')} ${extent.row}`
      case 'multiArea':
        return `${extent.areaCount} ${t('scopeAreas')} · ${extent.cellCount} ${t('scopeCells')}`
      case 'slides':
        return `${extent.count} ${t(extent.count === 1 ? 'scopeSlide' : 'scopeSlides')}`
      case 'shapes':
        return extent.count === 1 && extent.primaryName ? extent.primaryName : `${extent.count} ${t(extent.noun === 'charts' ? 'scopeCharts' : extent.noun === 'pictures' ? 'scopePictures' : 'scopeShapes')}`
      case 'shapeText':
        return `${t('scopeTextIn')} ${extent.shapeName ?? t('scopeShape')}`
      case 'wordObject': {
        const noun = extent.objectKind === 'table' ? t('scopeTable') : extent.objectKind === 'chart' ? t('scopeChart') : t('scopeSmartArt')
        return `${noun} ${extent.objectIndex}`
      }
      case 'mailSelection':
        return extent.count === 1 ? extent.subject || t('scopeEmail') : `${extent.count} ${t('scopeEmails')}`
      case 'outlookItem':
        return extent.subject || t(extent.itemKind === 'mail' ? 'scopeThisDraft' : 'scopeThisEvent')
      case 'calendarEvent':
        return extent.subject || t('scopeSelectedEvent')
      case 'calendarView': {
        const dates = !extent.firstDate ? '' : extent.firstDate === extent.lastDate ? extent.firstDate : `${extent.firstDate} – ${extent.lastDate}`
        const cals = extent.calendars.length > 1 ? `${extent.calendars.length} ${t('scopeCalendars')}` : extent.calendars[0] ?? ''
        return [t('scopeCalendar'), dates, cals].filter(Boolean).join(' · ')
      }
      default:
        return ''
    }
  }

  function refreshScopeHint(): void {
    const shown = !!lastSelection && lastSelection.hasSelection && !selectionDismissed
    // The pill of an Outlook draft or event window ("This draft", the subject) is the item the pane belongs to, not a
    // selection: nothing there changes, so nothing would bring the context back after an "x".
    scopeHintX.hidden = !shown || lastSelection?.extent?.kind === 'outlookItem'
    if (shown && lastSelection) {
      if (lastSelection.extent) {
        scopeHintLabel.textContent = buildExtentLabel(lastSelection.extent)
      } else {
        scopeHintLabel.textContent = t('scopeSelectionPrefix') + (lastSelection.preview ?? '') + '..."'
      }
    } else {
      scopeHintLabel.textContent = t(wholeScopeKey)
    }
  }

  scopeHintX.addEventListener('click', () => {
    selectionDismissed = true
    refreshScopeHint()
    options.onDismissSelection?.()
  })

  function refreshModeLabel(): void {
    const selected = root.querySelector<HTMLElement>('.ai-mode-menu-item.selected')
    if (selected) modeBtnLabel.textContent = selected.querySelector('span')!.textContent
  }

  // Takes the already-resolved binary value only, exactly like applyTheme -
  // resolving a 'default' preference against Office's real UI language is
  // the host's (bootstrap.ts's) job, not this component's. Does NOT touch
  // #langToggle's active state (that reflects the 3-way pendingLang
  // preference, set independently below/on click - same split as theme's
  // applyTheme/#themeToggle).
  function setLang(l: Lang): void {
    // Flipping `dir` forces a full bidi/layout reflow of the whole subtree,
    // which resets .ai-chat's scroll position in some browsers (observed in
    // WebView2) even though nothing about the conversation itself moved -
    // measured as distance from the bottom so it's unaffected by any of the
    // content-height changes below (the divider's text, the empty state).
    const chatScrollFromBottom = chatEl.scrollHeight - chatEl.scrollTop
    dockEl.setAttribute('lang', l)
    dockEl.setAttribute('dir', l === 'he' ? 'rtl' : 'ltr')
    currentLang = l
    applyStrings()
    marketView?.setLang(l)
    refreshScopeHint()
    refreshModeLabel()
    // FT-1 Task 6 Step 6: tool labels/descriptions come from config, not
    // STRINGS, so applyStrings() alone cannot relocalize them - re-render.
    renderToolsList()
    renderPalette()
    showModelButton()
    refreshSummaries()
    const existingEmpty = chatEl.querySelector('.ai-chat-empty')
    if (existingEmpty) {
      existingEmpty.remove()
      chatEl.insertAdjacentHTML('beforeend', emptyStateHtml(options, currentLang))
      // insertAdjacentHTML always lands after endBufferEl (the true last
      // child) - re-append to move it (not clone it - it's already in the
      // DOM) back to the end.
      chatEl.appendChild(endBufferEl)
    }
    // Relocalize the chip dock's chips too - it's not removed/rebuilt by
    // anything else across a language switch (unlike .ai-chat-empty above,
    // it persists for the rest of a reopened conversation's session), so it
    // must be refreshed here even while hidden (a fresh, never-reopened chat).
    chipDockEl.innerHTML = chipDockHtml(options, currentLang)
    // The "Earlier conversation" divider's text is plain textContent set
    // once in showHistoric() (no data-t, so applyStrings() never touches
    // it) - without this it stays in whatever language it was reopened in
    // until the whole panel remounts.
    const historySep = chatEl.querySelector('.ai-history-sep')
    if (historySep) historySep.textContent = t('historySep')
    chatEl.scrollTop = chatEl.scrollHeight - chatScrollFromBottom
  }

  // Scoped to .ai-dock, never document.documentElement - same rule as
  // setLang's dir/lang attributes above. Light = absence of the attribute,
  // matching how chat-ui.css is authored (only a [data-theme='dark']
  // override block exists). Takes the already-resolved binary value only -
  // resolving a 'default' preference against Office's real theme is the
  // host's (bootstrap.ts's) job, not this component's.
  function applyTheme(theme: 'light' | 'dark'): void {
    if (theme === 'dark') dockEl.setAttribute('data-theme', 'dark')
    else dockEl.removeAttribute('data-theme')
  }

  applyStrings()

  let assistantBubble: HTMLDivElement | null = null
  let pendingLang: LangPref = options.initialSettings?.lang || 'default'
  let pendingTheme: 'light' | 'dark' | 'default' = options.initialSettings?.theme || 'default'
  let pendingReasoningEffort: ReasoningEffort = options.initialSettings?.reasoningEffort || 'default'
  showChoices()
  // Save-gated, exactly like the language toggle above: a click only updates
  // the pending value and its own .active class - no visual effect, no
  // callback, until the settings view's Save button is clicked (below).
  root.querySelectorAll<HTMLButtonElement>('#themeToggle button').forEach((btn) => {
    btn.addEventListener('click', () => {
      pendingTheme = btn.dataset.themeChoice as 'light' | 'dark' | 'default'
      root.querySelectorAll('#themeToggle button').forEach((b) => b.classList.toggle('active', b === btn))
      markDirty()
    })
  })

  root.querySelectorAll<HTMLButtonElement>('#reasoningToggle button').forEach((btn) => {
    btn.addEventListener('click', () => {
      pendingReasoningEffort = btn.dataset.reasoningChoice as ReasoningEffort
      root.querySelectorAll('#reasoningToggle button').forEach((b) => b.classList.toggle('active', b === btn))
      markDirty()
    })
  })

  // "Thinking..." indicator: a shimmer label + pulsing dots. Shown whenever the
  // run is busy and no assistant text is currently streaming - so it stays up
  // through the send -> first-output gap, alongside a running tool (its
  // hourglass pulses too), and in every model-reasoning gap between tools. It
  // only hides while assistant text is actively streaming (the blinking caret
  // is the cue then).
  let thinkingBusy = false
  let thinkingEl: HTMLDivElement | null = null

  function refreshThinking(): void {
    const show = thinkingBusy && !assistantBubble
    if (show) {
      if (!thinkingEl) {
        thinkingEl = document.createElement('div')
        thinkingEl.className = 'ai-thinking'
        thinkingEl.innerHTML =
          `<span class="ai-typing-label" data-t="thinking">${escapeHtml(t('thinking'))}</span>` +
          `<span class="ai-typing-dots"><span></span><span></span><span></span></span>`
      }
      appendToChat(thinkingEl) // re-append keeps it right before any spacer
      scrollToBottom()
    } else if (thinkingEl) {
      thinkingEl.remove()
    }
  }

  // One-way latch: once scrolling is needed, permanently reserve endBufferEl's
  // height so a reply doesn't visibly "jump" the transcript (see `chat-ui.ts.md`).
  // Measures BEFORE the potential activation below, while the buffer is still
  // height:0, so its own box never counts as overflow.
  function updateEndBufferActive(): void {
    if (endBufferEl.classList.contains('active')) return
    if (chatEl.scrollHeight > chatEl.clientHeight) endBufferEl.classList.add('active')
  }

  function scrollToBottom(): void {
    updateEndBufferActive()
    chatEl.scrollTop = chatEl.scrollHeight
  }

  // Every message/notice/thinking-indicator element renders through this
  // instead of a bare chatEl.appendChild, so endBufferEl - created once at
  // mount, never recreated - stays the LAST child of .ai-chat no matter what
  // gets added.
  function appendToChat(el: HTMLElement): void {
    chatEl.insertBefore(el, endBufferEl)
  }

  // Up/Down-arrow recall of previously sent messages, shell-style. Seeded from
  // any prior-conversation user turns replayed via showHistoric, then appended
  // to on every send. `historyNav` is null while the live draft is being
  // edited; the first ArrowUp stashes that draft so an ArrowDown past the
  // newest entry restores exactly what was being typed. Cleared by New chat.
  const sentHistory: string[] = []
  let historyNav: number | null = null
  let historyDraft = ''

  function pushSentHistory(text: string): void {
    if (sentHistory[sentHistory.length - 1] !== text) sentHistory.push(text)
    historyNav = null
    historyDraft = ''
  }

  // See measureCaretLineTop/caretLineMeasurement above: comparing the
  // caret's own visual-line offset against position 0's (or the text's
  // end's) correctly accounts for soft word-wrap, not just hard '\n' -
  // that's the fix for "ArrowUp recalls history from the middle of a
  // wrapped, single-line draft" instead of first moving the caret up.
  function caretCollapsedAtFirstLine(): boolean {
    return textarea.selectionStart === textarea.selectionEnd &&
      caretLineMeasurement.measure(textarea, textarea.selectionStart) === caretLineMeasurement.measure(textarea, 0)
  }
  function caretCollapsedAtLastLine(): boolean {
    return textarea.selectionStart === textarea.selectionEnd &&
      caretLineMeasurement.measure(textarea, textarea.selectionEnd) === caretLineMeasurement.measure(textarea, textarea.value.length)
  }
  function applyRecalledValue(v: string): void {
    textarea.value = v
    updateTextareaDir()
    textarea.setSelectionRange(v.length, v.length)
    textarea.scrollTop = textarea.scrollHeight
  }
  // Returns true when the key was consumed (so the caller preventDefaults).
  function recallPrevHistory(): boolean {
    if (sentHistory.length === 0) return false
    if (historyNav === null) {
      historyDraft = textarea.value
      historyNav = sentHistory.length - 1
    } else if (historyNav > 0) {
      historyNav--
    } else {
      return true // already at the oldest entry - swallow, don't move the caret
    }
    applyRecalledValue(sentHistory[historyNav]!)
    return true
  }
  function recallNextHistory(): boolean {
    if (historyNav === null) return false
    if (historyNav < sentHistory.length - 1) {
      historyNav++
      applyRecalledValue(sentHistory[historyNav]!)
    } else {
      historyNav = null
      applyRecalledValue(historyDraft)
    }
    return true
  }

  // ---- "!" direct-call palette (Developer tools) ----
  // Pure rules live in tool-palette.ts; this is the popup and the keyboard.
  const paletteEl = root.querySelector<HTMLDivElement>('#palette')!
  root.querySelector<HTMLButtonElement>('#openMemoryFolder')?.addEventListener('click', () => options.memory?.openFolder())
  const developerToolsBox = root.querySelector<HTMLInputElement>('[data-field="developerTools"]')!
  developerToolsBox.checked = developerTools
  let paletteSel = 0
  let skillToken: SkillToken | null = null
  let paletteDismissed = false
  let paletteShowErrors = false

  function toolIsLocked(name: string): boolean {
    return !availableToolNames.includes(name)
  }

  // The "/" skill list needs no Developer tools: it only fills the box, and the message is sent as usual.
  function paletteNow(): PaletteState {
    if (paletteDismissed) return { kind: 'off' }
    const token = allSkills.length > 0 ? skillTokenAt(textarea.value, textarea.selectionStart) : null
    // At the start "/zzz" says nothing matches; in the middle of a sentence a "/" that matches no skill is just text.
    if (token && (token.start === 0 || filterSkills(allSkills, token.query).length > 0)) {
      skillToken = token
      return { kind: 'skills', query: token.query }
    }
    return developerTools ? paletteState(textarea.value) : { kind: 'off' }
  }

  function paletteHeader(right: string, title = t('paletteTitle')): string {
    return `<div class="ai-palette-head"><b>${escapeHtml(title)}</b><span>${escapeHtml(right)}</span></div>`
  }

  function paletteWarning(kind: 'warn' | 'error', title: string, body: string, suggestion?: string): string {
    const suggest = suggestion ? `<br>${escapeHtml(t('paletteDidYouMean'))} <span class="ai-palette-chip" dir="ltr">${escapeHtml(suggestion)}</span> ?` : ''
    return `<div class="ai-palette-warn ${kind}"><span class="ic">${kind === 'error' ? '✗' : '⚠'}</span><div><b>${title}</b><br>${body}${suggest}</div></div>`
  }

  function paletteMenuHtml(query: string): string {
    const list = filterTools(allTools, query)
    paletteSel = list.length === 0 ? 0 : Math.min(paletteSel, list.length - 1)
    let body = ''
    if (list.length === 0) {
      body = paletteWarning('warn', escapeHtml(t('paletteNoMatch')), escapeHtml(t('paletteNoMatchHint')))
    } else {
      let lastGroup = ''
      list.forEach((tool, i) => {
        const group = tool.minMode === 'readOnly' ? 'paletteRead' : 'paletteWrite'
        if (group !== lastGroup) body += `<div class="ai-palette-group">${escapeHtml(t(group))}</div>`
        lastGroup = group
        // The lowest mode still in the menu that offers the tool (modes are cumulative); none left, no pill.
        const pillMode = tool.minMode ? MODES.slice(MODES.indexOf(tool.minMode)).find((m) => enabledModes.includes(m)) : undefined
        const pill = pillMode ? `<span class="ai-palette-tier tier-${pillMode}">${escapeHtml(t(modeStringKey(pillMode)))}</span>` : ''
        const name = `<mark>${escapeHtml(tool.name.slice(0, query.length))}</mark>${escapeHtml(tool.name.slice(query.length))}`
        body += `<div class="ai-palette-row${i === paletteSel ? ' sel' : ''}${toolIsLocked(tool.name) ? ' locked' : ''}" data-tool="${escapeHtml(tool.name)}">` +
          `<div class="nm" dir="ltr">${name}</div>${pill}<div class="ds">${escapeHtml(toolLabel(tool))} · ${escapeHtml(tool.description[currentLang])}</div></div>`
      })
    }
    const foot = `<div class="ai-palette-foot"><span><kbd>↑</kbd><kbd>↓</kbd> ${escapeHtml(t('paletteNavigate'))}</span><span><kbd>Tab</kbd> ${escapeHtml(t('paletteComplete'))}</span><span><kbd>Esc</kbd> ${escapeHtml(t('paletteClose'))}</span></div>`
    return paletteHeader(`${list.length} ${t('paletteOf')} ${allTools.length}`) + `<div class="ai-palette-list">${body}</div>` + foot
  }

  function skillMenuHtml(query: string): string {
    const list = filterSkills(allSkills, query)
    paletteSel = list.length === 0 ? 0 : Math.min(paletteSel, list.length - 1)
    const body = list.length === 0
      ? paletteWarning('warn', escapeHtml(t('skillNoMatch')), escapeHtml(t('skillNoMatchHint')))
      : list.map((skill, i) => {
          const name = `/<mark>${escapeHtml(skill.name.slice(0, query.length))}</mark>${escapeHtml(skill.name.slice(query.length))}`
          const hint = skill.argumentHint ? ` <span class="hint">${escapeHtml(skill.argumentHint)}</span>` : ''
          return `<div class="ai-palette-row${i === paletteSel ? ' sel' : ''}" data-skill="${escapeHtml(skill.name)}">` +
            `<div class="nm" dir="ltr">${name}${hint}</div><div class="ds">${escapeHtml(skill.description)}</div></div>`
        }).join('')
    const foot = `<div class="ai-palette-foot"><span><kbd>↑</kbd><kbd>↓</kbd> ${escapeHtml(t('paletteNavigate'))}</span><span><kbd>Tab</kbd> ${escapeHtml(t('paletteComplete'))}</span><span><kbd>Esc</kbd> ${escapeHtml(t('paletteClose'))}</span></div>`
    return paletteHeader(`${list.length} ${t('paletteOf')} ${allSkills.length}`, t('skillPaletteTitle')) + `<div class="ai-palette-list">${body}</div>` + foot
  }

  // What is wrong with the typed call, if anything - shared by the popup (to show it) and by Enter (to refuse).
  function directProblem(st: Extract<PaletteState, { kind: 'signature' }>): string | null {
    const tool = allTools.find((x) => x.name === st.name)
    if (!tool) return paletteWarning('warn', `${escapeHtml(t('paletteUnknown'))}: <code>${escapeHtml(st.name)}</code>`, escapeHtml(t('paletteUnknownHint')), suggestTool(allTools, st.name) ?? undefined)
    if (toolIsLocked(tool.name)) return paletteWarning('warn', escapeHtml(t('paletteBlocked')), escapeHtml(t('paletteBlockedHint')))
    // Missing keys and bad JSON only matter once the user tries to run it; while typing they would hide the signature.
    if (!paletteShowErrors) return null
    const parsed = parseDirectCall(textarea.value)
    if (!parsed.ok) return paletteWarning('error', escapeHtml(t('paletteBadArgs')), escapeHtml(parsed.error))
    const errors = validateArgs(tool.inputSchema, parsed.args)
    return errors.length ? paletteWarning('error', escapeHtml(t('paletteBadArgs')), errors.map(escapeHtml).join('<br>')) : null
  }

  function paletteSignatureHtml(st: Extract<PaletteState, { kind: 'signature' }>): string {
    const tool = allTools.find((x) => x.name === st.name)!
    const caret = Math.max(0, textarea.selectionStart - (1 + st.name.length + 1))
    const scan = scanArgs(st.argsText, caret)
    const params = schemaParams(tool.inputSchema)
    // The row the caret is on: the key whose value is being typed, or the keys matching a name being typed.
    const isCurrent = (name: string): boolean =>
      scan.at === 'value' ? name === scan.key : scan.at === 'key' && scan.partial !== '' && name.startsWith(scan.partial)
    const lines = params.map((p) => {
      const values = p.enumValues ? ` <span class="en">${escapeHtml(p.enumValues.slice(0, 4).map((v) => `"${v}"`).join(' | '))}${p.enumValues.length > 4 ? ' | …' : ''}</span>` : ''
      return `<div class="p${p.required ? '' : ' opt'}${isCurrent(p.name) ? ' cur' : ''}">${escapeHtml(p.name)}${p.required ? '' : '?'}<span class="ty">: ${escapeHtml(p.type)}</span>${values}</div>`
    }).join('')
    const known = params.map((p) => p.name)
    const unknown = params.length === 0 ? [] : [...new Set(scanArgs(st.argsText).keys)].filter((k) => !known.includes(k))
    const unknownLines = unknown.map((k) => {
      const hint = closestName(known, k)
      return `<div class="p unk">${escapeHtml(k)}<span class="ty">: ${escapeHtml(t('paletteUnknownKey'))}${hint ? ` - ${escapeHtml(t('paletteDidYouMean'))} ${escapeHtml(hint)}?` : ''}</span></div>`
    }).join('')
    const current = params.filter((p) => isCurrent(p.name))
    const detail = current.length === 1 ? current[0]!.description : undefined
    const foot = `<div class="ai-palette-foot"><span><kbd>Enter</kbd> ${escapeHtml(t('paletteRunKey'))}</span><span><kbd>Esc</kbd> ${escapeHtml(t('paletteClose'))}</span></div>`
    return paletteHeader(toolLabel(tool)) +
      `<div class="ai-palette-sig" dir="ltr"><div class="fn"><span class="name">${escapeHtml(tool.name)}</span>({</div><div class="params">${lines || `<div class="p opt">${escapeHtml(t('paletteNoParams'))}</div>`}${unknownLines}</div><div class="fn">})</div>` +
      (detail ? `<div class="detail">${escapeHtml(detail)}</div>` : '') + `</div>` + foot
  }

  function renderPalette(): void {
    const st = paletteNow()
    paletteEl.dataset.kind = st.kind
    if (st.kind === 'off') {
      paletteEl.hidden = true
      paletteEl.innerHTML = ''
      return
    }
    paletteEl.hidden = false
    if (st.kind === 'menu') {
      paletteEl.innerHTML = paletteMenuHtml(st.query)
      return
    }
    if (st.kind === 'skills') {
      paletteEl.innerHTML = skillMenuHtml(st.query)
      return
    }
    const problem = directProblem(st)
    paletteEl.innerHTML = problem ? paletteHeader(st.name) + problem : paletteSignatureHtml(st)
  }

  function completePaletteTool(name: string): void {
    textarea.value = `!${name}({})`
    textarea.setSelectionRange(textarea.value.length - 2, textarea.value.length - 2)
    paletteSel = 0
    paletteShowErrors = false
    updateTextareaDir()
    renderPalette()
    textarea.focus()
  }

  function completeSkill(name: string): void {
    const v = textarea.value
    const at = skillToken ?? { start: 0, end: v.length }
    textarea.value = v.slice(0, at.start) + '/' + name + (/\s/.test(v[at.end] ?? '') ? '' : ' ') + v.slice(at.end)
    const caret = at.start + name.length + 2
    textarea.setSelectionRange(caret, caret)
    paletteSel = 0
    updateTextareaDir()
    renderPalette()
    textarea.focus()
  }

  // Returns true when the text was a direct call that has been handled (run, or refused with the reason shown).
  function trySendDirect(text: string): boolean {
    const st = developerTools ? paletteState(text) : ({ kind: 'off' } as const)
    if (st.kind !== 'signature') return false
    paletteShowErrors = true
    paletteDismissed = false
    if (directProblem(st) !== null) {
      renderPalette()
      return true
    }
    const parsed = parseDirectCall(text)
    if (!parsed.ok || !options.onDirectCall?.(parsed.name, parsed.args, text)) return true
    textarea.value = ''
    saveDraft()
    updateTextareaDir()
    pushSentHistory(text)
    chipDockEl.hidden = true
    paletteShowErrors = false
    renderPalette()
    return true
  }

  paletteEl.addEventListener('mousedown', (e) => {
    const row = (e.target as HTMLElement).closest<HTMLElement>('.ai-palette-row')
    if (!row) return
    e.preventDefault() // keep the caret in the message box
    if (row.dataset.skill) completeSkill(row.dataset.skill)
    else completePaletteTool(row.dataset.tool!)
  })

  function doSend(): void {
    const text = textarea.value.trim()
    if (!text) return
    // The raw box text, so a leading space means an ordinary message, as it does for the palette.
    if (trySendDirect(textarea.value.trimEnd())) return
    textarea.value = ''
    saveDraft()
    updateTextareaDir()
    pushSentHistory(text)
    // Continuing a reopened conversation with a real message means the user
    // has moved on from "pick a starter or start over" - same reasoning as
    // renderMessage() dropping .ai-chat-empty on a live chat's first message.
    chipDockEl.hidden = true
    // Setting .value fires no input event, so close the palette by hand.
    paletteDismissed = false
    renderPalette()
    options.onSend(text)
  }

  // The unsent message survives a page reload (the pane reloads itself after a skill is installed): sessionStorage
  // lives as long as this pane's WebView, not across Office restarts.
  const DRAFT_KEY = 'opendocs:draft'
  function saveDraft(): void {
    try {
      if (textarea.value) sessionStorage.setItem(DRAFT_KEY, textarea.value)
      else sessionStorage.removeItem(DRAFT_KEY)
    } catch { /* storage blocked: the draft is only a convenience */ }
  }
  try {
    const draft = sessionStorage.getItem(DRAFT_KEY)
    if (draft) { textarea.value = draft; updateTextareaDir() }
  } catch { /* as above */ }

  textarea.addEventListener('input', () => {
    saveDraft()
    updateTextareaDir()
    paletteDismissed = false
    paletteShowErrors = false
    paletteSel = 0
    renderPalette()
  })
  // The signature follows the caret between keys, so a click or arrow key re-reads it.
  textarea.addEventListener('keyup', (e) => {
    if (!['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End'].includes(e.key)) return
    renderPalette()
  })
  textarea.addEventListener('click', renderPalette)

  // Shared by both the inline empty-state starters (.ai-starter, inside
  // .ai-chat) and the chip dock's starter chips (.ai-chip, a sibling outside
  // .ai-chat) below - one fill behavior, not two parallel implementations.
  function fillFromStarterText(text: string): void {
    textarea.value = text
    updateTextareaDir()
    textarea.focus()
    textarea.setSelectionRange(textarea.value.length, textarea.value.length)
  }

  chatEl.addEventListener('click', (e) => {
    const target = (e.target as HTMLElement).closest('.ai-starter')
    if (target) fillFromStarterText(target.textContent || '')
  })
  // Chips are tabindex="0" role="button" (see starterItemsHtml) - a <div>
  // gets no native Enter/Space activation from the browser, so it has to be
  // wired up by hand for keyboard-only users to reach them at all.
  chatEl.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter' && e.key !== ' ') return
    const target = (e.target as HTMLElement).closest('.ai-starter')
    if (!target) return
    e.preventDefault()
    fillFromStarterText(target.textContent || '')
  })

  // The chip dock lives outside .ai-chat (see showHistoric()), so it needs
  // its own delegated listener - the "New conversation" chip calls the exact
  // same options.onNewChat() as newChatBtn below, and a starter chip reuses
  // fillFromStarterText, same as an inline .ai-starter click.
  function activateChipDockChip(chip: HTMLElement): void {
    if (chip.classList.contains('chip-newconvo')) {
      options.onNewChat()
      return
    }
    fillFromStarterText(chip.textContent || '')
  }
  chipDockEl.addEventListener('click', (e) => {
    const chip = (e.target as HTMLElement).closest<HTMLElement>('.ai-chip')
    if (chip) activateChipDockChip(chip)
  })
  chipDockEl.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter' && e.key !== ' ') return
    const chip = (e.target as HTMLElement).closest<HTMLElement>('.ai-chip')
    if (!chip) return
    e.preventDefault()
    activateChipDockChip(chip)
  })

  // A separate stop button next to send (not send doubling as stop), shown
  // only while busy (see `chat-ui.ts.md`).
  stopBtn.addEventListener('click', () => {
    if (!stopBtn.classList.contains('unavailable')) options.onStop?.()
  })
  // Escape stops the run, like the stop button. Not while the key already did something else (closing the "/" list),
  // while an Approve/Deny card has it (Escape denies there), or while an input method is composing.
  root.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape' || e.defaultPrevented || e.isComposing) return
    if (stopBtn.hidden || stopBtn.classList.contains('unavailable')) return
    e.preventDefault()
    options.onStop?.()
  })
  // Send stays clickable (and the textarea stays enabled, see setBusy below)
  // even while busy, so the user can queue their next message; queueing
  // itself is bootstrap.ts's job - this layer just relays the send (see
  // `chat-ui.ts.md`).
  sendBtn.addEventListener('click', doSend)
  textarea.addEventListener('keydown', (e) => {
    const palette = paletteNow()
    if (palette.kind === 'skills') {
      const list = filterSkills(allSkills, palette.query)
      if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && list.length > 0) {
        e.preventDefault()
        paletteSel = (paletteSel + (e.key === 'ArrowDown' ? 1 : -1) + list.length) % list.length
        renderPalette()
        paletteEl.querySelector('.ai-palette-row.sel')?.scrollIntoView?.({ block: 'nearest' })
        return
      }
      // Enter on a fully typed name sends it, as in Claude Code; otherwise Tab and Enter complete the selected row.
      const exact = e.key === 'Enter' && list[paletteSel]?.name === palette.query
      if (!exact && (e.key === 'Tab' || (e.key === 'Enter' && !e.shiftKey))) {
        e.preventDefault()
        if (list.length > 0) completeSkill(list[paletteSel]!.name)
        return
      }
    }
    if (palette.kind === 'menu') {
      const list = filterTools(allTools, palette.query)
      if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && list.length > 0) {
        e.preventDefault()
        paletteSel = (paletteSel + (e.key === 'ArrowDown' ? 1 : -1) + list.length) % list.length
        renderPalette()
        paletteEl.querySelector('.ai-palette-row.sel')?.scrollIntoView?.({ block: 'nearest' })
        return
      }
      if (e.key === 'Tab' || (e.key === 'Enter' && !e.shiftKey)) {
        e.preventDefault()
        if (list.length > 0) completePaletteTool(list[paletteSel]!.name)
        return
      }
    }
    if (e.key === 'Escape' && palette.kind !== 'off') {
      e.preventDefault()
      paletteDismissed = true
      renderPalette()
      return
    }
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault()
      doSend()
      return
    }
    if (e.key === 'Enter' && e.shiftKey && !e.altKey && !e.ctrlKey && !e.metaKey && !e.isComposing) {
      const r = continueList(textarea.value, textarea.selectionStart, textarea.selectionEnd)
      if (r) {
        e.preventDefault()
        // insertText keeps the browser undo stack. It can return true yet do nothing (empty text), so compare the
        // result and assign plainly (no undo, plus the input event the native path would have fired) if it differs.
        textarea.setSelectionRange(r.from, r.to)
        document.execCommand('insertText', false, r.text)
        if (textarea.value !== r.value) {
          textarea.value = r.value
          textarea.dispatchEvent(new Event('input', { bubbles: true }))
        }
        textarea.setSelectionRange(r.caret, r.caret)
        updateTextareaDir()
        return
      }
    }
    const plainKey = !e.shiftKey && !e.altKey && !e.ctrlKey && !e.metaKey
    if (e.key === 'ArrowUp' && plainKey && caretCollapsedAtFirstLine()) {
      if (recallPrevHistory()) e.preventDefault()
      return
    }
    if (e.key === 'ArrowDown' && plainKey && caretCollapsedAtLastLine()) {
      if (recallNextHistory()) e.preventDefault()
      return
    }
  })
  newChatBtn.addEventListener('click', () => options.onNewChat())

  // Note: the settings button's click handler lives further down - one handler,
  // not two rebound listeners. Don't add a second one here: it was tried once
  // and the two listeners' toggles cancelled each other out, leaving the
  // button completely unresponsive (see `chat-ui.ts.md`).
  root.querySelectorAll<HTMLButtonElement>('#langToggle button').forEach((btn) => {
    btn.addEventListener('click', () => {
      pendingLang = btn.dataset.lang as LangPref
      root.querySelectorAll('#langToggle button').forEach((b) => b.classList.toggle('active', b === btn))
      markDirty()
    })
  })
  const testBtn = root.querySelector<HTMLButtonElement>('[data-t="testConnection"]')!
  const testResultEl = root.querySelector<HTMLDivElement>('#settingsTestResult')!
  if (!options.onSettingsTest) {
    testBtn.hidden = true
  } else {
    const onSettingsTest = options.onSettingsTest
    testBtn.addEventListener('click', () => {
      const settings: SettingsSavePayload = {
        provider: providerSelect.value as AiProviderId,
        baseUrl: root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!.value,
        apiKey: root.querySelector<HTMLInputElement>('[data-field="apiKey"]')!.value,
        model: root.querySelector<HTMLInputElement>('[data-field="model"]')!.value,
        skipTlsVerify: root.querySelector<HTMLInputElement>('[data-field="skipTlsVerify"]')!.checked,
        viewImages: root.querySelector<HTMLInputElement>('[data-field="viewImages"]')!.checked,
        lang: pendingLang,
        theme: pendingTheme,
      }
      testBtn.disabled = true
      testResultEl.className = 'ai-settings-test-result'
      testResultEl.textContent = t('testTesting')
      onSettingsTest(settings)
        .then((msg) => {
          testResultEl.classList.add('success')
          testResultEl.textContent = msg || t('testSuccess')
        })
        .catch((err: unknown) => {
          testResultEl.classList.add('error')
          testResultEl.textContent = err instanceof Error ? err.message : String(err)
        })
        .finally(() => {
          testBtn.disabled = false
        })
    })
  }

  modeBtn.hidden = enabledModes.length === 0 // every mode switched off by the administrator's policy
  modeBtn.dataset.editingMode = defaultMode // colour the initial mode too; selectMode() updates it afterwards
  modeBtn.addEventListener('click', () => modeMenu.classList.toggle('open'))

  // FT-1 Task 3 Step 4: the composer's mode menu AND the settings view's scope
  // control must drive the exact same path, so the two controls cannot
  // diverge - both a menu-item click and a scope-option click call this.
  function selectMode(mode: EditingMode): void {
    if (disabledModes.has(mode)) return // grayed out by the administrator's policy
    root.querySelectorAll<HTMLElement>('.ai-mode-menu-item').forEach((el) => el.classList.toggle('selected', el.dataset.mode === mode))
    root.querySelectorAll<HTMLElement>('.ai-scope-option').forEach((el) => el.classList.toggle('selected', el.dataset.mode === mode))
    modeBtnLabel.textContent = t('mode' + mode[0]!.toUpperCase() + mode.slice(1))
    modeMenu.classList.remove('open')
    modeBtn.dataset.editingMode = mode
    options.onModeChange(mode)
  }

  root.querySelectorAll<HTMLElement>('.ai-mode-menu-item').forEach((item) => {
    item.addEventListener('click', () => selectMode(item.dataset.mode as EditingMode))
  })

  // ---- FT-1: scope control (settings view) - generated from MODES/STRINGS,
  // not re-listed, per Task 3 Step 1. ----
  const scopeControl = root.querySelector<HTMLDivElement>('#scopeControl')!
  scopeControl.innerHTML = menuModes.map((mode) => {
    const key = 'mode' + mode[0]!.toUpperCase() + mode.slice(1)
    const off = disabledModes.has(mode) ? ' disabled" aria-disabled="true" data-t-title="modeDisabledByPolicy' : ''
    return `<div class="ai-scope-option${mode === defaultMode ? ' selected' : ''}${off}" data-mode="${mode}">
      <span data-t="${key}"></span><span class="desc" data-t="${key}Desc"></span>
    </div>`
  }).join('')
  root.querySelectorAll<HTMLElement>('.ai-scope-option').forEach((el) => {
    el.addEventListener('click', () => {
      selectMode(el.dataset.mode as EditingMode)
      markDirty() // applied at once, but Discard still puts the old scope back
    })
  })

  // ---- FT-1 Task 4: tool registry model. Authoritative "which tools exist
  // with what labels" comes from options.tools (static, set at mount); "which
  // are in-scope right now" and "which are registered" are pushed in from the
  // host app (bootstrap.ts owns activeTools()/the editing-mode mapping) via
  // setToolScope - this component only renders whatever it was last told and
  // reports toggles back, it never computes scope-to-tool-name mappings itself. ----
  const toolsListEl = root.querySelector<HTMLDivElement>('#toolsList')!
  const toolsCountEl = root.querySelector<HTMLSpanElement>('#toolsCount')!
  const allTools = options.tools ?? []
  let availableToolNames: string[] = []
  let registeredToolNames: string[] = []
  // Both groups start closed; a re-render (mode change, language switch) keeps what the user opened.
  const toolGroupOpen = { available: false, outOfScope: false }

  function toolLabel(entry: { name: string; label: Record<Lang, string> }): string {
    return entry.label[currentLang] ?? entry.name
  }
  function toolDescription(entry: { description: Record<Lang, string> }): string {
    return entry.description[currentLang] ?? ''
  }

  function renderToolsList(): void {
    const availableSet = new Set(availableToolNames)
    const registeredSet = new Set(registeredToolNames)
    const available = allTools.filter((tl) => availableSet.has(tl.name))
    const outOfScope = allTools.filter((tl) => !availableSet.has(tl.name))

    function row(tl: ToolDisplayEntry, isAvailable: boolean): string {
      const checked = isAvailable && registeredSet.has(tl.name)
      const hint = isAvailable ? '' : ` title="${escapeHtml(t('toolOutOfScopeHint'))}"`
      return `<div class="ai-tool-row${isAvailable ? '' : ' out-of-scope'}" data-tool="${escapeHtml(tl.name)}"${hint}>
        <label>
          <input type="checkbox" class="ai-tool-toggle" ${checked ? 'checked' : ''} ${isAvailable ? '' : 'disabled'} />
          <div class="ai-tool-info">
            <div class="ai-tool-label">${escapeHtml(toolLabel(tl))}</div>
            <div class="ai-tool-desc">${escapeHtml(toolDescription(tl))}</div>
          </div>
        </label>
      </div>`
    }

    function group(key: keyof typeof toolGroupOpen, titleKey: string, count: string, rows: string): string {
      return `<details class="ai-tools-group" data-group="${key}"${toolGroupOpen[key] ? ' open' : ''}>
        <summary class="ai-tools-group-label"><span data-t="${titleKey}"></span> <span class="ai-tools-count">${count}</span></summary>
        ${rows}
      </details>`
    }

    const groups: string[] = []
    if (available.length > 0) {
      groups.push(group('available', 'toolsAvailable', '', available.map((tl) => row(tl, true)).join('')))
    }
    groups.push(group('outOfScope', 'toolsOutOfScope', `(${outOfScope.length})`, outOfScope.map((tl) => row(tl, false)).join('')))
    toolsListEl.innerHTML = groups.join('')
    toolsListEl.querySelectorAll<HTMLDetailsElement>('.ai-tools-group').forEach((el) => {
      el.addEventListener('toggle', () => { toolGroupOpen[el.dataset.group as keyof typeof toolGroupOpen] = el.open })
    })
    const showCounts = (registered: ReadonlySet<string>): void => {
      const active = available.filter((tl) => registered.has(tl.name)).length
      toolsCountEl.textContent = `(${active} / ${allTools.length})`
      const availableCount = toolsListEl.querySelector('[data-group="available"] .ai-tools-count')
      if (availableCount) availableCount.textContent = `(${active} / ${available.length})`
    }
    showCounts(registeredSet)
    applyStrings()
    refreshSummaries()

    toolsListEl.querySelectorAll<HTMLInputElement>('.ai-tool-toggle').forEach((cb) => {
      cb.addEventListener('change', () => {
        const name = cb.closest<HTMLElement>('.ai-tool-row')!.dataset.tool!
        const next = new Set(registeredToolNames)
        if (cb.checked) {
          next.add(name)
        } else {
          // Task 4 Step 4: never let the set go empty - the model would
          // otherwise have no tools at all and answer from thin air.
          if (next.size <= 1) {
            cb.checked = true
            return
          }
          next.delete(name)
        }
        registeredToolNames = Array.from(next)
        showCounts(next)
        markDirty()
        options.onToolRegistrationChange?.(registeredToolNames)
      })
    })
  }

  // ---- FT-1: view switching (Task 1) + doc system message (Task 8) + save
  // semantics (Task 9). ----
  const settingsView = root.querySelector<HTMLDivElement>('#settingsView')!
  const settingsViewSaveBtn = root.querySelector<HTMLButtonElement>('#settingsViewSave')!
  const settingsSavedNote = root.querySelector<HTMLDivElement>('#settingsSavedNote')!
  const docMessageInput = root.querySelector<HTMLTextAreaElement>('#docMessageInput')!
  root.querySelector<HTMLButtonElement>('#docReloadBtn')!.addEventListener('click', () => options.onReloadDocMessage?.())

  let inSettingsView = false
  let dirty = false
  // What the full view showed when it opened or was last saved; Discard puts all of it back. The edit scope
  // and the tool checkboxes apply live, so they are put back by selecting the old scope and reporting the old
  // tool list again.
  type SettingsField = HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement
  let savedChoices = { lang: pendingLang, theme: pendingTheme, reasoning: pendingReasoningEffort }
  let savedProvider = ''
  let savedChosenModel = ''
  let savedFields = new Map<SettingsField, { value: string; checked: boolean }>()
  let savedTools: string[] = []
  let savedMode = ''
  function rememberSettingsView(): void {
    savedChoices = { lang: pendingLang, theme: pendingTheme, reasoning: pendingReasoningEffort }
    savedProvider = providerSelect.value
    savedChosenModel = chosenModel
    const fields = settingsView.querySelectorAll<SettingsField>('input:not(.ai-tool-toggle), textarea, select')
    savedFields = new Map(Array.from(fields, (el) => [el, { value: el.value, checked: el instanceof HTMLInputElement && el.checked }]))
    savedTools = registeredToolNames
    savedMode = modeBtn.dataset.editingMode ?? ''
  }
  function restoreSettingsView(): void {
    pendingLang = savedChoices.lang
    pendingTheme = savedChoices.theme
    pendingReasoningEffort = savedChoices.reasoning
    showChoices()
    // The provider first: switching it rebuilds the model list and refills the boxes, which the saved values then overwrite.
    if (providerSelect.value !== savedProvider) applyProviderUI(savedProvider, false) // the view closes right after; the next open loads
    savedFields.forEach((saved, el) => {
      el.value = saved.value
      if (el instanceof HTMLInputElement) el.checked = saved.checked
    })
    chosenModel = savedChosenModel
    showModel(lastModelView)
    // The scope before the tools: changing it makes the host reset the tool list, which the saved one then replaces.
    if (savedMode && modeBtn.dataset.editingMode !== savedMode) selectMode(savedMode as EditingMode)
    if (registeredToolNames !== savedTools) {
      registeredToolNames = savedTools
      renderToolsList()
      options.onToolRegistrationChange?.(registeredToolNames)
    }
  }
  function showChoices(): void {
    root.querySelectorAll<HTMLButtonElement>('#langToggle button').forEach((b) => b.classList.toggle('active', b.dataset.lang === pendingLang))
    root.querySelectorAll<HTMLButtonElement>('#themeToggle button').forEach((b) => b.classList.toggle('active', b.dataset.themeChoice === pendingTheme))
    root.querySelectorAll<HTMLButtonElement>('#reasoningToggle button').forEach((b) => b.classList.toggle('active', b.dataset.reasoningChoice === pendingReasoningEffort))
  }
  function markDirty(): void { dirty = true }
  settingsView.addEventListener('input', markDirty)
  settingsView.addEventListener('change', markDirty)

  function openSettingsView(): void {
    setApiKeyVisible(false)
    rememberSettingsView()
    inSettingsView = true
    settingsView.querySelectorAll('details').forEach((d) => { d.open = false })
    showScreen('settings')
    refreshSummaries()
    dirty = false
    settingsSavedNote.classList.remove('visible')
    if (options.onListModels) void loadModels(false)
  }

  function closeSettingsView(): void {
    inSettingsView = false
    showScreen(screenAfterSettings)
    screenAfterSettings = 'chat'
  }

  // The header keeps the same buttons on every screen and highlights the current one; "+" only makes sense in chat.
  let screenAfterSettings: 'chat' | 'market' = 'chat'
  function showScreen(screen: 'chat' | 'settings' | 'market'): void {
    const buttons: [HTMLButtonElement | null, string][] = [[chatBtn, 'chat'], [settingsBtn, 'settings'], [marketBtn, 'market']]
    for (const [btn, s] of buttons) {
      if (s === screen) btn?.setAttribute('aria-current', 'page')
      else btn?.removeAttribute('aria-current')
    }
    newChatBtn.hidden = screen !== 'chat'
    const panel = dockEl.querySelector('.ai-panel')!
    panel.classList.toggle('settings-open', screen === 'settings')
    panel.classList.toggle('market-open', screen === 'market')
    if (screen === 'market') marketView?.show()
  }

  // The gear opens the settings view; there it is the highlighted current screen and does nothing. The conversation button leaves the settings view, through the same unsaved-changes guard as its Back.
  // Task 9 Step 3: the unsaved-changes guard is a bar inside the view; a native confirm() is wider than the pane.
  const discardBar = root.querySelector<HTMLDivElement>('#discardBar')!
  const discardKeepBtn = root.querySelector<HTMLButtonElement>('#discardKeep')!
  function discardAndClose(): void {
    discardBar.hidden = true
    restoreSettingsView()
    closeSettingsView()
  }
  function leaveSettingsView(): void {
    if (!dirty) return discardAndClose()
    discardBar.hidden = false
    discardBar.scrollIntoView?.({ block: 'nearest' })
    discardKeepBtn.focus()
  }
  discardKeepBtn.addEventListener('click', () => {
    discardBar.hidden = true
    screenAfterSettings = 'chat'
  })
  root.querySelector<HTMLButtonElement>('#discardYes')!.addEventListener('click', discardAndClose)
  // From the settings view, chat and marketplace go through the unsaved-changes guard; from elsewhere they just switch.
  function goTo(screen: 'chat' | 'market'): void {
    if (inSettingsView) {
      screenAfterSettings = screen
      leaveSettingsView()
    } else {
      showScreen(screen)
    }
  }
  chatBtn.addEventListener('click', () => goTo('chat'))
  marketBtn?.addEventListener('click', () => goTo('market'))
  settingsBtn.addEventListener('click', () => {
    if (!inSettingsView) openSettingsView()
  })
  root.querySelector<HTMLButtonElement>('#settingsViewBack')!.addEventListener('click', () => goTo('chat'))

  // A plain 'click' listener can't tell "clicked outside" from "dragged a
  // selection that started inside and released outside": when mousedown and
  // mouseup land on different elements, the browser fires 'click' on their
  // common ancestor, which may be outside the dropdown even though the
  // gesture started inside it. Track where mousedown landed and only treat
  // the click as "outside" if that did too. Shared by every dismiss-on-
  // outside-click popup (see `chat-ui.ts.md`) rather than copy-pasted per popup.
  function trackMouseDownOutside(container: HTMLElement, btn: HTMLElement): () => boolean {
    let outside = true
    document.addEventListener('mousedown', (e) => {
      const target = e.target as Node
      outside = !container.contains(target) && !btn.contains(target)
    })
    return () => outside
  }

  const isModeMouseDownOutside = trackMouseDownOutside(modeMenu, modeBtn)

  // A click outside closes the mode menu.
  document.addEventListener('click', (e) => {
    if (!modeMenu.classList.contains('open')) return
    if (!isModeMouseDownOutside()) return
    const target = e.target as Node
    if (modeMenu.contains(target) || modeBtn.contains(target)) return
    modeMenu.classList.remove('open')
  })

  settingsViewSaveBtn.addEventListener('click', () => {
    // An explicit en/he choice is applied here; 'default' needs Office's UI language, so the host (bootstrap.ts)
    // resolves it and calls setLang() back.
    if (pendingLang !== 'default') setLang(pendingLang)
    options.onSettingsSave({
      provider: providerSelect.value as AiProviderId,
      baseUrl: root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!.value,
      apiKey: root.querySelector<HTMLInputElement>('[data-field="apiKey"]')!.value,
      model: root.querySelector<HTMLInputElement>('[data-field="model"]')!.value,
      skipTlsVerify: root.querySelector<HTMLInputElement>('[data-field="skipTlsVerify"]')!.checked,
      viewImages: root.querySelector<HTMLInputElement>('[data-field="viewImages"]')!.checked,
      lang: pendingLang,
      theme: pendingTheme,
      docSystemMessage: docMessageInput.value,
      registeredTools: registeredToolNames,
      reasoningEffort: pendingReasoningEffort,
      developerTools: developerToolsBox.checked,
    })
    setApiKeyVisible(false)
    rememberSaved()
    developerTools = developerToolsBox.checked
    renderPalette()
    rememberSettingsView()
    dirty = false
    discardBar.hidden = true
    settingsSavedNote.classList.add('visible')
    window.setTimeout(() => settingsSavedNote.classList.remove('visible'), 2000)
  })

  // ---- Composer model button. It shows and changes the SAVED connection, never the form's unsaved values. ----
  const modelBtn = root.querySelector<HTMLButtonElement>('.ai-model-btn')!
  const modelMenu = root.querySelector<HTMLDivElement>('#modelMenu')!
  function formConnection() {
    return {
      provider: providerSelect.value as AiProviderId,
      baseUrl: baseUrlInput.value,
      apiKey: apiKeyInput.value,
      skipTlsVerify: root.querySelector<HTMLInputElement>('[data-field="skipTlsVerify"]')!.checked,
    }
  }
  let saved = { ...formConnection(), model: chosenModel }
  function rememberSaved(): void {
    const form = formConnection()
    // An empty model box keeps the previous model, as the host's Save does.
    const model = chosenModel || (rememberedProviders.get(form.provider)?.model ?? '')
    saved = { ...form, model }
    rememberedProviders.set(form.provider, { apiKey: form.apiKey, model, baseUrl: form.baseUrl, viewImages: root.querySelector<HTMLInputElement>('[data-field="viewImages"]')!.checked })
    showModelButton()
  }
  function showModelButton(): void {
    const name = saved.model || t('modelChoose')
    modelBtn.querySelector('.ai-model-btn-label')!.textContent = name
    modelBtn.title = t('modelMenu') + ': ' + name
    modelBtn.setAttribute('aria-label', modelBtn.title)
  }
  function closeModelMenu(): void {
    modelMenu.hidden = true
    modelBtn.setAttribute('aria-expanded', 'false')
  }
  function pickModel(model: string): void {
    saved = { ...saved, model }
    rememberedProviders.set(saved.provider, { apiKey: saved.apiKey, model, baseUrl: saved.baseUrl, viewImages: rememberedProviders.get(saved.provider)?.viewImages })
    chosenModel = model
    showModel(lastModelView)
    showModelButton()
    closeModelMenu()
    options.onModelChange?.(saved.provider, model)
  }
  function fillModelMenu(list: string[], note: string): void {
    const names = saved.model && !list.includes(saved.model) ? [saved.model, ...list] : list
    modelMenu.replaceChildren(...names.map((name) => {
      const item = document.createElement('button')
      item.type = 'button'
      item.className = 'ai-model-menu-item' + (name === saved.model ? ' selected' : '')
      item.setAttribute('aria-pressed', String(name === saved.model))
      item.dir = 'ltr'
      item.textContent = name
      item.addEventListener('click', () => pickModel(name))
      return item
    }))
    if (!names.length && !note) note = t('modelNone')
    if (note) {
      const line = document.createElement('div')
      line.className = 'ai-model-menu-note'
      line.setAttribute('role', 'status')
      line.textContent = note
      modelMenu.append(line)
    }
  }
  let menuRequest = 0
  async function openModelMenu(): Promise<void> {
    const request = ++menuRequest
    modelMenu.hidden = false
    modelBtn.setAttribute('aria-expanded', 'true')
    const needsUrl = AI_PROVIDERS.find((p) => p.id === saved.provider)?.needsBaseUrl === true
    if (!options.onListModels) return fillModelMenu([], '')
    if (!managed && !(needsUrl ? saved.baseUrl : saved.apiKey).trim()) return fillModelMenu([], t(needsUrl ? 'modelStatusNeedUrl' : 'modelStatusNeedKey'))
    fillModelMenu([], t('modelLoading'))
    const { model: _model, ...connection } = saved
    try {
      const list = await options.onListModels(connection, false)
      if (request === menuRequest) fillModelMenu(list, '')
    } catch (e) {
      if (request === menuRequest) fillModelMenu([], t('modelFailed').replace('{why}', e instanceof Error ? e.message : String(e)))
    }
  }
  modelBtn.addEventListener('click', () => { if (modelMenu.hidden) void openModelMenu(); else closeModelMenu() })
  const isModelMouseDownOutside = trackMouseDownOutside(modelMenu, modelBtn)
  document.addEventListener('click', (e) => {
    const target = e.target as Node
    // An item removes itself from the menu before this runs, so a detached target is not "outside".
    if (modelMenu.hidden || !target.isConnected || !isModelMouseDownOutside()) return
    if (!modelMenu.contains(target) && !modelBtn.contains(target)) closeModelMenu()
  })
  modelMenu.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') { closeModelMenu(); modelBtn.focus() }
  })

  showModelButton()

  // ---- Settings sections: one open at a time. Each closed header shows what is set inside. ----
  const sections = Array.from(settingsView.querySelectorAll<HTMLDetailsElement>('.ai-acc'))
  for (const section of sections) {
    section.addEventListener('toggle', () => {
      if (!section.open) {
        section.querySelectorAll('details').forEach((d) => { d.open = false })
        return
      }
      for (const other of sections) if (other !== section) other.open = false
      // After the slide: until then the section has no height and the one above is still closing.
      setTimeout(() => { if (section.open) section.scrollIntoView?.({ block: 'nearest' }) }, 220)
    })
  }
  function refreshSummaries(): void {
    const chosen = (id: string): string => root.querySelector(`#${id} button.active`)?.textContent ?? ''
    const provider = AI_PROVIDERS.find((p) => p.id === providerSelect.value)?.label ?? ''
    const summaries: Record<string, string> = {
      connection: [managed ? t('managedSummary') : provider, chosenModel].filter(Boolean).join(' · '),
      behaviour: chosen('reasoningToggle'),
      editing: [modeBtn.hidden ? '' : modeBtnLabel.textContent, t('summaryTools').replace('{n}', String(registeredToolNames.filter((n) => availableToolNames.includes(n)).length))].filter(Boolean).join(' · '),
      guidelines: t(docMessageInput.value.trim() ? 'summarySet' : 'summaryNotSet'),
      appearance: [chosen('themeToggle'), chosen('langToggle')].join(' · '),
      advanced: t(developerToolsBox.checked ? 'summaryToolsOn' : 'summaryToolsOff'),
    }
    for (const section of sections) section.querySelector('.ai-acc-sum')!.textContent = summaries[section.dataset.acc!] ?? ''
  }
  // Bubbling: the controls' own handlers have already run.
  for (const type of ['click', 'input', 'change']) settingsView.addEventListener(type, refreshSummaries)

  function renderMessage(role: 'user' | 'assistant', text: string): HTMLDivElement {
    const existingEmpty = chatEl.querySelector('.ai-chat-empty')
    if (existingEmpty) existingEmpty.remove()
    const div = document.createElement('div')
    div.className = role === 'user' ? 'ai-msg-user' : 'ai-msg-assistant'
    // dir="auto" lets the browser's own bidi algorithm pick this message's
    // paragraph direction from its own first strong-directional character,
    // instead of blindly inheriting the panel's UI-language dir (set by
    // setLang) - otherwise a Hebrew-first message typed while the panel is
    // in English mode (or vice versa) gets the wrong base direction and
    // mixed Hebrew/English word order renders scrambled.
    div.dir = 'auto'
    // Only assistant replies are markdown-rendered - the user's own typed
    // text is shown verbatim, not reinterpreted as markdown syntax.
    if (role === 'assistant') {
      div.innerHTML = renderMarkdown(text)
    } else {
      // A skill "/name" and a direct call's "!tool" keep their palette colours in the transcript.
      const nodes = colourNodes(text, true)
      div.append(...(nodes.length ? nodes : [text]))
    }
    appendToChat(div)
    return div
  }

  // PP-2: closes out the currently-open assistant bubble, if any. Called
  // whenever a new bubble is about to be armed (beginAssistantMessage) or a
  // tool group is about to append below it (beginToolGroup) - this is what
  // keeps DOM order matching causal order across a multi-turn run (text,
  // tools, text, tools, text -> each contiguous text segment gets its own
  // bubble, sealed before the next thing appends).
  function sealAssistantBubble(): void {
    if (assistantBubble) {
      assistantBubble.classList.remove('streaming')
      // An empty bubble means the turn produced tool calls but no prose -
      // drop the element entirely rather than leaving an empty box in the transcript.
      if (!assistantBubble.textContent) assistantBubble.remove()
    }
    assistantBubble = null
  }

  return {
    addUserMessage(text) {
      renderMessage('user', text)
      scrollToBottom()
    },
    beginAssistantMessage() {
      // Deliberately does NOT append a bubble: the bubble is created lazily
      // on the first text delta (updateAssistantMessage), so a turn's
      // tool-call group - appended when its first tool starts - lands ABOVE
      // the text that depended on it. Pre-appending here is what made the
      // transcript read backwards (PP-2).
      sealAssistantBubble()
      refreshThinking()
      scrollToBottom()
    },
    updateAssistantMessage(cumulativeText) {
      if (!assistantBubble) {
        assistantBubble = renderMessage('assistant', '')
        assistantBubble.classList.add('streaming')
        refreshThinking() // the streaming bubble's blinking caret takes over
      }
      assistantBubble.innerHTML = renderMarkdown(cumulativeText)
      scrollToBottom()
    },
    endAssistantMessage(finalText) {
      // Covers a non-streaming transport (or a turn where the whole text
      // arrived after tools, with no updateAssistantMessage call) - without
      // this, such a run would show no answer at all.
      if (!assistantBubble && finalText) {
        assistantBubble = renderMessage('assistant', '')
      }
      if (assistantBubble) assistantBubble.innerHTML = renderMarkdown(finalText)
      sealAssistantBubble()
      // No refreshThinking here: endAssistantMessage is end-of-run only, and
      // the caller (onDone/onError) always calls setBusy(false) right after,
      // which clears the indicator.
      scrollToBottom()
    },
    endTurn() {
      // A tool-calling turn finished and the run continues: seal whatever text
      // this turn streamed (a "let me check X" bubble) so the next turn's
      // stream starts a fresh bubble instead of overwriting it, and let the
      // thinking dots reappear for the gap before the next turn.
      sealAssistantBubble()
      refreshThinking()
    },
    beginToolGroup() {
      // Close out any text streamed earlier in this run so the group appends
      // BELOW it and the next turn's text starts a fresh bubble BELOW the
      // group - preserving true chronological order across multi-turn runs.
      sealAssistantBubble()

      const groupEl = document.createElement('div')
      groupEl.className = 'ai-work-group running'
      groupEl.innerHTML = `<div class="ai-work-group-summary"><span class="caret">&#9656;</span><span class="label">Running tools...</span></div><div class="ai-work-group-body"><div class="steps"></div></div>`
      appendToChat(groupEl)
      groupEl.querySelector('.ai-work-group-summary')!.addEventListener('click', () => groupEl.classList.toggle('open'))
      const summaryEl = groupEl.querySelector<HTMLElement>('.label')!
      const stepsEl = groupEl.querySelector<HTMLElement>('.steps')!
      let count = 0
      refreshThinking() // keep the dots below the just-appended group
      scrollToBottom()
      return {
        addStep(toolName, input) {
          count++
          summaryEl.textContent = `Running ${count} tool${count > 1 ? 's' : ''}...`
          const isAutoSend = !!options.autoSendTools?.includes(toolName)
          const rowEl = document.createElement('div')
          rowEl.className = 'ai-step-row'
          // .pending pulses the hourglass while the C# COM call runs (a
          // several-second window for a big Excel read / an Outlook GAL scan);
          // complete() swaps it for the check/cross and drops .pending.
          rowEl.innerHTML = `<div class="ai-step-icon pending">&#8987;</div><div class="ai-step-title">${escapeHtml(toolName)}(${escapeHtml(truncateForDisplay(JSON.stringify(input), 150))})</div>`
          // PP-3: hidden output region, populated (and unhidden via
          // .has-output/.output-open) in complete() below. <pre> preserves
          // the line structure of multi-line outputs without a formatter;
          // dir="auto" matches the per-message bidi rule used for chat bubbles.
          const outputEl = document.createElement('pre')
          outputEl.className = 'ai-step-output'
          outputEl.dir = 'auto'
          rowEl.appendChild(outputEl)
          stepsEl.appendChild(rowEl)
          scrollToBottom()

          // Per-row disclosure: the step title itself is the toggle, so a
          // group of 5 tools doesn't dump 5 outputs at once. stopPropagation
          // matters - the row lives inside the group summary's
          // click-to-toggle region, and without it this would also collapse
          // the whole group.
          const titleEl = rowEl.querySelector<HTMLElement>('.ai-step-title')!
          titleEl.addEventListener('click', (e) => {
            if (!rowEl.classList.contains('has-output')) return
            e.stopPropagation()
            rowEl.classList.toggle('output-open')
          })

          return {
            complete(result) {
              const iconEl = rowEl.querySelector<HTMLElement>('.ai-step-icon')!
              iconEl.classList.remove('pending')
              iconEl.textContent = result.isError ? '✗' : '✓'
              iconEl.classList.toggle('error', !!result.isError)
              iconEl.classList.toggle('autosend', isAutoSend && !result.isError)
              if (result.mutated) {
                const tag = document.createElement('div')
                if (isAutoSend) {
                  tag.className = 'ai-autosend-tag'
                  tag.textContent = '⚡ Sent automatically'
                } else {
                  tag.className = 'ai-applied-tag'
                  tag.textContent = '✓ Applied'
                }
                stepsEl.appendChild(tag)
              }

              const text = result.output ?? ''
              if (text.length > 0) {
                rowEl.classList.add('has-output')
                const truncated = text.length > TOOL_OUTPUT_PREVIEW_CHARS
                outputEl.textContent = truncated ? text.slice(0, TOOL_OUTPUT_PREVIEW_CHARS) : text
                if (result.isError) outputEl.classList.add('error')
                // Error rows start expanded - an error the user cannot see
                // is the exact failure mode PP-3 exists to fix.
                if (result.isError) rowEl.classList.add('output-open')
                if (truncated) {
                  const more = document.createElement('button')
                  more.className = 'ai-step-output-more'
                  more.type = 'button'
                  more.textContent = `Show all (${text.length} chars)`
                  more.addEventListener('click', (e) => {
                    e.stopPropagation()
                    outputEl.textContent = text
                    more.remove()
                  })
                  rowEl.appendChild(more)
                }
              }

              scrollToBottom()
            },
          }
        },
        end() {
          summaryEl.textContent = `Ran ${count} tool${count === 1 ? '' : 's'}`
          groupEl.classList.remove('running')
        },
      }
    },
    confirmAction(spec, signal) {
      return new Promise<boolean>((resolve) => {
        if (signal?.aborted) return resolve(false)
        const card = document.createElement('div')
        card.className = 'ai-confirm' + (spec.danger ? ' danger' : '')
        card.setAttribute('role', 'alertdialog')
        card.setAttribute('aria-label', spec.title)
        const title = document.createElement('div')
        title.className = 'ai-confirm-title'
        title.textContent = spec.title
        const details = document.createElement('dl')
        details.className = 'ai-confirm-rows'
        for (const row of spec.rows) {
          const dt = document.createElement('dt')
          dt.textContent = row.label
          const dd = document.createElement('dd')
          dd.dir = 'auto'
          dd.textContent = row.value
          details.append(dt, dd)
        }
        const actions = document.createElement('div')
        actions.className = 'ai-confirm-actions'
        const mk = (key: string, cls: string): HTMLButtonElement => {
          const b = document.createElement('button')
          b.type = 'button'
          b.className = cls
          b.dataset.t = key
          b.textContent = t(key)
          return b
        }
        const approve = mk('confirmApprove', 'ai-confirm-approve')
        const deny = mk('confirmDeny', 'ai-confirm-deny')
        actions.append(approve, deny)
        card.append(title, ...(spec.rows.length ? [details] : []), actions)
        const settle = (ok: boolean): void => {
          signal?.removeEventListener('abort', onAbort)
          card.removeEventListener('keydown', onKey)
          const verdict = document.createElement('span')
          verdict.className = 'ai-confirm-verdict'
          verdict.dataset.t = ok ? 'confirmApproved' : 'confirmDeclined'
          verdict.textContent = t(verdict.dataset.t)
          actions.replaceChildren(verdict)
          card.classList.add('decided')
          resolve(ok)
        }
        const onAbort = (): void => settle(false)
        const onKey = (e: KeyboardEvent): void => {
          if (e.key === 'Escape') { e.preventDefault(); settle(false) } // preventDefault: the panel-wide Escape-to-stop leaves it alone
        }
        approve.addEventListener('click', () => settle(true))
        deny.addEventListener('click', () => settle(false))
        card.addEventListener('keydown', onKey)
        signal?.addEventListener('abort', onAbort)
        appendToChat(card)
        scrollToBottom()
        // Approve is the default (Enter or Space); Escape declines. See chat-ui.ts.md.
        approve.focus()
      })
    },
    setBusy(busy, stoppable = true) {
      thinkingBusy = busy
      refreshThinking()
      // Neither textarea nor send button are disabled while busy; only the
      // stop button toggles with busy state (see `chat-ui.ts.md`).
      stopBtn.hidden = !busy
      stopBtn.classList.toggle('unavailable', busy && !stoppable)
      stopBtn.dataset.tTitle = busy && !stoppable ? 'stopDirect' : 'stop'
      stopBtn.title = t(stopBtn.dataset.tTitle)
      // Return focus to the textarea once the current run finishes, so the
      // user doesn't have to click back into it - harmless even if they're
      // mid-typing a queued message, since .focus() doesn't touch content
      // or cursor position on an already-focused element.
      if (!busy) textarea.focus()
    },
    showError(message, detail, onRetry) {
      const div = document.createElement('div')
      div.className = 'ai-msg-error'
      div.textContent = message
      if (detail) div.title = detail
      if (onRetry) {
        const btn = document.createElement('button')
        btn.className = 'ai-notice-action'
        btn.type = 'button'
        btn.dataset.t = 'retry'
        btn.textContent = t('retry')
        // Removes itself on click so it cannot be double-fired.
        btn.addEventListener('click', () => {
          btn.remove()
          onRetry()
        })
        div.appendChild(btn)
      }
      appendToChat(div)
      scrollToBottom()
    },
    showSkillsChanged() {
      skillsBanner.hidden = false
    },
    setLoadingSkills(on) {
      textarea.disabled = on
      sendBtn.disabled = on
      newChatBtn.disabled = on
      textarea.placeholder = t(on ? 'loadingSkills' : 'inputPlaceholder')
    },
    showNotice(kind, onContinue) {
      const div = document.createElement('div')
      div.className = 'ai-msg-notice'
      const textKey = kind === 'truncated' ? 'noticeTruncated' : 'noticeTurnLimit'
      const span = document.createElement('span')
      span.dataset.t = textKey
      span.textContent = t(textKey)
      div.appendChild(span)
      if (onContinue) {
        const btn = document.createElement('button')
        btn.className = 'ai-notice-action'
        btn.type = 'button'
        btn.dataset.t = 'noticeContinue'
        btn.textContent = t('noticeContinue')
        // Removes itself on click so it cannot be double-fired.
        btn.addEventListener('click', () => {
          btn.remove()
          onContinue()
        })
        div.appendChild(btn)
      }
      appendToChat(div)
      scrollToBottom()
    },
    translate(key) {
      return t(key)
    },
    resetToEmpty() {
      // The new chat has the current skills (the host reloads the page when they changed).
      skillsBanner.hidden = true
      chatEl.innerHTML = emptyStateHtml(options, currentLang)
      // chatEl.innerHTML wiped endBufferEl along with everything else - it's
      // the same element (never recreated), just detached; re-attach it and
      // drop its 'active' state, since a genuine New Chat isn't scrollable yet.
      endBufferEl.classList.remove('active')
      chatEl.appendChild(endBufferEl)
      // A genuine New Chat reset returns to the plain fresh-empty-chat state
      // (emptyStateHtml's own inline starters are showing again), so the
      // chip dock - the reopened-conversation's way back to those actions -
      // has no reason to stay up.
      chipDockEl.hidden = true
      // chatEl.innerHTML wiped the node; drop the stale ref and busy flag so a
      // New chat during a run doesn't leave a detached indicator behind.
      thinkingEl = null
      thinkingBusy = false
      sentHistory.length = 0
      historyNav = null
      historyDraft = ''
    },
    showHistoric(messages) {
      // No history to replay - leave the fresh-empty-chat state (and its
      // inline emptyStateHtml() starters) exactly as mount left it, instead
      // of appending an empty divider and showing a dock with nothing above
      // it to distinguish from a brand-new chat.
      if (messages.length === 0) return
      for (const m of messages) {
        renderMessage(m.role, m.text)
        if (m.role === 'user') pushSentHistory(m.text)
      }
      const sep = document.createElement('div')
      sep.className = 'ai-history-sep'
      sep.textContent = t('historySep')
      // No trailing emptyStateHtml() append here: .ai-chat-empty's `flex: 1` +
      // `overflow: hidden` would get crushed toward zero height once the
      // replayed transcript fills the pane (see `chat-ui.ts.md`). The chip
      // dock (outside .ai-chat) replaces it as the way back to those actions,
      // and stays visible for the rest of the session.
      appendToChat(sep)
      chipDockEl.hidden = false
      scrollToBottom()
    },
    setSelectionScope(selection) {
      lastSelection = selection
      selectionDismissed = false // any selection message is a real change: the context returns
      refreshScopeHint()
    },
    setToolScope(available, registered) {
      availableToolNames = available
      registeredToolNames = registered
      if (!inSettingsView) savedTools = registered
      renderToolsList()
      renderPalette()
    },
    setDocSystemMessage(message) {
      docMessageInput.value = message
      refreshSummaries()
      if (savedFields.has(docMessageInput)) savedFields.set(docMessageInput, { value: message, checked: false })
    },
    openSettings() {
      openSettingsView()
    },
    setFrameless(on, onClose) {
      root.toggleAttribute('data-frameless', on)
      root.querySelector<HTMLElement>('.ai-header-sep')!.hidden = !on
      const closeBtn = root.querySelector<HTMLButtonElement>('.ai-close-pane')!
      closeBtn.hidden = !on
      closeBtn.onclick = on && onClose ? () => onClose() : null
    },
    setTheme(theme) {
      applyTheme(theme)
    },
    setLang(lang) {
      setLang(lang)
    },
  }
}
