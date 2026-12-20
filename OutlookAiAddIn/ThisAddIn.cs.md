# ThisAddIn.cs

## `GetOfficeUiLanguageId`

The one real COM call for Office's UI display language in this
app - Ribbon.cs and TaskPaneHost.cs each need their own copy of
this (their base classes' GetOfficeUiLanguageId hooks are
abstract, since neither shared assembly can see this app's own
Globals class), but delegate here rather than re-issuing the COM
call themselves, so there is exactly one place per app that can
fail and exactly one place that guards against it. A theme-
detection bug must never break pane creation (OfficeTheme.cs's own
stated posture) - same reasoning applies here: if
LanguageSettings throws (an unusual COM/host state), degrade to
the code that already means "not Hebrew" rather than letting the
ribbon render a blank label or the "load-language" bridge message
die silently with no reply ever sent (that one-shot message has no
retry - see PaneHostBase's "load-language" case).

## Item window panes (`ItemPaneEntry`, `ToggleItemPane`, `RemoveItemPane`)

A mail compose window and the appointment or meeting editor (both
Inspectors) get their own chat pane, created on the first press of the
ribbon button in that window. It is never created when the window opens:
Outlook opens an Inspector for every double-clicked email, and each
pane starts a WebView2 page. The ribbon passes the window it was pressed
in (`IRibbonControl.Context`), which is how `TogglePane` tells an item
window from the main one.

Item panes are keyed by the Inspector's COM identity, like the main
window's panes. Outlook shows an item in at most one window, so keying
by window also means an item's chat never has two live panes, and the
two never write to one chat file at once. The main window does not have
this guarantee: two main windows share the mailbox chat.

`RemoveItemPane` runs from `Inspector.Close`, while the item is still
reachable, and calls `FlushChatIdMigration` first. A new draft saved by
the close itself (the user chose Save) gets its EntryID only then, and
that last chat id check moves its provisional chat onto the saved id.

## Startup timing (issue #171)

**Nothing here was run against a live Office.** The trace below is compiled in and
builds clean, but no timings exist yet; the person who runs the add-in collects them.

Office disables an add-in whose load is slow (Microsoft's own wording: apps
"disable an add-in if it performs slowly"). The Event ID 59 example in Microsoft's docs shows a threshold in milliseconds per event; the code comment in ThisAddIn_Startup quotes a median over 5 launches of about 1 second, which is not re-verified here.

`StartupTrace` (OfficeAi.Shared) writes these lines to `%TEMP%\OpenDocsDebug.log`:
`first mark came N ms after process start`, then `static ctor` (after the resolver is registered, since Shared must load first),
`Startup begin`, `Startup end`, `first pane built`, each as `+ms` from the first mark.
"First mark ... after process start" is everything before our code (runtime start,
VSTO manifest and signature checks, loading the add-in assembly).

Measurement procedure: close Outlook, delete `%TEMP%\OpenDocsDebug.log`, start Outlook,
wait until the window is idle, copy the `StartupTrace` lines. Do 5 cold starts (after
a reboot) and 5 warm starts, and note the machine. Office's own figure for the same
launches is the Application event log, Event ID 45 (load time per add-in); compare the
two. The add-in list under File > Options > Add-ins also shows load time per add-in.

Hypotheses, none confirmed: (1) time before our code (VSTO/ClickOnce checks, a network
or share install location); (2) JIT of the add-in and shared assemblies at load
(NGEN/ReadyToRun would address it); (3) assembly loads before `Startup` (Shared,
Newtonsoft/System.Text.Json, EWS); (4) the Ribbon constructor and the UI-language COM
call; (5) ambient slowness from other add-ins or the profile, not ours.

What was checked by reading the code: `DependencyResolver.Register` only hooks an
event; the skill catalog is read when a pane host first needs it, not at load; the UI
language is read when the ribbon or a pane first asks. Nothing there was clearly
non-essential, so none of it was deferred.

Administrator fallback: Microsoft documents a per-user registry key that exempts an
add-in from the slow-add-in disabling, the one "Always enable this add-in" writes:
`HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList`,
a DWORD named by the add-in's ProgID (`OutlookAiAddIn`, case sensitive, the key name under
`...\Office\Outlook\Addins`), value 1 to 10 (hex 1 to A) giving the reason it was
disabled. Sources: Microsoft Learn, "Add-ins are user re-enabled after being disabled"
and "Support for keeping add-ins enabled". Not verified here: that value 1 (boot load)
is right for a slow load, and any machine-wide or Policies-branch location for this
key; Microsoft documents only the HKCU one, so push it per user (logon script or
Group Policy Preferences) and test it on one machine first.
