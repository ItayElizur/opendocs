# ThisAddIn.cs

## `_paneCreationInProgress`

Guards against reentrancy into EnsurePaneFor for the same hwnd -
confirmed repro (Excel/PowerPoint, single document open):
CustomTaskPanes.Add can pump the Windows message queue internally,
which lets a nested WindowActivate for the window already being set
up reenter this method before the outer call has returned and
written _panes[hwnd]. Without this guard that constructs a SECOND
TaskPaneHost/WebViewBridgeHost for the one window, and both race to
create a CoreWebView2Environment against the identical user-data
folder - which WebView2 rejects with "the group or resource is not
in the correct state" (HRESULT 0x8007139F).

## `ThisAddIn_Startup`

The startup window, as today - every subsequently-opened window
gets its own pane via Application_WindowActivate below. Guarded
(unlike every other EnsurePaneFor call site, all of which are
already wrapped) because Word can start on its own "Start
Screen" template chooser rather than a real document - a state
ActiveWindow may not represent as a normal, fully-formed
Word.Window (confirmed repro of this exact shape in Excel/
PowerPoint: this call, unguarded, left the add-in showing a
blank/gray pane). If that happens here, no pane is created for
the Start Screen at all - the first real document (Ctrl+N,
File > Open, etc.) still gets a working pane via
Application_WindowActivate regardless.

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

## `Application_WindowSelectionChange` catch

Selection-change notifications are best-effort; never let one
crash out of a COM event sink and kill the add-in connection.
Diagnostic addition (2026-08-24): this used to be a truly
silent catch-all - if a shape-selection event threw HERE
(e.g. accessing selection.Document.ActiveWindow.Hwnd during
some transient shape-selection state), it would vanish with
zero trace, which could fully explain "only one
OnSelectionChanged logged despite several clicks" - the
other clicks may never have reached OnSelectionChanged at
all. Now logged instead of silently dropped.

## Startup timing (issue #171)

**Nothing here was run against a live Office.** The trace below is compiled in and
builds clean, but no timings exist yet; the person who runs the add-in collects them.

Office disables an add-in whose load is slow (Microsoft's own wording: apps
"disable an add-in if it performs slowly"). The threshold is not stated in the docs we found for Word.

`StartupTrace` (OfficeAi.Shared) writes these lines to `%TEMP%\OpenDocsDebug.log`:
`first mark came N ms after process start`, then `static ctor` (after the resolver is registered, since Shared must load first),
`Startup begin`, `Startup end`, `first pane built`, each as `+ms` from the first mark.
"First mark ... after process start" is everything before our code (runtime start,
VSTO manifest and signature checks, loading the add-in assembly).

Measurement procedure: close Word, delete `%TEMP%\OpenDocsDebug.log`, start Word,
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
`HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Word\Resiliency\DoNotDisableAddinList`,
a DWORD named by the add-in's ProgID (`WordAiAddIn`, case sensitive, the key name under
`...\Office\Word\Addins`), value 1 to 10 (hex 1 to A) giving the reason it was
disabled. Sources: Microsoft Learn, "Add-ins are user re-enabled after being disabled"
and "Support for keeping add-ins enabled". Not verified here: that value 1 (boot load)
is right for a slow load, and any machine-wide or Policies-branch location for this
key; Microsoft documents only the HKCU one, so push it per user (logon script or
Group Policy Preferences) and test it on one machine first.

Note: Word builds the first pane inside `ThisAddIn_Startup` (a WebView2 host), unlike Outlook, which defers it. That is the likeliest large cost here and was left as is: moving it changes when the pane appears. The trace's `first pane built` line shows its cost.
