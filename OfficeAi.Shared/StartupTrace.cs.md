# StartupTrace.cs

Issue #171: Outlook (and any Office app) disables an add-in whose median load time
is slow, and nothing here had ever been timed. `StartupTrace` records milestones
from the add-in's static constructor to the first built pane and writes them to
`%TEMP%\OpenDocsDebug.log` (the existing `DebugLog` file) as lines starting with
`StartupTrace <App>:`.

Why always on rather than behind a switch: the cost is a few list appends and one
file append per launch, and a switch (env var, registry) would be one more thing
the person collecting timings has to set before Office starts. Marks are held in
memory and written in one `Flush`, so the file write is not inside the measured
span; the process-start lookup also runs at flush time, after the marks.

Milestones (same names in all four apps): `static ctor` (marked after the resolver is registered, because this assembly must load first), `Startup begin`,
`Startup end`, `first pane built`. A label is recorded once; later windows do not
add lines. The `first mark came N ms after process start` line is the time before
our own code ran at all (runtime start, VSTO manifest and signature checks, loading
the add-in assembly), which is where ClickOnce/VSTO cost would show.

Not verified against live Office; the timings it produces are the measurement.
