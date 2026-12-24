# Issue workflow

How issues are triaged and worked in this repo. Solo project, a few new issues a
day (feedback-driven, some major, some small fixes), so the process is deliberately
light: tickets are created lazily, and only as many as the work actually needs.

## Ticket types

Every ticket carries exactly one type label.

| Label      | Meaning                                                              | Blocked on        | Ends with                                                         |
| ---------- | -------------------------------------------------------------------- | ----------------- | ----------------------------------------------------------------- |
| `grill`    | Something is not finalised yet; run the `/grill-me` skill with the owner until it is. | the owner (live)  | a **Decisions** comment, plus any follow-up tickets               |
| `research` | Compare options or search the web/docs to answer a specific question. | nobody (can run unattended) | a **Findings** comment with a recommendation, plus any follow-up tickets |
| `develop`  | Write the code (and update docs).                                    | nobody            | a merged PR                                                        |

Status labels (optional, add only when they apply):

- `ready` — a `develop` ticket that meets the definition of ready below.
- `needs-reporter` — waiting on the person who reported the issue, not on the owner.
- `blocked` — cannot proceed; the ticket says what it is waiting on.

## Severity

Severity says how much harm the problem does. It is separate from size: a small fix can be critical, and a large feature can be low.
Every bug carries one severity label; other tickets do not need one.

| Label          | Meaning                                                          |
| -------------- | ---------------------------------------------------------------- |
| `sev:critical` | Can change or expose the wrong content, or lose data.            |
| `sev:high`     | A feature fails and the user cannot get the task done.           |
| `sev:low`      | An annoyance, or there is an easy workaround.                    |

Severity sets the order of work, not what the issue agent may take. The owner reviews every `sev:critical` fix and tests it
in real Office before merging.

## Triage (once a day, 5-10 minutes)

For each new issue, decide in about a minute:

1. **Clear** (bug with a repro, small tweak, obvious change): skip straight to a
   `develop` ticket, or just label the issue itself `develop` + `ready`. No grill.
2. **Fuzzy** (unclear scope, open design questions, several possible approaches):
   open a `grill` ticket first.
3. **Missing information from the reporter**: ask in the issue and add
   `needs-reporter`. Don't grill the owner about things only the reporter knows.

Grill sessions are batched into one slot a day rather than interleaved with coding.

## Running a grill

Run the `/grill-me` skill against the ticket. The ticket's question and "Already known"
section are the input; the session's output is the **Decisions** comment and any
follow-up tickets (see below). Stop when the shape is settled, not when every detail is.

## Tickets are created lazily

Do not split an issue into tickets up front. The grill is what reveals the shape of
the work, so tickets come out of grills and research, not before them.

- Any ticket type may spawn any other type (grill, research, develop).
- One grill session settles the shape: goal, scope, and the decisions that are
  expensive to reverse. Details that depend on those decisions, or that don't change
  the shape, become follow-up tickets rather than being dug into the same session.
- Cheap-to-change details don't need a grill: pick a reasonable default, write it in
  the ticket, move on.
- Every spawned ticket links to its parent (sub-issue if the host supports it,
  otherwise a `Parent: #N` line at the top of the body).
- If a tree goes more than two or three grill levels deep, the issue is too big. Split
  it into separate top-level issues.

## Closing a grill or research ticket

Close it when its own question is answered, not when its children are done. Before
closing, post one comment:

- **Decisions** (grill) or **Findings** (research): what was decided or found, and why.
- Links to every ticket it spawned.

The decisions must live in the issue tracker, not only in a chat session. The top-level
issue keeps a checklist of its open tickets so overall progress is visible.

## Definition of ready (develop tickets)

A `develop` ticket is `ready` when:

- it has no open questions,
- acceptance criteria are written in the ticket,
- every decision it depends on is recorded in the ticket or in a linked Decisions or
  Findings comment.

If a question surfaces while building, stop, open a `grill` ticket, and mark the
`develop` ticket `blocked`.

## Research tickets

Give each one a concrete question and a stopping point ("compare A and B on X and Y,
then recommend"), so it ends in a recommendation instead of an open-ended search.

## The issue agent

A GitHub Actions agent (`.github/workflows/issue-agent.yml`, Gemini) triages every new issue and may work on some.

Size, severity and type are separate labels. Size is the agent's call: `bugfix`, `minor` or `major`. The agent also sets the severity of bugs (see Severity). Type is the table above.

`major` means the work needs design decisions or is a new feature. The same fix repeated across apps is not `major` by itself.

The agent takes only `bugfix` or `minor` tickets filed or answered by a maintainer, with no `needs-info`, `needs-reporter`, `blocked` or `agent-started` label:

- `develop` + `ready`: it opens a PR against `dev`.
- `research`: it posts a **Findings** comment. The owner reviews it and closes the ticket.
- `grill`, or anything `major`: never; they need the owner.
