# TCS iON Docket Tracking Automation — Progress

> Status (2026-08-28): prototype built, live-verified end-to-end against a
> real mailbox, polished for demo, **demoed to the manager and approved**.
> `feat/docket-prototype` is now **merged to `main`** and both branches are
> pushed to the **public** GitHub repo
> <https://github.com/Gopi360/TCS_Project.git> (remote `origin`, added
> 2026-08-28). 13/13 automated tests passing on `main`. **To resume in a
> fresh session: read this file top to bottom, then `git log --oneline` on
> `main`.**
>
> **Current state: waiting on TCS.** `docs/PROJECT_DOCUMENTATION.md` was
> written for the manager to forward to the TCS team — it sets out what was
> built, the tools/licences used, the hosting and mail-access approaches
> being proposed, the Phase 2 backlog, and the access/whitelisting requests.
> The two decisions everything else depends on (§9.0 of that doc) are
> **which mail platform hosts the docket mailbox** and **where the system
> should be hosted** — neither is confirmed by TCS yet. The next ask is most
> likely either a change to that document, or the start of Phase 2 once TCS
> answers.

## Context

TCS iON handles exam-day footage handoffs with clients: physical storage devices (HDDs)
and documents are couriered back and forth, each parcel sealed with a unique **docket
number** (a tamper-evident ID). Today, staff manually read client emails announcing
dispatch/receipt of a docket, cross-check the docket number, and update an Excel sheet
by hand. The user's manager wants this automated, with a portal so others can view
records and admins can update them.

This is one carved-out chunk of a larger project the user's manager assigned; the user
has already decomposed the bigger project and this is the first piece being tackled.

**Immediate near-term goal:** a **prototype** to show the manager — extract docket info
from a live email and show it stored/visible in a simple portal. Purpose is to prove
feasibility in-house (so the manager doesn't need to rely on an outside vendor/team),
not to be production-ready yet. **The user does not have TCS mailbox access yet**, so
the live testing and the actual demo (for now) both use the user's personal Gmail
(`gopesupriyo2002@gmail.com`) as a stand-in.

## Where things stand

### 1. Core prototype (7-task plan, complete)

Everything in `docs/superpowers/plans/2026-08-25-docket-prototype-plan.md` is built,
task-reviewed, and passed a final whole-branch review (one fix wave for 3 Important +
5 Minor cross-task findings — a wrong UTC offset on stored timestamps, a startup
watermark issue, and a classifier/extractor scan-scope mismatch — then a clean scoped
re-review). That plan's own SDD ledger/workspace was deleted after passing final
review per the subagent-driven-development skill's finish step — the record now lives
in git history (commits `3d18d02` through `fbabfc1`, then `10654eb` for the
plan-checkbox/progress cleanup).

### 2. Live end-to-end verification (same day, post-plan)

The prototype was actually run against the user's real Gmail inbox through Classic
Outlook — not just unit-tested. This surfaced and fixed real problems the formal
review process couldn't have caught (no live mailbox was available during the SDD
build). All fully documented in
[`docs/outlook-account-setup-troubleshooting.md`](outlook-account-setup-troubleshooting.md)
— read that file for full detail, summarized here:

1. **New Outlook vs. Classic Outlook.** The user's daily-driver Gmail was signed into
   "New Outlook," a separate app from "Classic Outlook" (the MAPI-registered one this
   project's COM automation requires). Classic Outlook had zero profiles configured,
   which is why the watcher's first live run triggered an unexpected account-setup
   wizard that failed with an Exchange-specific error. Fixed by manually setting up
   Gmail as an IMAP account in Classic Outlook (with a Google App Password, since
   Gmail blocks plain passwords for desktop clients) — a one-time machine setup, no
   code change.
2. **O(n) startup scan.** The plan's fix-wave code (commit `5df81ce`) seeded
   `seen_ids` by walking every existing inbox item once via COM — fine for a test
   inbox, but took minutes against the user's real, years-old mailbox (thousands of
   emails). Fixed in commit `b9213aa`: track a single received-time watermark instead
   of every EntryID, so startup is O(1) and each poll only walks mail newer than the
   watermark — same backlog-avoidance guarantee (immune to the seed email being
   deleted later), no full-inbox scan.
3. **Python output buffering.** Running the watcher through an automated/background
   process (not a real interactive terminal) can silently buffer `print()` output,
   making a fast, working process look hung. Fixed by documenting `python -u -m
   app.watcher` for that case (no code change needed; typing the command directly
   into a real terminal doesn't have this problem).
4. **Outlook's independent sync schedule.** The watcher only reads what Outlook has
   already synced locally — it doesn't force Gmail to sync. A sent test email can sit
   unsynced for a few minutes; pressing F9 (Send/Receive All Folders) in Outlook
   forces it. Documented, not a code issue.

After all four fixes, a real test email was sent, arrived in the portal within the
poll interval, and every extracted field (docket number, client, direction, parcel
type, date, exam name, timestamp) was verified correct via the API.

### 3. Demo polish (portal features, bounded-path addition)

The user asked to brainstorm portal features to make the demo look more attractive,
starting from "a login section." Brainstormed via `superpowers:brainstorming`,
classified as **bounded** work (frontend-only, no backend/data-model changes, well
inside existing files) once the user confirmed the login only needs to *look* real,
not actually secure anything (same-day time pressure ruled out real auth). Presented
as a short in-chat design, approved, then built directly (no separate spec doc, per
the bounded path). Committed as `1b042fc`, all six live-verified in a browser via
Playwright (including catching and fixing a real CSS bug: `.login-overlay`'s
unconditional `display: flex` was overriding the browser's default `[hidden]`
handling, so the login screen never actually disappeared after signing in):

- **Cosmetic login screen** — any name/password works; clearly commented in the code
  as non-functional security. The API itself is still fully open underneath.
- **"Logged in as `<name>` · Admin" badge** in the top bar, using whatever name was
  typed at login.
- **DocketTrack branding** — a small CSS-drawn logo mark + product name, replacing
  the plain "Docket Tracking" header.
- **Summary stat cards** — Total Dockets / Sent Today / Received Today / HDD vs.
  Documents, computed client-side from data already being fetched.
- **Colored status badges** for Direction and Parcel Type instead of plain text.
- **Live indicator + highlight animation** — a pulsing "Live" dot, a "Last updated
  Xs ago" label, and a brief flash animation on any row that's new since the last
  poll.

User said they'd flag any further feature ideas as they come up — this is an open
thread, not a closed backlog.

### 4. README

`README.md` at the repo root now has precise run instructions: exactly 2 terminals,
exact commands for each (`uvicorn app.main:app` without `--reload` for a stable demo
run; `python -m app.watcher`, or `-u`-prefixed if launched non-interactively), what to
expect at each step (including the cosmetic login), and pointers to the
troubleshooting doc.

### 5. Project documentation for the manager / TCS review (2026-08-28)

Manager approved the demo and asked for a written document he can forward to the TCS
team, so they can assess what has to be whitelisted, whether anything is a third-party
application, and what access is needed. Written as
[`docs/PROJECT_DOCUMENTATION.md`](PROJECT_DOCUMENTATION.md) — 14 sections, structured
so management reads 1-8 and TCS IT/InfoSec reads 9-11.

Key points that shaped it:

- **Hosting and mail platform are NOT confirmed by TCS.** The doc deliberately
  presents *approaches with pros/cons*, not decisions: three hosting approaches
  (H1 cloud / H2 internal Linux server / H3 internal Windows VM with Outlook) and
  four mail-access approaches (M1 Graph API / M2 EWS / M3 IMAP / M4 the current
  Outlook COM), with a compatibility matrix. §9.0 asks TCS for the two decisions
  everything else depends on.
- **The COM/MAPI approach only survives under H3.** Cloud or Linux hosting has no
  Outlook desktop, so the mail layer must change — this is the single biggest
  technical point in the doc. H3 is offered as an interim "running in days, zero code
  change" option while longer approvals proceed.
- **The cosmetic login is disclosed explicitly** (§3, §11, risk R7) as not a security
  control, and as a prerequisite before any real user access. Deliberate — hiding it
  would cost credibility if TCS IT found it in review.
- §10 answers "is this a third-party application?" as a flat table (no vendor, no
  subscription, no SaaS, no SOE install, no admin rights, read-only on one mailbox,
  cannot send or delete). The AI question is deliberately **split in two** there:
  *does the running system use AI?* (no) vs. *was AI used to build it?* (yes) — see
  the AI-tooling bullet below.
- §5 tool/licence table uses versions read from the actual installed environment.
- The requested Entra ID scope is deliberately *self-restricting*: `Mail.Read`
  (Application) **plus an `ApplicationAccessPolicy` limiting it to one mailbox** —
  asking for the restriction ourselves reads far better in a security review than
  requesting tenant-wide mail read.

- **AI-assisted development tooling is disclosed openly** (added 2026-08-28, on the
  user telling me about each): **Claude Code** (Anthropic, Max 5x — *paid personally
  by the user*, wants TCS to provide it going forward) and the **Antigravity** IDE
  (Google, agentic IDE — the editor the project is written in). Both appear in §5
  (own subsection + tool-table rows marked *not part of the delivered system*), §10,
  §13 cost, risk R10, and as asks **F4** (TCS-provided Claude Code licence) and
  **F5** (confirm TCS policy on AI tooling + which tools are approved).
  **The framing that matters:** they are development tools only — the delivered app
  contains no AI and makes no runtime call to Anthropic/Google. Written so a refusal
  can't block the project: "affects delivery speed only, not what can be built."
  Antigravity's licence/tier is deliberately left vague ("Vendor tool", "no cost to
  TCS") — user never said which tier; **ask before filling that in.**
- **§ "How to read this document" was replaced by a plain Contents index** of all 14
  sections (user asked for an index, not an audience table), with one italic line
  under it noting §9-11 are the TCS IT-facing ones.

### Word document

`docs/TCS_Docket_Automation_Documentation.docx` is generated from the markdown and
**committed to git** (`.gitignore` has a `!docs/*.docx` exception). The **markdown is
the source of truth** — edit `PROJECT_DOCUMENTATION.md`, then regenerate:

```
python -m pip install python-docx        # if not already installed
python tools/md2docx.py docs/PROJECT_DOCUMENTATION.md docs/TCS_Docket_Automation_Documentation.docx
```

The converter is committed at `tools/md2docx.py`. It handles headings, styled tables (dark-blue header row,
alternating shading), blockquote callouts, fenced code blocks, and inline
bold/italic/`code` including code spans nested inside bold. After regenerating, verify
with a read-back check for leftover markdown artifacts (`**`, backticks) and
blank table header rows — both bugs were hit and fixed once already.


## Design summary (see spec for full detail)

Full original design lives in
`docs/superpowers/specs/2026-08-24-docket-prototype-design.md` — it now carries a
"Post-build update" note at the top flagging the two places reality has since moved
past it (the cosmetic login/portal-polish addition, and the watermark rewrite). Below
is quick orientation only, not authoritative for those two points.

- **Stack:** Python + FastAPI + SQLite (prototype). Plain responsive HTML/CSS/JS
  frontend (no framework — Angular/React reconsidered for Phase 2 once there's
  multi-view/auth/state complexity to justify it).
- **Pipeline:** Outlook COM/MAPI watcher (read-only, no UI-click automation, ~15s
  poll for live demo, dial back to ~15 min after) → classifier (docket-shaped token +
  contextual keyword) → regex/template extractor → SQLite → portal table that
  live-refreshes via browser polling.
- **Fields extracted:** docket number, client name, direction (sent/received), parcel
  type (HDD/documents), date, exam name.
- **Test email format:** a drafted template (see spec §5) since no real sample emails
  exist yet — manager was asked to forward real ones; extraction logic is expected to
  be reworked once real samples arrive.
- **Explicitly deferred to Phase 2** (recorded in spec §8, not being built now): real
  auth/role-based login (the current login is cosmetic only), add/edit/delete on
  records, docket lifecycle/status states, admin audit log, admin presence indicator,
  PostgreSQL + Docker + CI/CD, Excel migration/sync, volume/scale planning, revisiting
  frontend framework choice, and migrating email fetching to Microsoft Graph API if
  TCS's real mailbox turns out to be Microsoft 365/Exchange Online.

## Key constraints to keep honoring

- **No UI-click automation** — Outlook integration must be COM/MAPI (object-model),
  never simulated clicks/keystrokes. User explicitly rejected UI automation because it
  would steal focus/interrupt their own laptop use.
- Prototype prioritizes being fast, visible, and convincing for the manager demo over
  being exhaustive or production-hardened — this is partly an in-house-capability pitch,
  not just a technical build.
- The login screen is cosmetic, not a security boundary — never let future work treat
  it as one without an explicit decision to build real auth (Phase 2).

## Next steps

1. If the user has more portal-polish ideas, continue that bounded-path brainstorm —
   no need to re-run the full architectural process unless a future idea turns out to
   need real backend/data-model changes (e.g. real auth, add/edit/delete).
2. ~~Merge `feat/docket-prototype` to `main`.~~ **Done 2026-08-28** — merged and
   pushed to the public GitHub remote `origin`
   (<https://github.com/Gopi360/TCS_Project.git>).
3. Get real TCS mailbox access and re-verify against actual client emails — the
   extraction template (spec §5) is a best guess and is expected to need rework once
   real samples are seen.
4. Revisit the Phase 2 backlog (spec §8) once the manager has reacted to the demo.
