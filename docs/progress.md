# TCS iON Docket Tracking Automation — Progress

> Status: prototype build complete (2026-08-25). All 7 tasks in
> `docs/superpowers/plans/2026-08-25-docket-prototype-plan.md` implemented on branch
> `feat/docket-prototype`, task-reviewed, and passed a final whole-branch review (one
> fix wave for 3 Important + 5 Minor cross-task findings, then a clean scoped re-review).
> Full suite: 13/13 passing. See `README.md` at the repo root for how to run the demo.
> Resume by checking whether the branch has been merged to main yet (via
> `superpowers:finishing-a-development-branch`) — if not, that's the next step.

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
not to be production-ready yet.

## Where things stand

The prototype is built and reviewed. What's on branch `feat/docket-prototype`:
config + SQLite storage, classifier, extractor, FastAPI list/export API, the
responsive portal frontend, the Outlook COM watcher, and a README with run
instructions. A final whole-branch review (opus, ran the suite plus a live
integration probe) found 3 Important cross-task findings — a wrong UTC offset on
stored `received_at`, a startup watermark that could backfill the whole inbox if
the seed email got deleted, and a classifier/extractor scan-scope mismatch that
could silently drop a valid docket email — all fixed in one fix wave and
confirmed clean on re-review. Known, deliberately-deferred rough edges (Phase 2):
keyboard/aria-sort on the table, CSV export header test coverage, `print()`
instead of `logging`, no docket_number uniqueness constraint. Full detail and the
list of every ruling made during the build is in the SDD ledger history (now
folded into git history — the workspace itself was deleted after the branch
passed final review, per the subagent-driven-development skill's finish step).

Full design lives in
`docs/superpowers/specs/2026-08-24-docket-prototype-design.md` — read that file for
the authoritative design (architecture, data model, email format, testing plan, and
Phase 2 backlog). Summary below for quick orientation only.

## Design summary (see spec for full detail)

- **Stack:** Python + FastAPI + SQLite (prototype). Plain responsive HTML/CSS/JS
  frontend (no framework — Angular/React reconsidered for Phase 2 once there's
  multi-view/auth/state complexity to justify it).
- **Pipeline:** Outlook COM/MAPI watcher (read-only, no UI-click automation, ~15s
  poll for live demo, dial back to ~15 min after) → classifier (docket-shaped token +
  contextual keyword) → regex/template extractor → SQLite → portal table that
  live-refreshes via browser polling.
- **Fields extracted:** docket number, client name, direction (sent/received), parcel
  type (HDD/documents), date, exam name.
- **Portal features (prototype):** responsive read-only table (mobile/tablet/desktop),
  CSV/Excel export button. No auth/login/roles/edit/delete in the prototype.
- **Test email format:** a drafted template (see spec §5) since no real sample emails
  exist yet — manager was asked to forward real ones; extraction logic is expected to
  be reworked once real samples arrive (before or after the demo).
- **Explicitly deferred to Phase 2** (recorded in spec §8, not being built now):
  PostgreSQL + Docker + CI/CD, role-based login (viewer/admin), add/edit/delete on
  records, docket lifecycle/status states, admin audit log (admin vs. system changes),
  admin "who's online" presence indicator, Excel migration/sync, volume/scale
  planning, revisiting frontend framework choice, and migrating email fetching to
  Microsoft Graph API if TCS's real mailbox turns out to be Microsoft 365/Exchange
  Online.

## Key constraints to keep honoring

- **No UI-click automation** — Outlook integration must be COM/MAPI (object-model),
  never simulated clicks/keystrokes. User explicitly rejected UI automation because it
  would steal focus/interrupt their own laptop use.
- Prototype prioritizes being fast, visible, and convincing for the manager demo over
  being exhaustive or production-hardened — this is partly an in-house-capability pitch,
  not just a technical build.

## Next steps

1. Merge `feat/docket-prototype` (use `superpowers:finishing-a-development-branch`
   to decide how — this repo has no GitHub remote configured, so that's a local
   merge decision, not a PR).
2. Do a real end-to-end dry run against live Outlook before the actual manager
   demo — the pipeline has been verified by unit tests and an integration probe,
   but the live watcher-to-Outlook COM connection itself has never completed a
   full run (it hit Outlook's security prompt during Task 6's verification).
   Be ready to click "Allow" on that prompt.
3. After the demo: revisit the Phase 2 backlog in the design spec (§8) based on
   the manager's reaction and any real sample emails they forward.
