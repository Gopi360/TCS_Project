# TCS iON Docket Tracking Automation — Progress

> Status: spec approved by user (2026-08-25). Implementation plan written to
> `docs/superpowers/plans/2026-08-25-docket-prototype-plan.md` (7 tasks: scaffolding+DB,
> classifier, extractor, FastAPI API, frontend portal, Outlook watcher, run docs/README).
> Resume by checking which execution mode the user picked (subagent-driven vs. inline)
> and continuing from the first unchecked task in the plan.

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

The brainstorming process (architectural path) is complete for the prototype:
questions asked, design presented section-by-section and approved, spec written and
committed. **Next step once the user reviews the spec:** invoke the `writing-plans`
skill to produce an implementation plan, then build.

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

1. Wait for user to review the committed spec (they said they'll check in the morning).
2. If changes requested: update the spec file, re-run the quick self-review, re-confirm.
3. If approved as-is: invoke `writing-plans` skill to create the implementation plan
   (no further brainstorming needed — spec is final per architectural-path process).
4. Then implement following the plan (TDD per project conventions where applicable).
