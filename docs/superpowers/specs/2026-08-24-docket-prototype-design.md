# Docket Tracking Prototype — Design Spec

> Status: approved by user, ready for implementation planning.
>
> **Post-build update (2026-08-25):** this spec is the original design and is
> largely still accurate, but two things below are now superseded — see
> `docs/progress.md` for the current, authoritative state:
> - §2/§6 say "no auth/login for the prototype." That's still true for
>   *real* auth, but a **cosmetic-only** login screen was added afterward
>   (any name/password works, the API itself is still unprotected) as a
>   same-day demo-polish addition, along with branding, summary stat cards,
>   colored status badges, and a live-update indicator. Bounded change, no
>   spec revision was written for it — see git log on `feat/docket-prototype`
>   from commit `1b042fc` onward.
> - §3's watcher design (seed `seen_ids` with the newest EntryID) was
>   revised during live testing against a real, years-old mailbox — the
>   original approach worked but was replaced with a received-time
>   watermark for the same correctness guarantee without an O(n) startup
>   scan. See `docs/outlook-account-setup-troubleshooting.md`.

## 1. Context

TCS iON handles exam-day footage/document handoffs with clients: physical storage
devices (HDDs) and documents are couriered back and forth, each parcel sealed with a
unique **docket number** (a tamper-evident ID — if the docket number on arrival
doesn't match what was sent, the parcel may have been tampered with in transit).
Today, staff manually read client emails announcing dispatch/receipt of a docket,
cross-check the docket number, and update an Excel sheet by hand.

This is one carved-out chunk of a larger automation project the user's manager
assigned. The immediate goal is a **prototype** — extract docket details from a live
email and show the result appear in a simple portal — to demo to the manager and
prove the work can be done in-house rather than relying on an outside team. The demo
needs to look convincing and responsive over being exhaustive or production-hardened.

No real sample docket emails are available yet (manager has been asked to forward
some). The prototype's test/demo email format is a best-guess draft, expected to be
revised once real samples arrive.

## 2. Scope

**In scope for this prototype:**
- Live Outlook inbox watching (COM/MAPI, no UI-click automation)
- Classifying incoming mail as docket-relevant or not
- Extracting 6 fields from a classified email
- Storing records in SQLite
- A responsive read-only web portal showing records, updating live during the demo
- CSV/Excel export of visible records

**Explicitly out of scope (deferred to Phase 2, after manager approval):**
- PostgreSQL, Docker, CI/CD pipeline
- User accounts / role-based login (viewer vs. admin)
- Add / edit / delete of records through the UI
- Docket lifecycle/status states (e.g. dispatched → received → confirmed)
- Admin audit log (who changed what — distinguishing admin-made edits from
  system/automation-made updates)
- Admin presence indicator (which admin is currently active in the portal)
- Excel data migration / ongoing Excel export-sync
- Volume/scale hardening

These Phase 2 items are recorded here so they aren't lost, but none of them are built
as part of this prototype.

## 3. Architecture

Four independently-testable components:

- **Outlook watcher** — polls the Outlook inbox via COM (pywin32), background
  process, no simulated clicks or stolen focus. Polls every ~15 seconds during the
  live demo (configurable back down to ~15 minutes for realistic day-to-day use
  afterward). Tracks the last-seen email by EntryID so it never reprocesses the same
  message twice.
- **Classifier** — decides whether an email is docket-related "his business" or not:
  matches if it contains a docket-number-shaped token (a defined alphanumeric
  pattern) AND at least one contextual keyword (docket / parcel / HDD / exam /
  shipment). Non-matching mail is skipped silently — not stored, not shown, no
  error raised. Intentionally simple and easy to tighten once real email samples
  are available.
- **Extractor** — pulls the 6 target fields from a classified email using
  labeled-line regex/template matching against the drafted sample format (see
  Section 5). Kept as its own module, isolated from classification/storage, so
  swapping in the real email format later is a localized change.
- **API + Portal (FastAPI + SQLite)** — stores extracted records; serves a
  responsive read-only web UI and a CSV/Excel export endpoint.

Data flow: Outlook watcher → classifier → extractor → SQLite → portal UI (browser
polls the API periodically to show new dockets as they arrive, no manual refresh
needed during the demo).

The watcher/classifier/extractor pipeline is read-only with respect to Outlook — it
never sends, replies to, or modifies mail.

## 4. Data model

One table, `dockets`:

| Field | Type | Notes |
|---|---|---|
| id | integer, PK | auto-increment |
| docket_number | text | the tamper-evident ID, extracted |
| client_name | text | extracted |
| direction | text | `sent` / `received` (TCS→client or client→TCS) |
| parcel_type | text | `HDD` / `documents` |
| date | date | date stated in the email; falls back to email received date if not stated |
| exam_name | text | extracted |
| source_email_subject | text | kept for traceability/debugging; not prominently shown in UI |
| received_at | timestamp | when the Outlook watcher picked up the email |

No status/lifecycle field, no client/user table, no auth — matches the scope above.

## 5. Email fetching, classification, and extraction

Since no real docket emails are available yet, the following template is drafted as
the test/demo email format, and is expected to be replaced once real samples are
provided:

```
Subject: Docket Confirmation – DKT-2026-00456

This is to confirm dispatch of the following parcel:
Docket Number: DKT-2026-00456
Exam: B.Tech CSE Semester Exam
Parcel Type: HDD
Direction: Sent to Client
Client: ABC Testing Services
Date: 24-Aug-2026
```

Extraction uses labeled-line regex matching (`Docket Number:\s*(...)`,
`Client:\s*(...)`, etc.) against this template. This is the piece most likely to need
rework once real email formats are known — expected and scoped for after the demo,
not blocking it.

## 6. API + Portal UI

- FastAPI backend, minimal endpoints: list/get dockets, export (CSV/Excel download).
- Frontend: plain responsive HTML/CSS/JS (no framework) — a single page with a
  sortable/searchable table of dockets and an Export button. Responsive layout
  (CSS grid/flex) so it works on mobile, tablet, and desktop.
  - Chosen over Angular/React for the prototype: this is a single view with no
    auth/state complexity, and a framework's build tooling would cost setup time
    without a visible payoff at this scope. Revisit a framework choice in Phase 2
    once the portal has multiple views, roles, and real client-side state
    (add/edit/delete, admin sections, live presence).
- No auth/login for the prototype — local demo only, not exposed externally.
- Live-updating table via periodic polling from the browser (every few seconds) so
  new dockets appear automatically as test emails arrive during the demo.

## 7. Testing approach

- Unit tests for the extractor and classifier against the sample email template,
  plus a couple of deliberately non-matching emails (confirms irrelevant mail is
  correctly ignored).
- Basic API tests (list dockets, export produces a valid file) against a test
  SQLite database.
- The Outlook watcher itself isn't practically unit-testable (depends on a live
  Outlook session) — verified manually via the live demo: send a test email,
  confirm it appears in the portal within the poll interval.

## 8. Phase 2 (recorded, not built now)

- Migrate storage to PostgreSQL; containerize with Docker; set up CI/CD pipeline.
- Role-based user accounts (viewer vs. admin).
- Add / edit / delete of docket records through the UI.
- Docket lifecycle/status states (dispatched → received → footage shared →
  confirmed).
- Admin audit log distinguishing admin-made edits from system/automation-made
  updates.
- Admin presence indicator (which admin is currently active in the portal).
- Excel data migration and/or ongoing Excel export-sync.
- Volume/scale planning based on real docket/email counts.
- Revisit frontend framework choice (e.g. Angular) once the portal has multiple
  views and real client-side state to manage.
- Extraction logic rework once real sample emails are available from the manager.
- If TCS's real mailbox is Microsoft 365/Exchange Online, migrate the fetching
  layer from Outlook COM/MAPI to the Microsoft Graph API (cloud-based, no
  dedicated always-on machine, near-real-time push instead of polling, avoids
  the "program is trying to access your mailbox" security prompt friction on
  locked-down machines). Only the fetching layer changes — extraction, storage,
  and portal logic stay the same.
