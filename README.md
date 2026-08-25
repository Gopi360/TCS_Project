# Docket Tracking Prototype

Prototype that watches an Outlook inbox for docket-related emails, extracts
docket details, and shows them live in a web portal. See
`docs/superpowers/specs/2026-08-24-docket-prototype-design.md` for the full
design and `docs/superpowers/plans/2026-08-25-docket-prototype-plan.md` for
how it was built.

## Setup

```
pip install -r requirements.txt
```

Requires Outlook to be installed and signed in on this machine (the watcher
talks to it via COM/MAPI — no separate credentials needed).

## Running the demo

Two processes run side by side:

1. **API + portal:**
   ```
   uvicorn app.main:app --reload
   ```
   Open `http://127.0.0.1:8000/` in a browser.

2. **Outlook watcher** (in a separate terminal):
   ```
   python -m app.watcher
   ```
   The first time the watcher connects to Outlook, it may trigger a security prompt ("A program is trying to access your mailbox") — click Allow (and consider checking "allow access for N minutes" if offered) or the watcher will appear to hang.

Send a test email matching the format in spec section 5 (subject + labeled
lines for Docket Number / Exam / Parcel Type / Direction / Client / Date).
Within ~15 seconds it should appear in the portal table automatically.

## Running the automated tests

```
pytest
```

Covers the classifier, extractor, storage, and API layers. The Outlook
watcher itself is verified manually (see the plan's Task 6, Step 3) since it
depends on a live Outlook session.

## What's not built yet

Auth/login, add/edit/delete, docket status/lifecycle, admin audit log,
PostgreSQL/Docker/CI, and Excel migration are deferred to Phase 2 — see
spec section 8.
