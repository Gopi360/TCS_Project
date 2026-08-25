# Docket Tracking Prototype

Prototype that watches an Outlook inbox for docket-related emails, extracts
docket details, and shows them live in a web portal. See
`docs/superpowers/specs/2026-08-24-docket-prototype-design.md` for the full
design and `docs/superpowers/plans/2026-08-25-docket-prototype-plan.md` for
how it was built.

## Setup

```
python -m pip install -r requirements.txt
```
(Using `python -m pip` rather than plain `pip` avoids the same kind of
PATH issue noted below for `uvicorn`/`pytest`.)

Requires **Classic Outlook** (the desktop app registered with Windows' MAPI
subsystem — not the "New Outlook" app) to be installed on this machine, with
a mail profile already set up and selected as the default. The watcher talks
to it via COM/MAPI, so it uses whatever account that default profile has —
no separate credentials are given to the script itself.

If Outlook prompts you through an account setup wizard when the watcher
first runs, or `Control Panel → Mail` shows no profiles even though you use
Outlook daily, see
[`docs/outlook-account-setup-troubleshooting.md`](docs/outlook-account-setup-troubleshooting.md)
— you're very likely using New Outlook day-to-day, which Classic Outlook
COM automation can't see.

## Running the demo

You need **2 terminals**, both opened in this project folder
(`E:\TCS PROJECT`). Leave both running for the whole demo — closing either
one stops that half of the app.

**Terminal 1 — API + portal:**
```
python -m uvicorn app.main:app
```
(Using `python -m uvicorn` instead of plain `uvicorn` avoids "not
recognized" errors when `pip install --user` put uvicorn's own command
somewhere not on your PATH — this way Python finds it directly.)
Leave it running, then open `http://127.0.0.1:8000/` in a browser. You'll
see a **DocketTrack** login screen — type any name and any password and
click **Sign In** (this login is cosmetic only, for how the demo looks; it
doesn't guard anything real — see "What's not built yet").

Don't add `--reload` for the actual demo run — it restarts the server
whenever a project file changes, which can drop the portal's live
connection mid-demo. It's only useful while actively editing code.

**Terminal 2 — Outlook watcher:**
```
python -m app.watcher
```
(Already uses `python -m`, so no PATH issue here.)
The first time it connects to Outlook, it may trigger a security prompt
("A program is trying to access your mailbox") — click **Allow** (and tick
"allow access for N minutes" if offered), or the watcher will appear to
hang until you do.

If you're instead launching this command through some automated/background
process rather than typing it into your own terminal, use
`python -u -m app.watcher` — the `-u` prevents Python from silently
buffering the output so it looks stuck when it isn't. Typed directly into
your own terminal window, plain `python -m app.watcher` is fine.

**Then, to test it live:** send a test email matching the format in spec
section 5 (subject + labeled lines for Docket Number / Exam / Parcel Type /
Direction / Client / Date). It should appear in the portal table within
~15 seconds of Outlook actually receiving it — but Outlook syncs Gmail on
its own schedule, separate from the watcher's poll interval, so if it's
taking a while press **F9** in Outlook (Send/Receive All Folders) to force
an immediate check.

If the watcher sits silent for a long time on a real (not brand new)
mailbox, or something about Outlook's setup looks off, see
[`docs/outlook-account-setup-troubleshooting.md`](docs/outlook-account-setup-troubleshooting.md)
— it covers four real issues hit getting this running, including that one.

## Running the automated tests

```
python -m pytest
```
(Same reasoning as above — plain `pytest` may not be on PATH depending on
how it was installed.)

Covers the classifier, extractor, storage, and API layers. The Outlook
watcher itself is verified manually (see the plan's Task 6, Step 3) since it
depends on a live Outlook session.

## What's not built yet

The portal has a login screen, but it's **cosmetic only** — any name and
password gets you in, and the API underneath has no real protection. Real
authentication, add/edit/delete, docket status/lifecycle, an admin audit
log, PostgreSQL/Docker/CI, and Excel migration are all deferred to Phase 2
— see spec section 8.
