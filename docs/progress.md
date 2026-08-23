# TCS iON Docket Tracking Automation — Brainstorm Progress

> Status: mid-brainstorm, paused by user request. Resume from "Open questions still to ask" below.

## Context

TCS iON handles exam-day footage handoffs with clients: physical storage devices (HDDs)
and documents are couriered back and forth, each parcel sealed with a unique **docket
number** (a tamper-evident ID — if the docket number on arrival doesn't match what was
mailed, the parcel may have been tampered with in transit). Today, staff manually read
client emails announcing dispatch/receipt of a docket, cross-check the docket number,
and update an Excel sheet by hand. The user's manager wants this automated, with a
portal so others can view records and admins can update them.

This is one carved-out chunk of a larger project the user's manager assigned; the user
has already decomposed the bigger project and this is the first piece being tackled.

**Immediate near-term goal (separate from full system):** a **prototype** to show the
manager — extract docket info from an email and show it stored/visible in a simple
portal. Purpose is to prove feasibility in-house (so the manager doesn't need to rely
on an outside vendor/team), not to be production-ready yet.

## Domain facts established

- **1 docket number = 1 physical parcel.** It's a unique seal/tracking ID for that
  specific shipment, not per-transaction-type — used to detect tampering in transit.
- Either party (TCS → client, or client → TCS) can be the sender of a parcel. The
  sender always follows up with a formal email stating the docket number for what
  they just shipped/received/shared.
- Verification = matching the docket number stated in the email against the docket
  number on the physical parcel (or against the expected record).
- TCS's real mail system runs on **Outlook** (desktop client). Exact backend (Microsoft
  365/Exchange Online vs on-prem Exchange) not yet confirmed.
- For the prototype, the user will add their **Gmail account into Outlook** (so Outlook
  is the unified interface) and demo against that, since real TCS mailbox access isn't
  available yet.

## Decisions made so far

- **Email fetching approach (prototype and initial production): COM/MAPI automation of
  the Outlook desktop app**, not UI-click automation. This talks directly to Outlook's
  object model (same interface VBA macros / Power Automate Desktop use) to read the
  Inbox in the background — no simulated clicks, no stealing focus. Runs as a silent
  poller (~every 15 min) checking for new relevant mail.
  - **Why chosen:** user explicitly does not want click-based UI automation (would
    interfere with their own use of the laptop). COM/MAPI polling satisfies "check
    every 15 min in the background, update the system, I find out later when I check
    the portal."
  - **Known cons, discussed and accepted for now:**
    1. Windows + Outlook-desktop only, no Linux/cloud server support.
    2. Requires the host machine to stay on and logged into the target mailbox —
       not a true 24/7 service without a dedicated always-on machine/VM.
    3. Outlook may throw "a program is trying to access your mailbox" security
       prompts on locked-down corporate machines — likely friction point when
       pointed at a real TCS mailbox; may need IT to whitelist.
    4. Not officially supported by Microsoft for unattended/long-running use —
       interactive automation only, per Microsoft's own guidance; could occasionally
       hang or throw a modal.
    5. Poll-based (~15 min), not instant push — acceptable for this use case.
    6. Single point of failure if scaled to be the org-wide system on one desktop.
  - **Migration path flagged for later:** if TCS's real mailbox is Microsoft
    365/Exchange Online, production version should migrate the fetching layer to
    **Microsoft Graph API** (cloud-based, no dedicated machine needed, no security
    prompt issue, near-real-time via push notifications instead of polling). Only the
    fetching layer would need to change — not the extraction/storage/portal logic.

## Open questions still to ask (resume here)

1. What are the exact fields to extract from an email for the prototype (docket
   number, sender/client identity, direction — sent/received/shared, parcel type —
   HDD vs documents)? Confirm the demo email format/template the user will share.
2. What should store the extracted records for the prototype — simple file (SQLite/
   CSV) is likely enough — and what should the minimal portal UI show (a table/list
   view is probably sufficient for a first demo)?
3. Tech stack preference for the prototype portal (e.g., Python backend given the
   Outlook COM piece likely needs Python + pywin32 anyway) — need to decide
   frontend approach (lightweight vs. closer to eventual production stack).
4. Full docket lifecycle / status states for the eventual full system (e.g.,
   dispatched → received → footage shared → confirmed) — not yet fully mapped.
5. Roles/permissions for the eventual portal — "others can view, admins can update" —
   need specifics on how many roles and what each can do.
6. Volume/scale expectations (dockets or emails per day/month) for the real system.
7. Whether existing Excel data needs to be migrated in, and whether Excel
   export/sync should remain supported for the real system.
8. Whether demo/sample client emails will be shared to nail down parsing approach
   (regex/template vs. more flexible NLP-based extraction).

## Next steps once resumed

- Continue asking the open questions above (one at a time, per brainstorming process).
- Propose 2-3 approaches for the prototype's storage + portal layer once scope is clear.
- Present short design, get approval, then move to implementation (prototype is likely
  small enough to build directly rather than needing a full separate spec doc — revisit
  this classification once scope of the *full* system is clearer).
