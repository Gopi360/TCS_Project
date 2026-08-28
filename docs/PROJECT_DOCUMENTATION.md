# Docket Tracking Automation — Project Documentation

**Prepared by:** Supriya Gope (Gopi), Developer — AI & Automation
**Date:** 28 August 2026
**Status:** Prototype complete and demonstrated. Approved to proceed.
**Source code:** https://github.com/Gopi360/TCS_Project.git

---

## How to read this document

| Section | Who it's for |
|---|---|
| 1 – 5 | Management. What the problem is, what has been built, what it does. |
| 6 – 8 | Management + TCS IT. What production looks like and what still has to be built. |
| **9 – 11** | **TCS IT / Information Security.** The approvals, access and network whitelisting being requested, and the direct answer to "is this a third-party application?" |
| 12 – 14 | Both. Risks, dependencies, cost and the summary of asks. |

---

## 1. Executive summary

TCS iON currently tracks courier parcels (HDDs and documents) for exam-day footage
handoffs by **manually reading client emails and typing the details into an Excel
sheet**. Each parcel carries a unique tamper-evident **docket number** that has to be
cross-checked by hand on both dispatch and receipt.

A working prototype has been built **in-house** that removes the manual step
entirely. It watches a mailbox, automatically recognises docket-related emails,
extracts the parcel details, stores them in a database, and shows them in a live web
portal that anyone on the team can open in a browser.

The prototype has been **built, tested and verified end-to-end against a real
mailbox**. It was demonstrated to management on 25 August 2026 and approved.

**Key point for the TCS team:** this is **not a purchased third-party product**.
It is software written in-house using free, standard, open-source components. There
is **no external vendor, no subscription, and no exam data sent to any outside
service.** See Section 10 for the detailed answer.

---

## 2. The problem today

| Step | How it works now | Issue |
|---|---|---|
| Client emails a dispatch/receipt notice | Staff read it manually | Easy to miss in a busy inbox |
| Docket number cross-checked | Read off the email by eye | Human transcription error on a tamper-evident ID |
| Record updated | Typed into an Excel sheet by hand | Slow, single file, no history of who changed what |
| Someone needs the status | Ask the person holding the sheet | No shared, live view |

The docket number is a **security control** — if the number on arrival does not match
what was dispatched, the parcel may have been tampered with in transit. Checking it
by hand is the weakest link in that control.

---

## 3. What the prototype does today

1. **Watches the mailbox** in the background — silently, with no interference to the
   user's machine. It only *reads* mail; it never sends, replies to, deletes or
   modifies anything.
2. **Recognises docket emails automatically.** An email is treated as relevant only
   if it contains both a docket-number-shaped ID *and* a supporting keyword
   (docket / parcel / HDD / exam / shipment). Everything else is ignored silently.
3. **Extracts six fields** from each matching email:
   docket number, client name, direction (sent / received), parcel type
   (HDD / documents), date, and exam name.
   It also keeps the source email subject and a pickup timestamp for traceability.
4. **Stores the record** in a database.
5. **Displays it live in a web portal** — a searchable table that refreshes on its
   own, summary cards (total dockets / sent today / received today / HDD vs
   documents), colour-coded status badges, and a **one-click export to CSV/Excel**
   so the existing Excel workflow is not broken during the transition.

### Verification status

- **13 automated tests, all passing** — covering the email classifier, the field
  extractor, the database layer and the API.
- **Live end-to-end verification** against a real mailbox: a test email was sent
  and appeared correctly in the portal, with every one of the six extracted fields
  confirmed accurate.

> **Please note (stated for transparency to IT):** the portal currently shows a
> login screen, but in this prototype it is **a visual mock-up only** — any name and
> password is accepted, and the API behind it is unprotected. It exists to show what
> the finished product will look like. **Real authentication is a Phase 2 item**
> (Section 8) and is a prerequisite before this is exposed to any user other than the
> developer. It is stated here deliberately so it is never mistaken for a working
> security control.

---

## 4. How it works

```
   Mailbox                Automation service                    Users
 +-----------+        +---------------------------+        +--------------+
 |  Docket   |        | 1. Reader   (read-only)   |        | TCS SOE      |
 |  emails   | -----> | 2. Classifier             |        | Windows      |
 |  from     |        | 3. Extractor (6 fields)   |        | desktop      |
 |  clients  |        | 4. Database               |        | browser      |
 +-----------+        | 5. Web portal + API       | <----> |              |
                      +---------------------------+        +--------------+
                                                            (view / search /
                                                             export to Excel)
```

The pipeline is deliberately split into four independent parts. This matters for one
practical reason: **when the real TCS email format is known, only the Extractor
changes.** The reader, database and portal are untouched. The same is true of the
mailbox connection — swapping how mail is fetched (Section 7) changes one component
only.

---

## 5. Technology used in the prototype

Everything below is free, open-source and industry-standard. Nothing here is a
commercial product, a SaaS subscription, or a vendor tool.

| Component | Technology | Version used | Licence | Cost |
|---|---|---|---|---|
| Language | Python | 3.12.5 | PSF License | Free |
| Web framework / API | FastAPI | 0.141.1 | MIT | Free |
| Web server | Uvicorn | 0.52.4 | BSD-3-Clause | Free |
| Data validation | Pydantic | 2.13.4 | MIT | Free |
| HTTP / async layer | Starlette, h11, anyio | 1.6.0, 0.16.0, 4.14.2 | BSD-3-Clause / MIT | Free |
| Database (prototype) | SQLite | bundled with Python | Public Domain | Free |
| Mailbox access (prototype only) | pywin32 (Outlook COM/MAPI) | 312 | PSF / BSD | Free |
| Testing | pytest, httpx | 9.1.1, 0.28.1 | MIT, BSD-3-Clause | Free |
| Front end | Plain HTML, CSS, JavaScript | — | — | Free |
| Source control | Git / GitHub | — | — | Free |

**Notes for IT review:**

- The front end uses **no JavaScript framework and no external CDN**. There are no
  third-party scripts, trackers, analytics or web fonts loaded from the internet. The
  portal is entirely self-contained.
- All Python packages listed come from **PyPI**, the standard public Python package
  index, and are among the most widely used packages in the ecosystem. A fully
  pinned dependency list can be supplied for internal mirror / artifact-repository
  approval if TCS requires packages to be sourced internally.
- **In the current prototype, no data leaves the machine it runs on.** The database
  is a local file and the portal is served on localhost only.

### How mail is read today, and why

The prototype reads the mailbox through the **Outlook desktop application's official
programming interface (COM/MAPI)**. Two points are worth stating explicitly:

- It uses **no screen-clicking or keystroke automation.** This was a deliberate
  design constraint. The service talks to Outlook's object model directly, so it
  never steals focus, moves the mouse, or interferes with the user's machine.
- It uses **no separate credentials.** It reads whatever mailbox Outlook is already
  signed in to, under the logged-in user's own permissions.

**This approach works for the prototype but does not survive the move to cloud
hosting — see Section 7.**

---

## 6. Where this needs to run in production

Confirmed requirements:

- The **portal is opened from TCS SOE Windows desktops**, in a browser.
- The **system itself is hosted in the cloud** — most likely **AWS**, in line with
  other TCS iON tooling (GCP or Azure are equally viable).

That combination has one important consequence, covered next.

---

## 7. The one architectural change production requires

**The prototype reads mail through the Outlook desktop app. A cloud server has no
Outlook desktop app installed.** So the mailbox connection has to change. Since TCS
uses **Microsoft 365**, the correct replacement is the **Microsoft Graph API** —
Microsoft's own official, supported API for accessing Microsoft 365 mailboxes.

Only the mail-fetching component changes. Classification, extraction, storage and the
portal are unaffected.

### Options considered

**Option A — Microsoft Graph API (recommended)**

| Pros | Cons |
|---|---|
| Microsoft's own first-party, supported API — not a third-party tool | Requires an Entra ID (Azure AD) app registration and **tenant admin consent** |
| Works from any cloud host; no Windows machine or Outlook install needed | Needs a one-time approval step from TCS IT (Section 9) |
| Near-real-time push notifications instead of polling | |
| Access can be **restricted to a single specific mailbox** | |
| Credentials held in the cloud secret manager; no user password ever used | |
| No "a program is trying to access your mailbox" prompts | |

**Option B — IMAP against Microsoft 365**

| Pros | Cons |
|---|---|
| Simpler to implement | Microsoft is progressively restricting and disabling basic IMAP access |
| Also works from a Linux / cloud host | Still requires OAuth and an app registration — so it removes almost none of the approval effort |
| | No push notifications; polling only |

**Option C — Keep Outlook COM/MAPI on a dedicated always-on Windows VM inside TCS**

| Pros | Cons |
|---|---|
| **Zero code change — today's prototype runs as-is** | Needs a Windows VM that is always powered on and logged in |
| No Entra ID app registration or admin consent needed | Requires an Outlook desktop install and a configured mail profile |
| Everything stays inside the TCS network | Fragile — a Windows update, reboot or session logout stops collection silently |
| Fastest possible route if cloud approval takes time | Contradicts the agreed cloud-hosting direction |

**Recommendation: Option A (Microsoft Graph API).** It is the only one of the three
that is both cloud-native and durable. Option C is offered as an **interim fallback**
if the Entra ID approval in Section 9 is likely to take significant time — it would
let the system run inside TCS immediately while the cloud approvals proceed.

---

## 8. Phase 2 — what still has to be built

The prototype proves feasibility. The following are **known, scoped, and deliberately
not built yet**, pending this approval.

### 8.1 Required before any real use

| # | Item | Why it matters |
|---|---|---|
| 1 | **Migrate mail fetching to Microsoft Graph API** | Prerequisite for cloud hosting (Section 7) |
| 2 | **Real authentication with TCS SSO** | Today's login is cosmetic. Staff should sign in with existing TCS credentials via Entra ID — no new passwords to manage |
| 3 | **Role-based access (viewer vs. admin)** | Most staff view; only admins edit |
| 4 | **Rework extraction for the real email format** | The current format is a best-guess template — **real sample emails are needed** (Section 9.7) |
| 5 | **Move from SQLite to PostgreSQL** | SQLite is a single local file — correct for a prototype, not for a multi-user hosted system |
| 6 | **HTTPS / TLS on the portal** | Required before anything is exposed beyond localhost |

### 8.2 Functional features

| # | Item |
|---|---|
| 7 | Add / edit / delete docket records through the portal |
| 8 | Docket lifecycle status (dispatched → in transit → received → footage shared → confirmed) |
| 9 | **Automatic mismatch alerting** — flag when a docket number received does not match what was dispatched (this is the actual tamper-detection value) |
| 10 | Admin audit log — who changed what, and separating human edits from automated updates |
| 11 | Admin presence indicator — which admin is currently working in the portal |
| 12 | Migration of the existing Excel data into the system, plus ongoing Excel export-sync during the transition period |

### 8.3 Engineering / operations

| # | Item |
|---|---|
| 13 | Docker containerisation |
| 14 | CI/CD pipeline (automated tests and deployment) |
| 15 | Centralised logging, monitoring and failure alerting (e.g. alert if mail collection stops) |
| 16 | Backup and retention policy for the database |
| 17 | Volume / scale sizing once real docket and email volumes are known |
| 18 | Revisit the front-end framework (e.g. Angular / React) once the portal has multiple views and roles |

---

## 9. What we need from TCS — access, approvals and whitelisting

**This is the section the TCS team is being asked to review.**

### 9.1 Microsoft 365 / Entra ID (Azure AD) — required for mail access

| # | Request | Detail |
|---|---|---|
| A1 | **An app registration** in the TCS Entra ID tenant | Single-tenant. This is the standard, Microsoft-supported way for an internal application to read a mailbox |
| A2 | **Graph API permission `Mail.Read` (Application)** with **tenant admin consent** | Read-only. No send, no write and no delete permission is requested |
| A3 | **Access scoped to ONE mailbox only**, via an `ApplicationAccessPolicy` | Important: this restricts the application so it can read **only the designated docket mailbox** — not any other mailbox in the tenant. We are explicitly asking for this restriction |
| A4 | **A dedicated shared mailbox** for docket emails (e.g. `dockets@...`) | Cleaner than watching an individual's personal mailbox, and survives staff changes |
| A5 | **A client secret or certificate**, plus TCS's expiry / rotation policy | To be stored in the cloud secret manager, never in source code |

### 9.2 Entra ID — required for portal sign-in (Phase 2)

| # | Request | Detail |
|---|---|---|
| B1 | A second app registration for **SSO (OIDC or SAML)** | So staff sign in with their existing TCS credentials. No new user directory, no separate passwords |
| B2 | An **AD security group** for portal admins vs. viewers | Drives role-based access |

### 9.3 Network / firewall — outbound from the hosting environment

| # | Destination | Port | Purpose |
|---|---|---|---|
| C1 | `login.microsoftonline.com` | 443 (HTTPS) | Microsoft authentication |
| C2 | `graph.microsoft.com` | 443 (HTTPS) | Reading the mailbox |

No inbound connection to Microsoft 365 is required. No other outbound internet access
is needed by the running application.

### 9.4 SOE desktop / proxy — required for users to open the portal

| # | Request | Detail |
|---|---|---|
| D1 | **The portal URL allowlisted** in the SOE browser proxy / firewall | Users must be able to reach the portal from a standard TCS SOE machine |
| D2 | An **internal DNS name and TLS certificate** for the portal | e.g. `dockets.internal.tcs...`, served over HTTPS |
| D3 | Confirmation that a **modern browser** (Edge / Chrome, current version) is available on SOE | The portal is standard HTML/CSS/JavaScript |

**No software installation is required on any SOE desktop.** No plugin, no
extension, no local agent, no administrator rights. Users only open a URL in the
browser they already have.

### 9.5 Cloud hosting (AWS assumed; GCP / Azure equivalents available)

| # | Request | Detail |
|---|---|---|
| E1 | A **cloud account / project and VPC** to deploy into | |
| E2 | **Region confirmation — data residency** | Likely `ap-south-1` (Mumbai). Needs an explicit decision, as this determines where exam-related data physically resides |
| E3 | **Compute** — container service (ECS Fargate / Cloud Run) or a small VM | |
| E4 | **Managed PostgreSQL** (RDS / Cloud SQL) | |
| E5 | **Secret manager** access (AWS Secrets Manager or equivalent) | For the Entra ID client secret |
| E6 | **Logging / monitoring** (CloudWatch or equivalent) | |
| E7 | Whether deployment must go through an **existing TCS iON cloud landing zone or approval process** | Please advise — we will follow whatever the standard path is |

### 9.6 Software supply chain

| # | Request | Detail |
|---|---|---|
| F1 | Confirmation of whether Python packages may be installed from **public PyPI**, or must come from an **internal mirror / artifact repository** | A fully pinned dependency list will be supplied either way |
| F2 | Whether a **security / dependency scan (SCA)** is required before deployment, and which tool | We will run it as part of the pipeline |
| F3 | Whether **GitHub** is acceptable for source control, or the code must live on a TCS-internal Git server | Currently on GitHub; can be moved |

### 9.7 Information / data

| # | Request | Detail |
|---|---|---|
| G1 | **Real sample docket emails** — several, covering both dispatch and receipt, and more than one client | **This is the single most important blocker.** Extraction accuracy depends entirely on the real format |
| G2 | The **data classification** of docket metadata (docket number, client name, exam name, dates) | Determines encryption, retention and residency obligations |
| G3 | **Retention policy** — how long records must be kept | |
| G4 | The **existing Excel sheet** currently in use | For data migration, and to confirm the field list is complete |

---

## 10. Is this a third-party application?

**No.** Stated plainly, because this is the question raised:

| Question | Answer |
|---|---|
| Is this a product bought from an outside vendor? | **No.** It is written in-house. |
| Is there a vendor, licence fee or subscription? | **No.** Every component is free and open-source (Section 5). |
| Is any TCS data sent to an external company or SaaS service? | **No.** Data flows only between TCS's own Microsoft 365 tenant and TCS's own cloud account. |
| Does it use any AI / LLM or external API that data is sent to? | **No.** Classification and extraction use ordinary pattern matching. There is no AI service and no external API call carrying TCS data. |
| Are third-party *libraries* used? | **Yes** — standard open-source Python libraries, the same ones used in essentially every modern Python application. They run inside our own environment; they are not external services. |
| Does it require software installed on SOE desktops? | **No.** Browser access only. |
| Does it need elevated rights on any user machine? | **No.** |
| What does it access in Microsoft 365? | **Read-only access to one designated mailbox** (Section 9.1). Nothing else. |
| Can it send, delete or alter email? | **No.** No write permission is requested and none is used. |

The only externally-hosted things involved are **Microsoft 365 (already TCS's own)**
and **the TCS cloud account (also TCS's own)**.

---

## 11. Security and data handling

| Area | Prototype today | Production (Phase 2) |
|---|---|---|
| Mailbox access | Read-only via the signed-in Outlook profile | Read-only Graph API, scoped to a single mailbox |
| Credentials | None used | Client secret / certificate in the cloud secret manager, never in code or Git |
| Portal authentication | **Cosmetic only — not a security control** | TCS SSO via Entra ID, with viewer / admin roles |
| Transport | localhost only | HTTPS / TLS |
| Data at rest | Local SQLite file | Managed PostgreSQL with encryption at rest |
| Data in the repository | No mail content, no database file and no credentials are committed to Git | Same, enforced by the pipeline |
| Audit trail | Source email subject + pickup timestamp per record | Full audit log of who changed what |
| Email content stored | Only the six extracted fields plus the subject line — **full email bodies and attachments are never stored** | Same |

---

## 12. Risks and dependencies

| # | Risk / dependency | Impact | Mitigation |
|---|---|---|---|
| R1 | **No real sample docket emails yet.** The current extraction template is a best guess | **High** — extraction accuracy is unknown until real formats are seen | Requested as item G1. Extraction is isolated in one module, so rework is contained and quick |
| R2 | **Entra ID app registration and admin consent not yet approved** | **High** — blocks the entire cloud path | This document is the request. Option C (Section 7) is an interim fallback |
| R3 | **No TCS mailbox access for the developer yet** | Medium — all testing so far used a personal mailbox as a stand-in | Requested as item A4 |
| R4 | **Client email formats may vary between clients, or change over time** | Medium — a format change could silently stop extraction | Build in alerting when a docket-shaped email is seen but fields fail to extract, so nothing fails silently |
| R5 | Cloud region / data residency not yet decided | Medium — may force rework if decided late | Requested as item E2 |
| R6 | **The prototype's login is cosmetic** | High **if** the prototype were exposed to users as-is | Explicitly flagged in Sections 3 and 11. Real authentication is Phase 2 item #2 and must land before any real user access |
| R7 | Existing Excel data volume and quality unknown | Low–Medium | Requested as item G4 |
| R8 | TCS may require an internal package mirror or Git server | Low | Straightforward to accommodate; asked as F1 / F3 |

---

## 13. Cost summary

| Item | Cost |
|---|---|
| All software, libraries and frameworks used | **Zero — free and open source** (Section 5) |
| Microsoft Graph API access | **Zero — included in existing Microsoft 365 licensing.** No additional Microsoft licence is required |
| Development | In-house, no external vendor cost |
| Cloud hosting | The **only** recurring cost — a small container service, a small managed PostgreSQL instance, and logging. Sizing can be estimated once volumes (R7) and the target region (E2) are confirmed |

There is **no software licence cost and no vendor cost** in this project.

---

## 14. Summary of what is being asked

1. **Approve the direction** — cloud-hosted, mail read via Microsoft Graph API,
   portal accessed from SOE desktops through the browser.
2. **Action the access requests in Section 9** — principally the Entra ID app
   registration with read-only, single-mailbox scope (9.1), and the network / proxy
   whitelisting (9.3, 9.4).
3. **Provide real sample docket emails and the current Excel sheet** (9.7) — this is
   the main functional blocker.
4. **Confirm the cloud landing zone, region and any internal security-review process**
   we should follow (9.5, 9.6).

Once 9.1 and 9.7 are in place, Phase 2 development can begin immediately.

---

*Appendix: the full technical design, build history and a troubleshooting log are in
the project repository under `docs/`.*
