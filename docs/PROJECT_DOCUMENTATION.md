# Docket Tracking Automation — Project Documentation

**Prepared by:** Supriya Gope (Gopi), Developer — AI & Automation
**Date:** 28 August 2026
**Status:** Prototype complete and demonstrated. Approved to proceed.
**Source code:** https://github.com/Gopi360/TCS_Project.git

---

## Contents

| # | Section |
|---|---|
| 1 | Executive summary |
| 2 | The problem today |
| 3 | What the prototype does today |
| 4 | How it works |
| 5 | Technology used in the prototype |
| 6 | Where this could run — hosting approaches proposed |
| 7 | How the system reads mail — approaches |
| 8 | Phase 2 — what still has to be built |
| 9 | What we need from TCS — access, approvals and whitelisting |
| 10 | Is this a third-party application? |
| 11 | Security and data handling |
| 12 | Risks and dependencies |
| 13 | Cost summary |
| 14 | Summary of what is being asked |

*Sections 1–8 cover the project and what is proposed. Sections 9–11 are the ones
addressed to TCS IT / Information Security.*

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
| *Code editor / IDE (not part of the delivered system)* | *Antigravity (Google) — agentic IDE* | — | Vendor tool | *No cost to TCS — see below and Section 13* |
| *Development assistant (not part of the delivered system)* | *Claude Code (Anthropic), Max 5x* | — | Commercial subscription | *Paid personally by the developer — see below and Section 13* |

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

### Development tooling — AI-assisted development

**Disclosed explicitly, because it is a fair question for a security review.**

This project was developed using two AI-assisted development tools, both on the
developer's own machine and at **no cost to TCS** to date:

| Tool | What it is | How it was used |
|---|---|---|
| **Antigravity** (Google) | An agentic IDE — a code editor with AI assistance built in | The code editor this project was written in |
| **Claude Code** (Anthropic) | An AI coding assistant, currently on a **Claude Max 5x** subscription **paid for personally by the developer** | Writing, reviewing and testing the source code, and producing this documentation |

The critical distinction for TCS IT:

| Point | What it means |
|---|---|
| **These are development tools** | They assist in writing, reviewing and testing the source code — the same category as any IDE, a linter, or GitHub Copilot. They run on the developer's machine, at development time only. |
| **Neither is a component of the running system** | The delivered application contains **no AI or LLM of any kind**. It does not call Anthropic, Google, or any AI service at runtime. Classification and extraction are ordinary deterministic pattern matching. |
| **No TCS data is involved** | No TCS mail, docket records, credentials or production data have been or will be shared with any AI service. Development and testing to date have used a personal mailbox and synthetic sample emails only. |

All code produced is reviewed by the developer, is covered by the automated test
suite (Section 3), and is held in version control where every change is attributable
and auditable.

**Going forward:** these tools materially accelerate delivery on this project, and
**a TCS-provided Claude Code licence (Max 5x tier) is requested for Phase 2** — see
Section 9.6, item F4. We also ask TCS to **confirm its policy on AI-assisted
development tooling generally**, including which tools are approved for use on TCS
code. If the policy does not permit them, please say so and development will continue
without them; this affects delivery speed only, not what can be built or how the
finished system works.

### How mail is read today, and why

The prototype reads the mailbox through the **Outlook desktop application's official
programming interface (COM/MAPI)**. Two points are worth stating explicitly:

- It uses **no screen-clicking or keystroke automation.** This was a deliberate
  design constraint. The service talks to Outlook's object model directly, so it
  never steals focus, moves the mouse, or interferes with the user's machine.
- It uses **no separate credentials.** It reads whatever mailbox Outlook is already
  signed in to, under the logged-in user's own permissions.

**This approach works for the prototype, and would continue to work unchanged if the
system is hosted on a Windows machine inside TCS. If it is hosted on a cloud or Linux
server instead, the mail connection has to change — see Sections 6 and 7.**

---

## 6. Where this could run — hosting approaches proposed

**Nothing in this section is decided.** The TCS environment and its approval process
are not yet known to us, so what follows is **what is being proposed**, with the
trade-offs of each route, for the TCS team to choose from. Two questions need
answering before Phase 2 can start:

> **Q1 — Which mail platform hosts the mailbox this will watch?**
> Microsoft 365 / Exchange Online, on-premises Exchange, or something else.
> *This decides how the system reads mail (Section 7).*
>
> **Q2 — Where should the system itself be hosted?**
> A cloud account (AWS, Azure or GCP), or a server / VM inside the TCS network.
> *This decides the deployment approach (below).*

**One thing is fixed regardless of the answers:** the **portal is opened from TCS SOE
Windows desktops, in a browser**, and **no software is installed on any desktop**
under any of these approaches.

### Approach H1 — Cloud hosting (AWS, Azure or GCP)

| Pros | Cons |
|---|---|
| Always-on; no dependency on anyone's desktop being logged in | Requires a cloud account, VPC and whatever landing-zone / approval process TCS mandates |
| Scales and is backed up by the platform | Exam-related data resides in a cloud region — needs a **data-residency decision** (Section 9.5, E2) |
| Standard managed database, secrets and logging come built in | Likely the longest approval path |
| Reachable from SOE desktops over the internal network / VPN | Cannot use the current Outlook-based mail reader — see Section 7 |
| Matches other TCS iON tooling if AWS is already in use | |

*If this route is chosen, **AWS** would be the natural pick if TCS iON already uses it
elsewhere; Azure has the advantage of sitting in the same tenant as Microsoft 365.*

### Approach H2 — A server or VM inside the TCS network (Linux)

| Pros | Cons |
|---|---|
| All data stays inside TCS infrastructure — no residency question at all | Needs an internally provisioned, maintained, always-on server |
| Usually a shorter security-approval path than public cloud | Backups, patching and monitoring become TCS's responsibility rather than a managed service's |
| Reachable directly from SOE desktops | Also cannot use the current Outlook-based mail reader — see Section 7 |

### Approach H3 — An always-on Windows VM inside TCS, with Outlook installed

| Pros | Cons |
|---|---|
| **Zero code change — today's prototype runs exactly as it is** | Needs a Windows VM that is always powered on **and logged in** |
| No Entra ID app registration or admin consent needed at all | Requires an Outlook desktop install and a configured mail profile |
| Everything stays inside the TCS network | Fragile — a Windows update, reboot or session logout stops collection silently |
| **Fastest possible route** — could be running within days | Not a durable long-term production design |

### Recommendation

**H1 or H2 for the long term** — whichever fits TCS's security posture better. Both
are proper always-on server deployments, and the application code is identical for
either; only the mail-access approach changes (Section 7).

**H3 as an optional interim step.** If the approvals for H1/H2 will take time, H3 can
run the system inside TCS almost immediately, using today's code unchanged, while the
longer approvals proceed in parallel. It is offered as a way to deliver value early,
not as the end state.

---

## 7. How the system reads mail — approaches

The prototype reads mail through the **Outlook desktop application**. That works only
on a Windows machine with Outlook installed and signed in — so **it survives only
under Approach H3.** Under H1 or H2 (a cloud or Linux server, with no Outlook
desktop), the mail connection must change.

**Only the mail-reading component changes.** Classification, extraction, storage and
the portal are identical under every approach below. This is why the system was built
in separate parts.

### Approach M1 — Microsoft Graph API *(if the mailbox is on Microsoft 365)*

| Pros | Cons |
|---|---|
| Microsoft's own first-party, supported API — not a third-party tool | Requires an Entra ID (Azure AD) app registration and **tenant admin consent** |
| Works from any host — cloud or internal Linux server | Needs a one-time approval step from TCS IT (Section 9.1) |
| Near-real-time push notifications instead of polling | |
| Access can be **restricted to one single named mailbox** | |
| Credentials held in a secret manager; no user password ever used | |
| No "a program is trying to access your mailbox" desktop prompts | |

### Approach M2 — Exchange Web Services (EWS) *(if the mailbox is on-premises Exchange)*

| Pros | Cons |
|---|---|
| Works with on-premises Exchange, where Graph does not apply | Microsoft considers EWS legacy and is steering new work to Graph |
| Everything stays inside the TCS network | Still needs a service account and an access grant from the Exchange administrators |
| Works from a Linux / internal server | |

### Approach M3 — IMAP

| Pros | Cons |
|---|---|
| Simplest to implement; works with almost any mail platform | On Microsoft 365, Microsoft is progressively restricting and disabling basic IMAP access |
| Works from any host | On Microsoft 365 it still needs OAuth and an app registration — removing almost none of the approval effort |
| | No push notifications; polling only |

### Approach M4 — Outlook COM/MAPI *(what the prototype uses today)*

| Pros | Cons |
|---|---|
| **Already built, tested and working** | Only possible on a Windows machine with Outlook desktop installed and logged in |
| No app registration, no admin consent, no service account | Rules out cloud and Linux hosting entirely |
| Uses the signed-in user's own mailbox permissions — no separate credentials | Silently stops if the session logs out or Windows reboots |

### Which approach works with which hosting

| | H1 Cloud | H2 Internal Linux server | H3 Internal Windows VM |
|---|---|---|---|
| **M1 Graph API** (Microsoft 365) | Yes — recommended | Yes — recommended | Yes |
| **M2 EWS** (on-prem Exchange) | Possible | Yes | Yes |
| **M3 IMAP** | Yes | Yes | Yes |
| **M4 Outlook COM** (today's code) | **No** | **No** | Yes — no code change |

### Recommendation

**If the mailbox is on Microsoft 365 — Approach M1 (Graph API), on H1 or H2.** It is
Microsoft's own supported route, it is the only one that allows access to be locked
to a single named mailbox, and it works from any host. This is the combination
Section 9.1 requests access for.

**If the mailbox is on-premises Exchange — Approach M2 (EWS), on H2.**

**Please confirm Q1 and Q2 in Section 6**, and the access request in Section 9.1 can
be narrowed to exactly what that combination needs.

---

## 8. Phase 2 — what still has to be built

The prototype proves feasibility. The following are **known, scoped, and deliberately
not built yet**, pending this approval.

### 8.1 Required before any real use

| # | Item | Why it matters |
|---|---|---|
| 1 | **Change the mail-fetching layer to match the chosen platform** (Microsoft Graph API, EWS or IMAP) | Required for cloud or Linux hosting. **Not needed at all** if a Windows VM with Outlook is chosen (Approach H3). See Sections 6 and 7 |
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

Because the hosting environment and mail platform are not yet confirmed, **not every
subsection below will apply.** Section 9.0 is the decision that determines which do.

### 9.0 Decisions needed first

| # | Decision | Determines |
|---|---|---|
| H1 | **Which mail platform hosts the docket mailbox?** Microsoft 365 / Exchange Online, on-premises Exchange, or something else | Whether 9.1 (Graph API) applies, or an EWS / IMAP equivalent instead — Section 7 |
| H2 | **Where should the system be hosted?** Cloud (AWS / Azure / GCP), an internal Linux server, or an internal Windows VM | Whether 9.5 applies at all — Section 6 |
| H3 | **Is an interim deployment acceptable?** i.e. running on an internal Windows VM (Approach H3) while longer approvals proceed | Whether delivery can begin immediately or waits on full approval |

Sections 9.1 and 9.5 below are written for the **recommended** combination —
Microsoft Graph API on a cloud or internal server. If TCS chooses differently, the
equivalent requests are smaller, and in the case of an internal Windows VM,
**9.1 and 9.5 are not needed at all.**

### 9.1 Microsoft 365 / Entra ID (Azure AD) — required for mail access
*(applies if the mailbox is on Microsoft 365 — Approach M1)*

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
*(destinations shown for the Microsoft 365 / Graph API route; an on-premises Exchange route would instead need access to the internal Exchange server only)*

| # | Destination | Port | Purpose |
|---|---|---|---|
| C1 | `login.microsoftonline.com` | 443 (HTTPS) | Microsoft authentication |
| C2 | `graph.microsoft.com` | 443 (HTTPS) | Reading the mailbox |

No inbound connection to the mail platform is required. **No other outbound internet
access is needed by the running application** — it does not call out to any other
service.

### 9.4 SOE desktop / proxy — required for users to open the portal

| # | Request | Detail |
|---|---|---|
| D1 | **The portal URL allowlisted** in the SOE browser proxy / firewall | Users must be able to reach the portal from a standard TCS SOE machine |
| D2 | An **internal DNS name and TLS certificate** for the portal | e.g. `dockets.internal.tcs...`, served over HTTPS |
| D3 | Confirmation that a **modern browser** (Edge / Chrome, current version) is available on SOE | The portal is standard HTML/CSS/JavaScript |

**No software installation is required on any SOE desktop.** No plugin, no
extension, no local agent, no administrator rights. Users only open a URL in the
browser they already have.

### 9.5 Cloud hosting
*(applies only if cloud hosting — Approach H1 — is chosen. AWS naming shown; GCP and Azure equivalents apply)*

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
| F4 | **A TCS-provided Claude Code licence (Max 5x tier)** for continued development | Currently paid for personally by the developer. A development tool only, not part of the delivered system (Section 5) |
| F5 | **Confirmation of TCS's policy on AI-assisted development tooling**, and which tools are approved for use on TCS code | The Antigravity IDE (Google) and Claude Code (Anthropic) are in use today. If either is not permitted, development continues without it — delivery speed is affected, nothing else |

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
| Is any TCS data sent to an external company or SaaS service? | **No.** Data flows only between TCS's own mail platform and TCS's own hosting environment. Under every approach in Sections 6 and 7, both ends belong to TCS. |
| Does the **running system** use any AI / LLM, or call an external API that data is sent to? | **No.** Classification and extraction use ordinary deterministic pattern matching. The application contains no AI, and makes no external call other than to the mailbox itself. |
| Was **AI used to build it**? | **Yes — disclosed openly.** Two AI-assisted development tools were used: the **Antigravity** IDE (Google) and **Claude Code** (Anthropic). Both are development tools, in the same category as any IDE or linter. Neither is part of the delivered system, and no TCS data was shared with either. Full detail in Section 5. |
| Are third-party *libraries* used? | **Yes** — standard open-source Python libraries, the same ones used in essentially every modern Python application. They run inside our own environment; they are not external services. |
| Does it require software installed on SOE desktops? | **No.** Browser access only. |
| Does it need elevated rights on any user machine? | **No.** |
| What does it access in the mail system? | **Read-only access to one designated mailbox** (Section 9.1). Nothing else. |
| Can it send, delete or alter email? | **No.** No write permission is requested and none is used. |

The only externally-hosted things involved are **TCS's own mail platform** and, if
cloud hosting is chosen, **TCS's own cloud account**. Under the internal-server
approaches (H2 / H3) nothing leaves the TCS network at all.

---

## 11. Security and data handling

| Area | Prototype today | Production (Phase 2) |
|---|---|---|
| Mailbox access | Read-only via the signed-in Outlook profile | Read-only, scoped to a single named mailbox (Graph API / EWS / IMAP per Section 7) |
| Credentials | None used | Client secret / certificate in a secret manager, never in code or Git |
| Portal authentication | **Cosmetic only — not a security control** | TCS SSO via Entra ID, with viewer / admin roles |
| Transport | localhost only | HTTPS / TLS |
| Data at rest | Local SQLite file | PostgreSQL with encryption at rest |
| Data location | The developer's machine only | Determined by the hosting approach chosen (Sections 6, 9.5 E2) |
| Data in the repository | No mail content, no database file and no credentials are committed to Git | Same, enforced by the pipeline |
| Audit trail | Source email subject + pickup timestamp per record | Full audit log of who changed what |
| Email content stored | Only the six extracted fields plus the subject line — **full email bodies and attachments are never stored** | Same |

---

## 12. Risks and dependencies

| # | Risk / dependency | Impact | Mitigation |
|---|---|---|---|
| R1 | **No real sample docket emails yet.** The current extraction template is a best guess | **High** — extraction accuracy is unknown until real formats are seen | Requested as item G1. Extraction is isolated in one module, so rework is contained and quick |
| R2 | **The hosting environment and mail platform have not been confirmed by TCS** | **High** — determines which approach in Sections 6 and 7 applies, and therefore what has to be built | All viable approaches are presented with trade-offs rather than one being assumed. Asked as decisions H1 / H2 in Section 9.0 |
| R3 | **Entra ID app registration and admin consent not yet approved** (if Microsoft 365) | **High** — blocks the Graph API path | This document is the request. Approach H3 (Section 6) is an interim fallback needing no consent |
| R4 | **No TCS mailbox access for the developer yet** | Medium — all testing so far used a personal mailbox as a stand-in | Requested as item A4 |
| R5 | **Client email formats may vary between clients, or change over time** | Medium — a format change could silently stop extraction | Build in alerting when a docket-shaped email is seen but fields fail to extract, so nothing fails silently |
| R6 | Cloud region / data residency not yet decided (if cloud is chosen) | Medium — may force rework if decided late | Requested as item E2 |
| R7 | **The prototype's login is cosmetic** | High **if** the prototype were exposed to users as-is | Explicitly flagged in Sections 3 and 11. Real authentication is Phase 2 item #2 and must land before any real user access |
| R8 | Existing Excel data volume and quality unknown | Low–Medium | Requested as item G4 |
| R9 | TCS may require an internal package mirror or Git server | Low | Straightforward to accommodate; asked as F1 / F3 |
| R10 | TCS policy may not permit the AI-assisted development tooling in use (Antigravity IDE, Claude Code), or may not provide a licence | Low — affects delivery speed only, not what can be built | Disclosed up front (Sections 5, 10) rather than discovered later. Asked as F4 / F5. Development continues either way |

---

## 13. Cost summary

| Item | Cost |
|---|---|
| All software, libraries and frameworks used | **Zero — free and open source** (Section 5) |
| Mail access (Graph API, EWS or IMAP) | **Zero — included in existing mail licensing.** No additional Microsoft or vendor licence is required under any approach |
| Development | In-house, no external vendor or contractor cost |
| Development tooling — Antigravity IDE and Claude Code (Max 5x) | **Zero cost to TCS to date** — Claude Code is paid for personally by the developer. A TCS-provided Claude Code licence is requested for Phase 2 (item F4). These are **development tools only** — not part of the delivered system, and they carry no per-user or runtime cost for the finished application |
| Hosting | The **only** recurring cost, and it depends on the approach chosen: **H1 (cloud)** — a small container service, a small managed PostgreSQL instance and logging; **H2 / H3 (internal server or VM)** — no new spend if existing internal capacity is used. Sizing can be estimated once volumes (R8) and the chosen approach are confirmed |

There is **no software licence cost and no vendor cost** in this project.

---

## 14. Summary of what is being asked

1. **Answer the two open questions** (Section 9.0): which **mail platform** hosts the
   docket mailbox, and where the system should be **hosted**. Sections 6 and 7 set out
   the approaches being proposed for each, with the trade-offs, so the TCS team can
   pick what fits their environment. Everything else follows from these two answers.
2. **Provide real sample docket emails and the current Excel sheet** (9.7) — this is
   the main functional blocker, and it is independent of the two decisions above, so
   it can be actioned straight away.
3. **Action the access requests in Section 9 that apply** to the chosen combination —
   for the recommended route, that is the Entra ID app registration with read-only,
   single-mailbox scope (9.1) plus the network / proxy whitelisting (9.3, 9.4).
4. **Confirm the internal process we should follow** — landing zone, region,
   security review, package sourcing, Git hosting, and TCS's policy on AI-assisted
   development tooling (9.5, 9.6).
5. **Decide whether an interim deployment is wanted** (Approach H3, Section 6) — this
   would put a working system inside TCS quickly, with no code change and no Entra ID
   consent needed, while the longer approvals proceed.

Once the Section 9.0 decisions are made and real sample emails are available, Phase 2
development can begin immediately.

---

*Appendix: the full technical design, build history and a troubleshooting log are in
the project repository under `docs/`.*
