# Outlook Watcher Troubleshooting

This documents real problems hit while getting the docket watcher running
against a live Outlook inbox on a demo machine, and how each was fixed. Keep
this around — several of these will likely recur on any new machine.

## The problem

The watcher (`app/watcher.py`) connects to Outlook via COM/MAPI
(`win32com.client.Dispatch("Outlook.Application")`). The first time it ran
on this machine:

1. A popup appeared asking to set up an Outlook account — not the expected
   "a program is trying to access your mailbox" security prompt, but a full
   **Add Account** wizard (name / email / password fields).
2. Entering the Gmail account's name, email, and password and continuing
   showed three steps: "Establishing network connection" ✅, "Searching for
   `<email>`" ✅, then **"Logging on to the email server"** ❌ with the error:

   > The name cannot be matched to a name in the address list.

That error is specific to Exchange: it means Outlook tried to resolve the
account against a corporate Exchange Global Address List, not set up a
Gmail IMAP connection — the auto-detect wizard guessed the wrong account
type.

## The root cause

Windows can have **two separate Outlook apps** installed side by side:

- **New Outlook** — the modern, lightweight app. This is what was already
  signed in with Gmail and used day-to-day.
- **Classic Outlook** — the older desktop app, the one registered with
  Windows' MAPI subsystem. **This is the only one COM automation
  (`win32com`) can talk to.**

Checking `Control Panel → Mail (Microsoft Outlook) → Show Profiles`
confirmed it: the profile list was completely empty, even though Gmail
worked fine in Outlook day-to-day. Classic Outlook had never been set up
with any account — New Outlook and Classic Outlook are separate apps with
separate account configuration, even though they look similar and share a
name.

So when the watcher launched Classic Outlook via COM, it found zero
profiles and walked through its own first-run "Add Account" wizard — which
is where the Exchange lookup error came from.

**This is not a bug in the watcher code.** It's a one-time machine setup
gap: Classic Outlook needs its own account configured, separately from
whatever you use New Outlook for.

## The fix

Set up Gmail in Classic Outlook manually, via IMAP (not auto-detect, since
auto-detect is what guessed wrong the first time):

1. Open **Control Panel → Mail (Microsoft Outlook)**. If the profile list is
   empty, click **Add...** and give the new profile any name.
2. In the **Add Account** window, select **"Manual setup or additional
   server types"** (not the default auto-detect option) → **Next**.
3. Choose **POP or IMAP** → **Next**.
4. Fill in the **POP and IMAP Account Settings** screen:

   | Field | Value |
   |---|---|
   | Your Name | anything, e.g. your display name |
   | Email Address | your Gmail address |
   | Account Type | **IMAP** (change from the POP3 default) |
   | Incoming mail server | `imap.gmail.com` |
   | Outgoing mail server (SMTP) | `smtp.gmail.com` |
   | User Name | your full Gmail address |
   | Password | see **App Password** below — not your normal Gmail password |
   | Require logon using SPA | leave unchecked |

5. **Gmail blocks a normal account password for desktop IMAP clients.**
   Generate an App Password first:
   1. Go to `myaccount.google.com/security`.
   2. Turn on **2-Step Verification** if it isn't already on (required).
   3. Go to `myaccount.google.com/apppasswords`.
   4. Create one (name it e.g. "Outlook Desktop") — copy the 16-character
      code it generates.
   5. Paste that code into the Password field in step 4 above, instead of
      your real password.
6. Click **More Settings...** before continuing:
   - **Outgoing Server** tab → check **"My outgoing server (SMTP) requires
     authentication"** → select **"Use same settings as my incoming mail
     server."**
   - **Advanced** tab → set:
     - Incoming server (IMAP): port `993`, encryption `SSL/TLS`
     - Outgoing server (SMTP): port `587`, encryption `STARTTLS` (if
       unavailable, try port `465` with `SSL/TLS`)
   - Click **OK** to close.
7. Click **Next** — Outlook tests the connection. Both **"Log onto incoming
   mail server (IMAP)"** and **"Send test email message"** should complete
   with green checks. If either fails, double check the App Password was
   pasted correctly (not the real account password) and that IMAP is
   enabled in Gmail (`Gmail → Settings → Forwarding and POP/IMAP → IMAP
   access`).
8. Click **Next**, then **Finish**.
9. Back in the **Mail** control panel dialog, make sure **"Always use this
   profile"** is selected, with the new profile chosen in the dropdown →
   **Apply** → **OK**.
10. Open Classic Outlook itself and confirm the account's inbox shows real
    email — that confirms the profile is genuinely working, not just saved.

Once this is done, no code or config changes are needed — the watcher picks
up whatever account the default Classic Outlook profile has.

## How to tell New Outlook and Classic Outlook apart

If you're not sure which one you're looking at day-to-day: New Outlook has
a simpler, more web-like interface and is usually pinned as just "Outlook"
on newer Windows installs. Classic Outlook is the traditional desktop
Office app — if Windows search shows two separate "Outlook" results, the
one labeled **"Outlook (classic)"** is the one this project's watcher
needs configured.

## Problem 2: watcher hangs silently for minutes with a real (large) inbox

**Symptom:** after the account was properly connected, running
`python -m app.watcher` produced no output at all — not even the
"Watcher started..." line — for several minutes. Interrupting it with
Ctrl+C showed it was still actively running, stuck deep inside a loop over
`item.EntryID`.

**Cause:** the watcher's startup logic used to walk every single email
already in the inbox, one COM call per email, to build a list of "already
seen" IDs (so it wouldn't reprocess old mail as if it were new). That's
fine for a small test inbox, but a real personal Gmail account with years
of history can have thousands of emails — thousands of individual COM
calls at startup is slow enough to look like a hang.

**Fix (in the code, no user action needed):** `app/watcher.py` now tracks a
single **timestamp watermark** (the received-time of the newest email
already in the inbox) instead of walking every email's ID. Startup is now
one quick lookup instead of a full walk, and every later check only looks
at mail newer than that timestamp — never the whole inbox.

## Problem 3: watcher output invisible when run in the background

**Symptom:** running the watcher through an automated/background process
(not a normal interactive terminal window) showed zero output even after
the performance fix above — no startup message, nothing — even though the
process was actually running fine.

**Cause:** Python only prints output immediately when it's talking directly
to a terminal. When output is redirected to a file or pipe (as happens with
background/automated runs), Python holds print statements in a buffer and
only writes them out occasionally — so real progress can look like nothing
is happening.

**Fix:** run it with the `-u` (unbuffered) flag so output appears
immediately:
```
python -u -m app.watcher
```
This only matters for background/automated runs. Running
`python -m app.watcher` directly in your own terminal window doesn't have
this problem — output shows up normally either way.

## Problem 4: sent email doesn't show up in the portal right away

**Symptom:** sent a test docket email, waited well past the ~15 second poll
interval, and it still didn't appear in the portal.

**Cause:** the watcher only reads what Outlook already has stored locally —
it doesn't force Gmail to sync. Outlook checks Gmail for new mail on its
own schedule (often every several minutes for IMAP accounts), independent
of how often our watcher polls Outlook's local copy. A fast watcher poll
interval doesn't help if Outlook itself hasn't fetched the new email yet.

**Fix:** in Outlook, press **F9** (or **Send/Receive → Send/Receive All
Folders**) to force an immediate check, or just wait for Outlook's normal
auto-sync. Once the email shows up in Outlook itself, the watcher picks it
up on its next poll (within ~15 seconds).
