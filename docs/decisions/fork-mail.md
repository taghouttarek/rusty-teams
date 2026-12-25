---
status: accepted (fork only)
date: 2026-12-22
superseded-by:
---

# ADR fork-mail: Outlook Mail as a native page, with its own database

This record belongs to the `fork/mail` fork, not to upstream. It is not numbered, so it never
collides with an upstream ADR. The details are in `docs/fork-mail.md`.

## Context

The fork wanted Outlook mail beside chats and Calendar without a second app or a web view. These
options were on the table:

- **A web view of Outlook on the web.** Rejected. It would scrape a Microsoft site and run a
  second sign-in. It would also look and behave unlike the rest of the app.
- **IMAP or EWS.** Rejected. They need their own sign-in or an app password, and Microsoft is
  retiring EWS. Graph is what the app already talks to, with the token it already holds.
- **Microsoft Graph `v1.0` through the existing `Session`, drawn natively in GPUI.** Chosen.
  The phase 0 check showed the Teams session gets `Mail.ReadWrite`. It does not get
  `Mail.Send` on the test tenant.

Remote pictures in mail were a separate choice: load them always, as a browser would, or
block them until asked, as Outlook does for unknown senders.

For storage, the options were the chat cache (`crates/store`) or a database of Mail's own.
Adding tables to the chat cache means adding to upstream's `MIGRATIONS`. Every upstream schema
change would then conflict with the fork.

## Decision

- Mail is a page under Calendar in the rail. It is made in four crates:
  - `mail`: data, sync and the database.
  - `app-mail-state`: an entity above `AppState`, made the first time Mail opens.
  - `app-mail`: the views.
  - `graph::mail`: the Graph calls.
- Each account and org gets its own SQLite file, `mail.sqlite3`, beside the chat cache. It has
  its own migration list and is opened off the UI thread. Sign-out deletes it and its sidecar
  files.
- Sync is a delta per folder, with at most 3 mail requests at a time:
  - Polling runs every 60 s while Mail is visible and every 5 min while it is hidden.
  - A 410 restarts the round without clearing the list.
  - A throttled answer pauses every mail request.
- Changes are written to the cache first, then queued and sent in order. A change that fails is
  rolled back with a notice.
- A send goes out at most once:
  - Before the request leaves, the draft is marked "outcome unknown".
  - A lost answer or a server error keeps it that way. It is never sent again by itself.
- Message bodies are sanitized off the UI thread. Scripts, styles, forms and frames are
  dropped, and the rest is drawn natively, not in a web view. Pictures from the web are blocked
  by default: each shows as a placeholder until the user picks "Show pictures" for that
  message, because a remote picture tells the sender when and where mail was read. Pictures
  sent inside the message (`cid:`) show at once, since they come with the mail.
- Send is offered only when a `Mail.Send` token can be had (and in `--demo`). Without it, drafts
  go to Outlook's Drafts folder and are sent from Outlook.
  Changed on 25 Dec 2026: without the token, Send opens the saved draft on Outlook's own page in
  the hidden sign-in browser and presses Send there, once. Reading and writing stay native. The
  price is a dependency on Outlook's page; it fails closed (`docs/fork-mail.md`).
- Upstream files change only in small `// fork: mail` blocks. Most of the code is in new files.
  A wiring test fails if Mail is unwired.

## Consequences

- Upstream merges touch few lines (the list is in `docs/fork-mail.md`), and upstream schema
  changes never conflict with Mail's.
- Mail costs nothing until it is opened: no entity, no database and no polling.
- Two databases per account. Sign-out and `--account` handle both, and tests cover them.
- Without `Mail.Send`, and where the hidden browser cannot send (Firefox, Windows, MCAS), the
  user finishes sending in Outlook. The app does not borrow another
  client id to get that permission.
- Not in this version:
  - shared mailboxes, rules, editing categories, a rich signature editor, S/MIME and permanent
    delete;
  - mail for the MCP server or agents. The owner reversed this on 22 Dec 2026: agent actions
    on a mail, and read-only MCP mail tools behind a Mail setting that is off by default (see
    "Agents and MCP" in `docs/fork-mail.md`);
  - mail notifications for orgs other than the one Mail runs in.
