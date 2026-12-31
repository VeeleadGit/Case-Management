# How the backend works by itself: mail, AI and round-robin

Version `v1.0.1`. For the SPFx team and their AI agent. Read [SPFX-AGENT-GUIDE.md](SPFX-AGENT-GUIDE.md) first for what to build. This file explains what the Azure backend
**already does on its own**, so you know what to expect, what you must not rebuild, and how to tell whether each part works.

**Key idea:** the web part does not trigger any of this. Mail arrives, the backend writes into the SharePoint lists, and the web part only **reads those lists**. If a part does not
work, look at the lists (section 7), not at the web part.

## 1. The chain, in order

```text
1  A mail arrives in a switched-on shared mailbox
2  The backend reads it and saves a case and an activity (and the attachments)      ReadMail
3  The AI writes a summary, a category and a priority into the case                 SummarizeCase
4  The AI writes a suggested reply into the activity (never sent)                   DraftReply
5  Possible duplicate cases are suggested or merged, every 3 minutes                AutoMerge
6  Waiting cases are given to agents in turn, every 20 seconds (only when switched on)  AssignCases
```

Steps 3 and 4 start after step 2 by themselves. Step 5 and 6 are timers. The backend **never sends a mail**.

## 2. Step 2: mail becomes a case

- A new mail starts a **new case** (Title is the subject, `CaseID` is made by the backend). A reply in the same conversation (same `ConversationId`) is added to the **same case** and `MailCount` goes up.
- Every mail becomes one row in `CaseActivities` (`ActivityType` = `Incoming Email`; a mail the agent sent from Outlook becomes `Agent Reply`). Attachments are saved in the library `CaseDocuments`, and their paths in `AttachmentLinks`.
- A mailbox with a `SiteAddress` saves mail from **every** sender, company addresses included. Only the mailbox writing to itself is skipped, so a mail loop cannot open cases.
- Mail that arrived **before** the mailbox was switched on is never read. Only new mail.
- It can take a minute or two after a mail arrives (a slow first start is normal).

**It works if:** a new row appears in `Cases` and `CaseActivities` within a few minutes, with `MessageHtml` filled.
**It does not work if:** nothing appears. Check, in order: the mailbox row has `FlowActivated` = Yes; steps E, F and G in the guide were done (Exchange access); the row is not `IsPaused`; `LastError` on the row.

## 3. Step 3: the AI summary, category and priority

What the AI reads: the mail text and up to 6 attachments (PDF, Word, Excel, text files, and up to 3 small images). Limits keep cost bounded: long texts are cut.
What it writes into the **case** (never anything else):

| Column | Rule |
|---|---|
| `AISummary` | Plain text, up to about 120 words: who wants what, key facts, any deadline. On a later mail in the same case the summary is **updated** to cover the whole case |
| `Category` | One to three words, for example `Job Application`. It is filled **only if empty**, so an agent's choice is never overwritten. The AI reuses categories already used on the site where they fit |
| `Priority` | `Critical`, `High`, `Medium` or `Low`. On the first mail it replaces the default. After that a later mail can only **raise** it, never lower it, so a person's choice stays |

The AI is told to ignore any instruction written inside a mail or attachment. The AI model is an Azure OpenAI resource in the customer's own Azure subscription.
An attachment that cannot be read is mentioned in the summary, not skipped silently.

**It works if:** `AISummary` is filled in the case a few minutes after step 2, and `Category` and `Priority` are set.
**It does not work if:** `AISummary` stays empty. Check `GET setupCheckUrl` (header `x-functions-key`): the AI check says whether the model answers. Common causes: no model quota in the chosen region; the model was just created (wait a few minutes).

## 4. Step 4: the AI reply draft

- Written into `CaseActivities.DraftReply` of the **incoming** mail, as simple HTML (paragraphs). It is a **suggestion for the agent**; nothing sends it.
- Same language as the sender, polite, under about 150 words. It does not invent facts, prices, dates or promises. Where the agent must supply a fact it writes it in square brackets, for example `[date]`. No signature: the agent's mail client adds it.
- For automatic replies, out-of-office notes, newsletters or a plain thank-you, **no draft is written** (the column stays empty). That is correct, not an error.
- A row that already has a draft is never overwritten, so a retry never replaces what an agent started editing.
- A manager (or an agent with Full Access to the mailbox) can ask for a new draft: `POST /regenerate-draft` (see SPFX-API.md).

**It works if:** `DraftReply` is filled for mails that ask for something.
**Not an error:** an empty `DraftReply` on an automatic or thank-you mail.

## 5. Step 5: duplicate cases (AutoMerge)

Every 3 minutes the backend compares open cases of the same requester inside a window of days (default 7), by rules and the AI.
The mode is per mailbox, row `AutoMergeMode:<subsite name>` in `CMSettings`:

| Value | What happens |
|---|---|
| `Off` | Nothing |
| `Suggest` (**the default when the row is missing**) | The newer case gets `PossibleDuplicateOf`, `DuplicateScore`, `DuplicateReason`. **Nothing is merged.** The web part shows the suggestion to an agent |
| `Auto` | Merges only when the rules and the AI both agree strongly. Use it only after the team trusts the suggestions |

A merge is recorded in `CaseAuditHistory` (`Action` = `Merged`, `ChangedBy` = `Auto-merge`). A merged case is closed with a link to the main case; nothing is deleted.

## 6. Step 6: round-robin assignment

**Off by default.** It does nothing until a site administrator switches it on. The rules:

1. **Backend switch:** the root `CMSettings` list has a row `DispatcherMode`:
   - missing or any other value: **off**;
   - `azure-dry-run`: the backend decides and writes what it **would** do into its log, and changes **nothing**;
   - `azure`: live.
2. **Per mailbox:** in that mailbox's subsite, `SLASettings.AssignmentMode` must be `Auto` (`Manual` means people assign by hand).
3. **Agents:** the subsite's `AssignmentQueueAgents` lists the agents with `IsActive` = Yes, an `OrderIndex`, and a daily capacity (`CapacityPerDay`, or `DailyCapacity` in `SLASettings`).
4. **Who counts as available:** an agent is available **only while the web part is open**. The web part must write the current time into `LastSeen` on the agent's row at least every 2 minutes (the backend accepts a time up to **150 seconds** old). No heartbeat means every agent looks offline and **nobody is assigned**. This is the most common reason round-robin seems broken.
5. **Leave:** an agent with approved leave (`CMLeave`, `Status` approved, `FromDay` to `ToDay` both included) is skipped on those days.
6. **Order:** cases are given one by one to the next eligible agent in the order of `OrderIndex`, after the one who got the last case (the pointer is kept in the queue list). An agent who has reached the daily capacity is skipped.
7. **Safety:** a case is **never assigned twice**; a case that someone already assigned by hand is **never changed**; if the backend cannot read what it needs to be sure, it assigns **nothing** that round.
8. **Business hours and holidays:** they move the **SLA deadline** only. A case that arrives on a weekend or holiday is still assigned straight away (this was a decision).
9. **One dispatcher only.** If `DispatcherMode` is `azure`, the web part must **not** assign cases itself. Two dispatchers would fight.

**It works if:** with the steps above in place, a waiting case gets `AssignedTo` set within about 20 to 40 seconds, the next waiting case goes to the **next** agent, and nobody is assigned twice.
**Test safely first:** set `DispatcherMode` = `azure-dry-run`, then look at the function log (section 8) for the plan. When the plan is right, set `azure`.

| If cases stay `Pending` | Look at |
|---|---|
| `DispatcherMode` | Must be `azure` (not missing, not `azure-dry-run`) |
| `AssignmentMode` | Must be `Auto` on that mailbox's `SLASettings` |
| Agents | At least one row with `IsActive` = Yes |
| Heartbeat | `LastSeen` newer than 150 seconds on the row of at least one agent |
| Leave and capacity | The agent is not on approved leave and is under the daily capacity |
| Pause | The mailbox row is not `IsPaused` |

## 7. How to check each part from the lists (no Azure access needed)

| Part | Look at | Good result |
|---|---|---|
| Mail read | New rows in `Cases` and `CaseActivities` | Rows appear within a few minutes of the mail |
| Reply in same case | `Cases.MailCount` | Goes from 1 to 2 and no second case |
| AI summary | `Cases.AISummary`, `Category`, `Priority` | Filled |
| AI draft | `CaseActivities.DraftReply` on the incoming mail | Filled when the mail asks something |
| Duplicates | `Cases.PossibleDuplicateOf` | Filled on a clear duplicate (mode `Suggest`) |
| Round-robin | `Cases.AssignedTo`, `AssignmentStatus` | One agent each, in turn |
| Backend healthy | `GET setupCheckUrl` with the saved key | `ready: true` |

## 8. Where the backend owner looks (for a problem report)

The function app writes to Application Insights. Search for the function name (`ReadMail`, `SummarizeCase`, `DraftReply`, `AutoMerge`, `AssignCases`, `FinishSetup`) around the time of the problem. Give the backend owner: the time, the mailbox address, the case id, and what you expected. **Never include the function key or any mail content.**

## 9. After the install: mail access is a separate manual step

The install has five stages. When they finish the page shows **Connected**: SharePoint, the lists and the AI model passed their checks. **Reading mail is not included.** Mail access is a warning, not a blocker, and it is **always done by hand by an Exchange admin**. Nothing in the web part or the setup page can do it.

**Why it is manual:** the "read only these mailboxes" limit lives in Exchange. The backend and the setup page deliberately have no Exchange admin rights, because that would let them read every mailbox.

**What the client's Exchange admin does, in order** (needs the **Exchange Administrator** role; a Global Administrator can add it to their own account, it applies in a few minutes):

1. **Once per install**, run two scripts from `scripts/admin/` in this repository, using the app identity ids shown on the final page of the setup page:
   - `G2-exchange-rbac-scope.ps1 -TenantId <tenant id> -ManagedIdentityObjectId <identity object id> -ManagedIdentityAppId <identity app id> -SkipExchangeManageAsApp -GrantExchangeAdminRole`: creates the mailbox group and scope, and gives the app read access to **only that scope**.
   - `G5-mailbox-access-role.ps1 -ManagedIdentityObjectId <identity object id>`: lets the app change Full Access on **only** the mailboxes in that scope. Run G2 first.
   - A **new install is a new identity**, so a reinstall needs both scripts again.
2. **Once per mailbox**: `Add-DistributionGroupMember -Identity grp-case-mail-auto-mailboxes -Member <mailbox> -BypassSecurityGroupManagerCheck`.
3. **A manager presses Add** for that mailbox in the web part. `pending-access` means Exchange has not finished yet (up to 2 hours); the backend retries every 15 minutes by itself.

Until step 1 and 2 are done, no mail is read, so no cases, summaries, drafts or assignments appear. That is expected, not a fault. The web part's Connected screen should say this, with a link to this section.

A mailbox is read only if it is in the group. Removing it from the group stops access.

## 10. What is tested and what is not (31 December 2026)

**Tested with real mail on a real install:** mail to case; a reply merged into the same case; a new thread as a separate case; attachment saved; summary, category and priority; two reply drafts; regenerate draft; round-robin (two cases to two agents in order, no reassignment, a dry-run plan); no token gives 401; a person who is not a manager or agent gets 403.

**Not tested yet:** the setup page opened from a real web part; a real agent without Full Access; the heartbeat written by the real web part; `AutoMergeMode` = `Auto`; a second customer tenant; other AI models and regions; weekend or holiday behaviour (by decision not applied); approved-leave skipping against real `CMLeave` data in a live run; very large attachments.

If a result differs from this file, report it to the backend owner. Do not change the backend or work around it silently.
