# SPFx guide: the functions you call, the settings you write, the SharePoint structure

For the front-end (SPFx) developer. Everything here is what the Azure app does and what it expects. It never creates SharePoint
items, lists or columns by itself except where stated; your web part owns the SharePoint side.

Contents
1. How to call the API (sign-in)
2. `POST /api/manage-mailbox`: switch a mailbox on or off
3. `POST /api/mailbox-access`: who can open a shared mailbox
4. `POST /api/regenerate-draft`: a new reply draft
5. `GET /api/setup/check`: is the backend ready
6. What runs by itself (timers and queues)
7. Settings rows (`CMSettings`)
8. SharePoint structure the app reads and writes
9. Graph permissions for the web part (send mail, presence)

All base URLs come from the settings row `AzureBackend` (`apiBaseUrl`, for example `https://func-….azurewebsites.net/api`).

## 1. How to call the API (sign-in)

Every endpoint except the setup check takes an Entra access token for the **API app registration** (created by step A in `docs/TEMPLATE.md`).

```ts
const client = await this.context.aadHttpClientFactory.getClient("<API application ID URI, api://…>");
const res = await client.post(`${apiBaseUrl}/manage-mailbox`, AadHttpClient.configurations.v1, {
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify({ action: "Add", email: "careers@contoso.com" }),
});
const data = await res.json(); // { ok, message, ... }
```

`config/package-solution.json` needs `webApiPermissionRequests: [{ "resource": "Case mail automation API", "scope": "access_as_user" }]`;
a SharePoint administrator approves it once (SharePoint admin centre → Advanced → API access). The API app registration may also
be used directly with MSAL; its client ID and a Single-page application redirect address for the SharePoint site are already set by step A.

Who may call what:

| Endpoint | Members of `Mail automation managers` | Members of the case agents group |
|---|---|---|
| manage-mailbox | yes | no |
| mailbox-access | yes | no |
| regenerate-draft | yes | yes |

Rules for all: CORS allows only the SharePoint origin; every error body is `{ ok: false, message }` with no technical detail;
the HTTP status says what is wrong (400 input, 401 token, 403 not allowed, 404 not found, 429 too many calls, 500/503 backend).
Rate limits are per person per minute: 20 (manage-mailbox), 10 (mailbox-access), 6 (regenerate-draft).

## 2. `POST /api/manage-mailbox`

Body: `{ "action": "Add" | "Delete", "email": "careers@contoso.com" }`.

- `Add`: checks the app can read the mailbox, makes sure the mailbox has a control-list row, creates the mail subscriptions, and sets `FlowActivated = Yes`.
- `Delete`: only switches it off (removes the subscriptions). Nothing is deleted from mailboxes, lists or saved mail.

| Status | `status` | Meaning |
|---|---|---|
| 200 | `active` / `inactive` | Done |
| 202 | `pending-access` | The mailbox is not yet in the Exchange scope group: show `message`, ask the Exchange admin, then press Add again |
| 400 | | Bad input, or address not in an allowed domain |
| 404 | | Mailbox not found |

## 3. `POST /api/mailbox-access`

Body: `{ "mailbox": "hr@contoso.com", "action": "Add" | "Remove" | "List", "users": ["a@contoso.com", …] }` (up to 20 company addresses; `users` empty for `List`).

- `Add`: Full Access (the mailbox appears in their Outlook), **Send As** (they can send replies as the mailbox), and membership of the case agents group (so the draft button works).
- `Remove`: takes those away. The person leaves the case agents group only when no other switched-on mailbox gives them access.
- `List`: `people` = who has Full Access.
- Only a mailbox that is switched on in the control list **and** is a shared mailbox is touched.

Reply: `{ ok, message, mailbox, results: [{ user, outcome: "done" | "failed" }] }` (or `people`). Status 200 all done, 207 some failed, 400 not shared / bad input, 404 mailbox not switched on, 500 the backend has no Exchange role (step D).

## 4. `POST /api/regenerate-draft`

Body: `{ "mailbox": "careers@contoso.com", "activityId": 123, "instruction": "make it shorter" }`. `activityId` is the SharePoint item id of the **Incoming Email** row in `CaseActivities`;
`instruction` is optional, up to 500 characters, and is only a style request.

The app reads the mail again from the mailbox (nothing is sent from the web part), writes a new draft into the `DraftReply` column of that row, and replies
`{ ok, message, status: "written" | "no-reply-needed" }`. Re-read the row afterwards. If the model finds no reply is needed (an automatic reply, for example), the old draft stays.
Managers may use any mailbox. An agent may use only a mailbox they have Full Access to (otherwise 403). Other statuses: 400 not an incoming email, 404 mailbox / row / original mail gone, 429, 503 drafts not switched on.

## 5. `GET /api/setup/check`

Header `x-functions-key: <default host key>`. Reply `{ ready, checks: [{ name, ok, detail }] }` in plain words (settings, webhook key, SharePoint access, control list,
mail access, AI model). No secret is ever returned. The web part can show the failing `detail`s to an admin.

## 6. What runs by itself

| Function | When | What it does |
|---|---|---|
| GraphWebhook, ReadMail | when mail arrives | Saves the mail as a case and activity, with attachments; queues the summary and the draft |
| SummarizeCase | after a mail is saved | AI summary, category, priority into the case |
| DraftReply | after a mail is saved | AI reply draft into `DraftReply` (never sent) |
| AssignCases | every 20 seconds | Round-robin assignment when the mailbox's `AssignmentMode` is `Auto` and `DispatcherMode` is `azure` |
| AutoMerge | every 3 minutes | Duplicate cases: merge or suggest, by `AutoMergeMode:<subsite>` |
| RenewSubscriptions, RecheckPendingAccess | timers | Keep mail subscriptions alive; re-check mailboxes waiting for access |

**The web part must stop assigning cases itself when `DispatcherMode` is `azure`.** Two dispatchers would fight over the same cases.
A paused mailbox (`IsPaused` on its control row) is never assigned or merged.

## 7. Settings rows (`CMSettings`: columns `Title`, `Value`)

| Title | Value | Effect |
|---|---|---|
| `AzureBackend` | in the `CMConfig` list (not CMSettings): JSON with `apiBaseUrl`, `setupCheckUrl`, `functionAppName`, `functionKey`, `templateVersion`; the row `azureSetup` with `stage: done` is written last |
| `DispatcherMode` | `azure` (live) / `azure-dry-run` (log only) / anything else (off) | Who assigns cases |
| `AssignWithoutLimit` | `on` | Ignore daily capacity |
| `AutoMergeMode:<subsite name>` | `Off` / `Suggest` / `Auto` | Missing = `Suggest`. `Auto` merges only when rule and AI both agree strongly |
| `AutoMergeWindowDays`, `AutoMergeMinScore`, `AutoMergeSuggestScore`, `AutoMergeIgnoreSenders` | numbers / comma list | Optional tuning |
| `AssignAvailability:<mailbox>` = `active`, `AssignOnly:<mailbox>` = names | | **Test switches only.** Remove them after a test |

The app reads these rows fresh each time. An unreadable setting means "do nothing".

## 8. SharePoint structure

The app finds everything by name on the Cases site (`SP_SITE_PATH`) and its subsites, and **never creates or deletes** a list, library or column.

- **Cases site:** control list `SharedMailboxAddress` (mailbox address in `SharedMailAddress`; columns `FlowActivated` (Yes / No / Failed), `SubscriptionId`, `SubscriptionExpiry`, `SentSubscriptionId`, `SentSubscriptionExpiry`, `ListId`, `SiteAddress`, `IsPaused`, `LastError`). **Create all of these columns yourself.** If one is missing the app tries to add it, and that needs a higher SharePoint role than the template grants (`write`), settings list `CMSettings`, and holiday / leave lists if you use them.
- **One subsite per mailbox**, its address in the control row's `SiteAddress`, holding:
  - `Cases`: `Title, CaseID, RequesterEmail, Status, Priority, ConversationId, InternetMessageId_First, EscalationLevel, AssignmentStatus, PendingSLACalculation, MailCount, AISummary, Category, AssignedTo` and, for merging, `IsMergedSource, IsMergedPrimary, MergedIntoCaseID, MergedSourceCaseIDs, MergeFlag, PrimaryCaseLookup, ClosedReason, MergedOn`, and optionally `PossibleDuplicateOf, DuplicateScore, DuplicateReason, DuplicateCheckedOn`
  - `CaseActivities`: `Case, ActivityType, Status, InternetMessageId, ConversationId, FromToCC, AttachmentLinks, MessageHtml, DraftReply`
  - library `CaseDocuments`: `Case, ConversationId, InternetMessageId, FileSource`
  - for round-robin: `AssignmentQueueAgents, SLASettings, AssignmentQueue, BusinessHours, NotificationHistory, CaseAuditHistory`

Exact internal names are in `src/lib/caseSite.ts`, `src/lib/assign.ts` and `src/lib/merge.ts`.

## 9. Graph permissions for the web part

The API app registration already carries **delegated** Graph permissions with admin consent: `User.Read`, `Mail.Send`, `Mail.Send.Shared`, `Mail.ReadWrite.Shared`, `Presence.Read.All`, `User.ReadBasic.All`.
They work as the signed-in agent and never exceed what that person may do (a person can send as a shared mailbox only if they were given Send As, which `mailbox-access` does).
The web part may use this client ID with MSAL (Single-page application redirect address: the SharePoint origin) or request the same permissions through its own package and SharePoint API access.
The Azure app itself does not use them.
