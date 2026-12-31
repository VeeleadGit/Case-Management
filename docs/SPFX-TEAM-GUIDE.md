# SPFx team guide: the whole backend in one document

For the front-end (SPFx) team. Read this first, then use the detail documents it points to.
It explains what the Azure backend is, what it does on its own, what your web part must call, what your web part must stop doing, what must exist in SharePoint, and how to test.

| Document | Use it for |
|---|---|
| This file | Overview, everything to change, test checklist |
| `docs/SPFX-API.md` | Exact request and reply of each endpoint, settings rows, SharePoint columns |
| `docs/SPFX-AGENT-GUIDE.md` | Start here: who does what, the setup page, round-robin rules, and a prompt for an AI agent |
| `docs/SPFX-DEPLOY-HANDOVER.md` | The "Azure setup" button (opens our setup page) and the CMConfig rows |
| `docs/TEMPLATE.md` | Installing in a customer tenant, updating, removing |
| `docs/AGENT-SETUP.md` | A checklist an AI agent can follow to set everything up |

## 1. What the backend is, in plain words

An Azure Function app replaces the old Power Automate flow. It watches the shared mailboxes (for example careers@, hr@), turns every mail into a case in SharePoint, writes an AI summary and a reply draft, and hands cases to agents in round-robin order. It never sends mail by itself; replies are sent by your web part as the signed-in agent.

Mail access is limited to the mailboxes in one Exchange group. The backend has no tenant-wide mail permission.

## 2. The 13 functions

**5 HTTP endpoints**

| Function | Route | Who calls it | Purpose |
|---|---|---|---|
| ManageMailbox | `POST /api/manage-mailbox` | Web part (managers) | Switch a mailbox on or off |
| MailboxAccess | `POST /api/mailbox-access` | Web part (managers) | Give or take away access to a shared mailbox (Full Access, Send As, agent group) |
| RegenerateDraft | `POST /api/regenerate-draft` | Web part (managers, agents) | Write a new AI reply draft for one email |
| SetupCheck | `GET /api/setup/check` | Admins, the web part (with the setup key) | Plain-language readiness report |
| GraphWebhook | `POST /api/graph-webhook` | Microsoft Graph only | Receives "new mail" notifications. **Never call it** |

**5 timers (run by themselves)**

| Function | Every | Purpose |
|---|---|---|
| AssignCases | 20 seconds | Round-robin assignment |
| AutoMerge | 3 minutes | Merge or suggest merging duplicate cases |
| RenewSubscriptions | daily, 03:00 | Keep the mail subscriptions alive |
| RecheckPendingAccess | 15 minutes | Re-check mailboxes still waiting for Exchange access |
| FinishSetup | 2 minutes | After an install: tests everything and, only if all pass, writes the connection rows into CMConfig |

**3 queue workers (chained after new mail)**

| Function | Purpose |
|---|---|
| ReadMail | Reads the mail, saves case, activity and attachments in SharePoint |
| SummarizeCase | AI summary, category, priority |
| DraftReply | AI reply draft into the `DraftReply` column |

## 3. What the web part must change

1. **Stop assigning cases yourself.** When `DispatcherMode` is `azure`, only the backend assigns. Two dispatchers fight over the same cases. Keep your own assignment code only for `DispatcherMode` other than `azure`, or remove it.
2. **Call the endpoints** with `AadHttpClient` and the API application ID URI (`api://<client id>`). Add `webApiPermissionRequests` for `access_as_user` in `config/package-solution.json`. A SharePoint admin approves it once.
3. **Add the buttons:** Add or remove mailbox (manage-mailbox), mailbox access screen with People list, Add, Remove (mailbox-access), and "Regenerate draft" with an optional instruction (regenerate-draft). After regenerate, read the row again.
4. **Read these columns from SharePoint instead of computing them:** `AISummary`, `Category`, `Priority`, `DraftReply`, `AssignedTo`, `AssignmentStatus`. The backend fills them.
5. **Create the SharePoint lists and columns** listed in `docs/SPFX-API.md` section 8. The backend never creates lists. Create all control-list columns yourself.
6. **Sending mail and presence** are done by the web part with delegated Graph (`Mail.Send`, `Mail.Send.Shared`, `Mail.ReadWrite.Shared`, `Presence.Read.All`, `User.ReadBasic.All`, `User.Read`). These permissions are already on the API app registration. A person can send as a shared mailbox only if they have Send As; mailbox-access gives it.
7. **Add the "Azure setup" button** using `docs/SPFX-DEPLOY-HANDOVER.md`. It opens our setup page in a pop-up. After the install the app saves its address and key in the new list `CMConfig` (`AzureBackend`, then `azureSetup` with `stage: done` last). Read that list; do not use CMSettings for this.
8. **Show errors from `message`.** Every error body is `{ ok: false, message }` and never has technical detail. Use the HTTP status for logic.

## 4. Settings you can change from the web part (`CMSettings`)

Columns `Title` and `Value`. The backend reads them fresh each time.

| Title | Values | Meaning |
|---|---|---|
| `DispatcherMode` | `azure` / `azure-dry-run` / other | Who assigns. `azure-dry-run` only logs |
| `AutoMergeMode:<subsite name>` | `Off` / `Suggest` / `Auto` | Per mailbox. Missing means `Suggest`. Use `Auto` only after you trust the matching |
| `AssignWithoutLimit` | `on` | Ignore daily capacity |
| `AzureBackend` | JSON | Lives in CMConfig, written by the app; do not edit by hand |

Per mailbox, the control row has `IsPaused` (nothing is assigned or merged while it is on), `FlowActivated`, and the assignment mode in the case site's settings list.

## 5. Safety rules the backend follows (do not work around them)

- A case is never assigned twice (ETag check on each case).
- A manual assignment is never overwritten.
- A paused mailbox is never touched.
- If a safety read fails, nothing is assigned or merged.
- Delete on a mailbox only switches it off. Nothing is deleted from Exchange, SharePoint or saved mail.
- The backend does not log mail text.

## 6. Setup background (what exists in Azure and Entra)

Azure, created by the template in a new resource group: Function App (Flex Consumption, Node 24, system-assigned identity), Storage account, Application Insights and Log Analytics, Azure OpenAI account with one model deployment, role assignment for the AI model, optional failure alert.

Granted by the setup page (admin signs in): Graph `Sites.Selected` and one site grant with role `write` on the Cases site, and Exchange `Exchange.ManageAsApp`.

Done once by admins, by script (see `scripts/admin/`): `E1` API app registration and managers group, `G2` Exchange scope for the mail-allowed group, `G5` Exchange role for mailbox access and the case agents group.

Mail permission lives only in Exchange, limited to the scope group. `Mail.Read` and `Mail.ReadWrite` are never granted in Entra.

## 7. Test checklist

1. Open the "Azure setup" popup, finish it, and see **Connected**. `GET /api/setup/check` says `ready: true`.
2. Put a test shared mailbox in the Exchange scope group, press Add (manage-mailbox). Expect `active`; before the group change expect 202 `pending-access`.
3. Send a mail to it. Within a minute: a case, an activity, a summary, a draft.
4. With `DispatcherMode` `azure` and the mailbox on `Auto`: the case gets an agent within about 20 seconds, and the same case is never assigned twice.
5. Regenerate with `"instruction": "make it shorter"`: the `DraftReply` column changes.
6. mailbox-access List, Add one test user, Remove: the person appears and disappears in Outlook after a few minutes.
7. Pause the mailbox (`IsPaused`): new mails create cases but nothing is assigned.
8. Call each endpoint without a token: expect 401. As a non-manager: expect 403.

## 8. Not yet verified (tell us what you see)

- Opening the setup page from the web part, and installs in more than one customer tenant.
- Exchange accepting Full Access, Send As and group changes under the scoped roles.
- Models other than the default (gpt-4.1-mini).
- Send on Behalf: not built; ask if you need it.

## 9. Common problems

| Symptom | Likely cause |
|---|---|
| 401 from an endpoint | Token is for the wrong audience, or the SharePoint API access is not approved |
| 403 | Person is not in the managers or agents group (group claims are read from the token, so sign out and in after a change) |
| 202 `pending-access` | Mailbox not in the Exchange scope group yet; wait about 15 minutes after adding |
| Cases created, never assigned | `DispatcherMode` is not `azure`, mailbox paused, or the mode is not `Auto` |
| No draft | Drafts are switched off, or the model found no reply needed (automatic mail) |
| 429 | Rate limit per person per minute; wait |
| 503 | Backend not ready; run `/api/setup/check` and read the failing `detail` |
