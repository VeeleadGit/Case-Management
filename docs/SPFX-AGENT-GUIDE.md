# Case management: guide for the SPFx team and their AI agent

Version `v1.0.1`. This guide says what the SPFx web part must do to install and use the Azure backend, what the customer's admins must do by hand, and
gives a ready prompt for an AI coding agent. The details of every API call are in [SPFX-API.md](SPFX-API.md); the button code is in
[SPFX-DEPLOY-HANDOVER.md](SPFX-DEPLOY-HANDOVER.md).

**What the backend does by itself** (mail to case, AI summary, AI reply draft, duplicate cases, round-robin) and how to tell each part works: read [HOW-IT-WORKS.md](HOW-IT-WORKS.md). Give it to the agent together with this guide.

## 1. The links

| What | URL |
|---|---|
| Setup page (the **Azure setup** button opens this) | `https://veeleadgit.github.io/Case-Management/installer/?site=<site address>&tenant=<tenant id>` |
| Repository | `https://github.com/VeeleadGit/Case-Management` |
| This guide | `https://github.com/VeeleadGit/Case-Management/blob/main/docs/SPFX-AGENT-GUIDE.md` |
| How the AI, mail and round-robin work, and how to check them | `https://github.com/VeeleadGit/Case-Management/blob/main/docs/HOW-IT-WORKS.md` |
| API reference | `https://github.com/VeeleadGit/Case-Management/blob/main/docs/SPFX-API.md` |
| Button code and the rows the backend writes | `https://github.com/VeeleadGit/Case-Management/blob/main/docs/SPFX-DEPLOY-HANDOVER.md` |

`<site address>` is the SharePoint site that holds the case management lists, for example `https://contoso.sharepoint.com/sites/Cases` (not the root site, not a subsite).
`<tenant id>` is `this.context.pageContext.aadInfo.tenantId`.

## 2. The whole picture

```text
SPFx button --opens--> Setup page (GitHub Pages) --installs--> Azure backend in the customer's subscription
                                                                   | after its own checks pass, it writes its address and key
                                                                   v
SPFx <----------------------reads----------------------------- CMConfig list on the site
SPFx --------calls with the signed-in user's token (AadHttpClient)--------> Azure backend /api/...
```

The web part never calls Azure Resource Manager and holds no Azure permission. The setup page does the install with the **admin's own sign-in**.

## 3. What the SPFx team builds

1. **Lists and columns** (the backend never creates any; it finds them by web address and reports what is missing): see section 4.
2. **The Azure setup button and status screen**: opens the setup page in a pop-up, listens for `postMessage`, reads `CMConfig`, shows Not connected or Connected. Code: SPFX-DEPLOY-HANDOVER.md section 2.
3. **API calls** with `AadHttpClient` to the customer's **API application ID URI** (`api://<guid>`, made by admin step A below). Add `webApiPermissionRequests` to `config/package-solution.json` and have a SharePoint admin approve it once. Details: SPFX-API.md section 1.
4. **Mailbox buttons**: add or switch off a mailbox (`manage-mailbox`), who has access (`mailbox-access`), regenerate draft (`regenerate-draft`).
5. **The agent heartbeat** (needed for round-robin, see section 7).

## 4. Lists the site must hold before the button is pressed

| Address | Columns |
|---|---|
| `Lists/CMConfig` | `Title` (single line of text), `Value` (multiple lines, **plain text**) |
| `Lists/CMSettings` | `Title`, `Value` |
| `Lists/SharedMailboxAddress` | `SharedMailAddress`, `FlowActivated` (Yes / No / Failed), `SubscriptionId`, `SubscriptionExpiry`, `SentSubscriptionId`, `SentSubscriptionExpiry`, `ListId`, `SiteAddress`, `IsPaused`, `LastError` |
| A subsite per mailbox (its address goes in `SiteAddress`) | `Cases`, `CaseActivities`, library `CaseDocuments`, `AssignmentQueue`, `AssignmentQueueAgents`, `SLASettings`, `BusinessHours`, `NotificationHistory`, `CaseAuditHistory`. Columns: SPFX-API.md section 8 |

The setup page checks `CMConfig`, `CMSettings` and `SharedMailboxAddress` **before it creates anything in Azure** and names anything missing. The backend checks the rest.
A new mailbox needs one row in `SharedMailboxAddress` with `SiteAddress` set to its subsite.

## 5. Who does what, in order (a real customer install)

| # | Who | Step | Automatic? |
|---|---|---|---|
| A | Entra admin | Run `scripts/admin/E1-entra-api-app-and-groups.ps1`: makes the API app registration and the managers group. Note the **API application ID URI** and the **managers group id** | Manual, once |
| B | SPFx / SharePoint | Lists and columns from section 4 exist | Done by the SPFx solution |
| C | **Global Administrator who is also Owner of a paid Azure subscription** | Press **Azure setup**, sign in, accept "Contract AI Installer", choose subscription, region, AI model and short name, type the API ID URI, managers group, optional agents group and company mail domains, press **Install** | Automatic: about 15 to 20 minutes. The page can be closed and reopened to continue |
| D | The backend | Tests SharePoint, every list and column and the AI model. Only if all pass it writes `AzureBackend` and then `azureSetup` (`"stage":"done"`) into `CMConfig` | Automatic, within about 2 to 10 minutes |
| E | **Exchange admin** (needs the **Exchange Administrator** role; a Global Administrator can add it to their own account, it applies in a few minutes) | Run `G2-exchange-rbac-scope.ps1` then `G5-mailbox-access-role.ps1` with the app's identity ids (shown on the final page) | **Manual, once per install** |
| F | Exchange admin | For each mailbox: `Add-DistributionGroupMember -Identity grp-case-mail-auto-mailboxes -Member <mailbox> -BypassSecurityGroupManagerCheck` | **Manual, once per mailbox** |
| G | A manager in the web part | Press **Add** for the mailbox (`manage-mailbox`). `202 pending-access` means Exchange and Graph have not finished (up to 2 hours); the backend retries every 15 minutes by itself | Automatic after F |
| H | A site admin | Round-robin only: set `DispatcherMode` to `azure` in `CMSettings` (section 7) | Manual, when wanted |

Step E and F cannot be automated by the setup page: the "read only these mailboxes" limit lives in Exchange, and the page and backend deliberately have no Exchange admin rights. Say so on the "Connected" screen.
**Connected does not mean mail is flowing.** From v1.0.1 the page shows Connected once SharePoint, the lists and the AI model pass; mail access is only a warning until steps E to G are done.

## 6. The setup page: what SPFx must do

```typescript
const SETUP_ORIGIN = 'https://veeleadgit.github.io';
const SETUP_PAGE = `${SETUP_ORIGIN}/Case-Management/installer/`;

export function openAzureSetup(siteUrl: string, tenantId: string, onFinished: () => void): boolean {
  // Call this directly inside the click handler, or the browser blocks the pop-up.
  const popup = window.open(
    `${SETUP_PAGE}?site=${encodeURIComponent(siteUrl)}&tenant=${encodeURIComponent(tenantId)}`, 'azureSetup', 'width=760,height=900');
  if (!popup) return false;
  const listener = (e: MessageEvent): void => {
    if (e.origin !== SETUP_ORIGIN || !e.data || e.data.type !== 'installer-result') return;
    window.removeEventListener('message', listener);
    onFinished();   // read CMConfig again; the message holds no connection values
  };
  window.addEventListener('message', listener);
  return true;
}
```

The message is `{ type: "installer-result", status: "done" | "failed", version, message }`. Never trust it for the connection: **read `CMConfig`**.

Rows the backend writes in `CMConfig` (column `Title`, JSON in `Value`):

| Title | Meaning |
|---|---|
| `AzureBackend` | `{ apiBaseUrl, setupCheckUrl, functionAppName, functionKey, templateVersion }` |
| `azureSetup` | `{ stage: "done", functionAppName, installedAt, completedAt }`. Written **last**. **Connected = this row has `stage: "done"`** |
| `azureInstall` | The setup page's own progress row. Ignore it |

Show:

| State | Screen |
|---|---|
| `azureSetup.stage` is `done` | **Connected** with the version, plus the note about steps E, F (section 5) |
| Anything else | **Not connected** and the **Azure setup** button, for site administrators only, with: "Sign in as a Global Administrator who is Owner of a paid Azure subscription." |
| The list cannot be read | "You do not have access to the settings. Ask your site administrator." |

Add a **Check again** button. On a connected site ask for confirmation first: a new install replaces the old connection (the newest install wins).

**The key:** `functionKey` opens only `GET {setupCheckUrl}` (header `x-functions-key`). Every other endpoint needs the user's token. Still, anyone who can read `CMConfig` can read the key, so limit that list to site owners, and never log or print the key.

## 7. Using the backend

All endpoints are under `apiBaseUrl` from `AzureBackend`. Full request and response shapes are in [SPFX-API.md](SPFX-API.md).

| Endpoint | Who | Purpose |
|---|---|---|
| `POST /manage-mailbox` `{action: "Add"\|"Delete", email}` | managers | Switch a mailbox on or off. `Delete` only switches off; nothing is deleted |
| `POST /mailbox-access` `{mailbox, action: "Add"\|"Remove"\|"List", users[]}` | managers | Full Access, Send As, case agents group |
| `POST /regenerate-draft` `{mailbox, activityId, instruction?}` | managers, and agents with Full Access to that mailbox | A new reply draft for one incoming mail |
| `GET /setup/check` (key) | admins | `ready` and the five checks |

Errors are `{ ok:false, message }`; 401 no or bad token, 403 not allowed, 404 not found, 429 too many calls (limits per person per minute: 20, 10, 6).
Browser calls are allowed only from the customer's SharePoint host.

**What runs by itself, with no SPFx code:** reading new mail, creating cases and activities, saving attachments, the AI summary, the AI reply draft, merging replies into one case, subscription renewal.
The app **never sends mail**.

### Round-robin (assignment)

- **Off by default.** It runs only when the root `CMSettings` list has a row `DispatcherMode` = `azure`. `azure-dry-run` decides and logs but writes nothing. **Only one dispatcher may be on: either this one or the web part's own.**
- Per mailbox subsite: `SLASettings.AssignmentMode` must be `Auto`, and `AssignmentQueueAgents` must hold the agents with `IsActive` = Yes, an `OrderIndex` and a `CapacityPerDay` (or `DailyCapacity` in `SLASettings`).
- An agent counts as **available only while the web part is open**: the web part must write `LastSeen` on the agent's `AssignmentQueueAgents` row at least every 2 minutes (the backend accepts a heartbeat up to 150 seconds old). Without it every agent looks offline and nobody is assigned.
- An agent on **approved** leave (`CMLeave`: `PersonEmail`, `FromDay`, `ToDay`, `Status`) is skipped for those days (both ends included). An agent is matched to leave by email through the leave and team-cover lists.
- Working days and hours come from `BusinessHours` and holidays from `CMHolidays`. **At present they move the SLA deadline only; a case that arrives on a weekend or holiday is still assigned straight away.** (A rule "assign only on working days" is a possible later change.)
- It never assigns a case twice and never overwrites a manual assignment.

## 8. Known behaviour and limits (tested on 31 December 2026 with a real install)

- Real mail went through the whole chain: a case, the AI summary, the reply draft, a reply merged into the same case, a separate case for a new thread, the attachment saved.
- Round-robin gave two waiting cases to two agents, one each, in order, and did not reassign.
- Calls without a token return 401; a person who is neither a manager nor an agent gets 403.
- A new mailbox first shows `pending-access` until Exchange applies the group change (up to 2 hours).
- Mail sent **before** the mailbox is switched on is not read afterwards. Only new mail is processed.
- Not yet tested: the setup page opened from a real web part, a real agent without Full Access, a second customer tenant, other AI models and regions, and the weekend or holiday rule above.

## 9. Test checklist for the SPFx team (use a test site, never a live one)

- [ ] Before setup, the screen shows **Not connected**; the button is visible to site admins only.
- [ ] The button opens the setup page with the right site address at the top, and a blocked pop-up shows a clear message.
- [ ] A user who is not Global Administrator is stopped by the page before anything is created.
- [ ] After the install, the web part shows **Connected** without a page refresh (the `postMessage`, then the re-read of `CMConfig`).
- [ ] Closing the window during the install, then pressing the button again, offers to continue.
- [ ] `GET setupCheckUrl` with the saved key returns `ready: true`; with a wrong key returns 401.
- [ ] After steps E, F and G, a mail to the mailbox from any address becomes a case with a summary and a draft.
- [ ] Regenerate draft works for a manager; an unrelated user gets a clear 403 message.
- [ ] With `DispatcherMode` = `azure`, `AssignmentMode` = Auto and the heartbeat running, waiting cases are assigned in turn.

Report to the backend owner: any message the setup page shows, the exact time, and the contents of `azureInstall` (never the key).

---

## 10. Prompt for the AI coding agent

Copy everything in the block below into the agent that works in the SPFx repository.

```text
You are working in the SPFx solution (the "case management" web part). Your job is to add the Azure setup button, the connection status, and the calls to the Azure backend. Read these four files first, in this order, from the public repository
https://github.com/VeeleadGit/Case-Management (branch main):
  1. docs/SPFX-AGENT-GUIDE.md   (what to build and who does what)
  2. docs/SPFX-DEPLOY-HANDOVER.md   (button code and the CMConfig rows)
  3. docs/SPFX-API.md   (every API call, SharePoint structure, settings)
  4. docs/HOW-IT-WORKS.md   (what the backend does by itself: mail, AI summary and draft, duplicates, round-robin, and how to check each)
Do not guess anything those files state. If they disagree with the code you see, stop and tell me.

WHAT TO BUILD
1. The list CMConfig on the site: column Title (single line of text) and column Value (multiple lines of text, PLAIN TEXT, not rich text). Create it with the site template, with the other lists in guide section 4. The Azure backend never creates lists.
2. A button "Azure setup", visible to site administrators only, with the note "Sign in as a Global Administrator who is Owner of a paid Azure subscription."
   - It calls openAzureSetup(...) from guide section 6 DIRECTLY inside the click handler (no await before it) so the browser does not block the pop-up.
   - siteUrl = the Cases site address; tenantId = this.context.pageContext.aadInfo.tenantId.
   - On the 'installer-result' message (origin must equal https://veeleadgit.github.io), re-read CMConfig. Never take connection values from the message.
   - If window.open returns null, show: "Allow pop-ups for this site, then click Azure setup again."
3. A status screen: read the rows AzureBackend and azureSetup from CMConfig (column Title, JSON in column Value). Connected = azureSetup.stage is "done". Show the version (templateVersion in AzureBackend). Add a "Check again" button. Ask for confirmation before starting a new install on a connected site. On the Connected screen show: "Mail access needs an Exchange administrator to run two scripts once (see docs/TEMPLATE.md)."
4. API calls with AadHttpClient to the customer's API application ID URI (api://...), base URL = AzureBackend.apiBaseUrl: manage-mailbox, mailbox-access, regenerate-draft, exactly as in docs/SPFX-API.md. Add webApiPermissionRequests to config/package-solution.json for the API app, scope access_as_user. Show the server's "message" text on errors. Handle 202 pending-access from manage-mailbox by showing the message.
5. Agent heartbeat for round-robin: while the web part is open, write LastSeen (ISO time) on the signed-in agent's row in AssignmentQueueAgents (of the mailbox subsite) every 60 seconds.

RULES (do not break these)
- Never put the function key, any token or any tenant ID in source code, logs, error messages, analytics or the repository. Read the key from CMConfig at run time only when needed.
- The web part makes NO call to Azure Resource Manager and requests NO Azure permission.
- Do not change the Azure backend, the setup page or the Exchange scripts. If you think they need a change, write it as a note for the backend owner.
- Do not create, delete or edit data in any live site while testing; use a test site.
- The backend never sends mail. Do not add any "send as the backend" feature. Sending mail from the web part, if any, uses the signed-in user's own Graph permissions (SPFX-API.md section 9).
- Keep the user's interface plain: clear text, no emoji, nothing that looks generated.

HOW TO CHECK YOUR WORK
- Typecheck, lint and unit tests pass.
- Walk through the test checklist in guide section 9 on a TEST site and tell me, for each line, PASS, FAIL or NOT TESTED, with the reason. Never write "done" or "ready" for a line you did not test.
- At the end list everything you could not test.
```

## 11. If something goes wrong

| Symptom | Cause and fix |
|---|---|
| Page says the site is missing a list or column | The message names it. Create it in the site template and press the button again. Nothing was changed in Azure |
| "Unusual activity" | Microsoft's block on the subscription (often from many installs in one day). Wait, or open an Azure support request with the tracking id |
| No AI quota | Choose another region or model, or ask for quota in the Azure portal |
| `azureSetup` never appears | Search the function app's logs for `FinishSetup`: it lists the failing checks |
| `manage-mailbox` returns 202 for hours | Steps E and F were not done, or Exchange and Graph are still applying them. Ask the Exchange admin to run `Test-ServicePrincipalAuthorization -Identity <identity object id> -Resource <mailbox>` and check `InScope` is `True` |
| Cases stay "Pending" | `DispatcherMode` is not `azure`, the site's `AssignmentMode` is not `Auto`, the agent list is empty, or no agent has a fresh `LastSeen` |
