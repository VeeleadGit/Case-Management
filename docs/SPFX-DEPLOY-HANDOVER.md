# SPFx handover: the Azure setup button

Version `v1.0.1`. The customer installs the backend from an **Azure setup** button in the web part. The button opens our setup
page in a pop-up. When the install works, the backend writes its address and key into the `CMConfig` list and SPFx reads
them from there. SPFx makes no Azure calls and needs no extra permissions in its package.

## 1. What happens, in order
| # | Who | What |
|---|---|---|
| 1 | SPFx | Creates the lists and columns (section 3) |
| 2 | Customer's Global Administrator | Clicks **Azure setup**, signs in, chooses where to install, clicks **Install** |
| 3 | Setup page | Creates the Azure resources, gives the app access to this one site, installs the code |
| 4 | Backend (timer, every 2 minutes) | Tests SharePoint, every list and column and the AI model. Only if all pass, writes the rows in section 4 |
| 5 | SPFx | Reads `CMConfig` again and shows **Connected** |

## 2. Code
```typescript
const SETUP_ORIGIN = 'https://veeleadgit.github.io';
const SETUP_PAGE = `${SETUP_ORIGIN}/Case-Management/installer/`;

/** Opens the setup page. Returns false when the browser blocked the pop-up. */
export function openAzureSetup(siteUrl: string, tenantId: string, onFinished: () => void): boolean {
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
Call `openAzureSetup` directly in the click handler, or the browser blocks the pop-up. `siteUrl` must look like
`https://name.sharepoint.com/sites/…`; the root site and subsites are not supported. `tenantId` is `pageContext.aadInfo.tenantId`.
Show the button to site administrators only, with the note "Sign in as a Global Administrator who is Owner of a paid Azure subscription."
Add **Check again** in case the pop-up was closed.

## 3. Names that must exist
The backend finds lists by their web address, so the address must match. The display name can be anything.

| Address in the site | Columns |
|---|---|
| `Lists/CMConfig` | `Title` (single line of text), `Value` (multiple lines, **plain text**). Create it with your site template; the app never creates lists |
| `Lists/CMSettings` | `Title`, `Value` (as today) |
| `Lists/SharedMailboxAddress` | `SharedMailAddress`, `FlowActivated`, `SubscriptionId`, `SubscriptionExpiry`, `SentSubscriptionId`, `SentSubscriptionExpiry`, `ListId`, `SiteAddress`, `IsPaused`, `LastError` |
| each mailbox's case site | `AssignmentQueue` (`LastAgentId`, `LeaseOwner`, `LeaseUntil`), `AssignmentQueueAgents` (`Agent`, `IsActive`, `OrderIndex`, `CapacityPerDay`), `SLASettings` (`AssignmentMode`, `DailyCapacity`) and the case lists in SPFX-API.md section 8 |

The setup page checks the first three and names anything missing before it creates anything in Azure. The backend checks the rest.
Nothing is missing today on the test site except `CMConfig`.

## 4. Rows the backend writes in `CMConfig`
Column `Title` is the row name; column `Value` is JSON.

| Title | Value |
|---|---|
| `AzureBackend` | `{"apiBaseUrl", "setupCheckUrl", "functionAppName", "functionKey", "templateVersion"}` |
| `azureSetup` | `{"stage":"done","functionAppName","installedAt","completedAt"}`. Written **last**, only after every check passed |
| `azureInstall` | The setup page's own progress row so an admin can continue after closing the window. Ignore it |

Show **Connected** when `azureSetup.stage` is `done`. A newer install replaces the older one's rows. `functionKey` only opens
`GET {setupCheckUrl}` (header `x-functions-key`); the other endpoints use the signed-in user's token (SPFX-API.md).

**Who can read the key:** anyone who can read `CMConfig`. Limit that list to site owners.

## 5. One manual step after the install: mail access
The setup page cannot give the app mail access, because that limit lives in Exchange. After **Connected**, an Exchange or Global
administrator runs two scripts once (`scripts/admin/G2-exchange-rbac-scope.ps1`, then `G5-mailbox-access-role.ps1`, details in
docs/TEMPLATE.md) and waits about 15 minutes. Show this as the last line on the "Connected" screen. Until then the **add mailbox**
and **mailbox access** buttons are refused by Exchange. Adding and removing mailboxes later needs no PowerShell.

## 6. Test checklist
- [ ] Before setup the screen shows **Not connected**.
- [ ] The button opens the setup page with the right site address at the top.
- [ ] After the install the web part shows **Connected** without a page refresh.
- [ ] Closing the window during the install, then clicking again, offers to continue.
- [ ] A user who is not a site administrator does not see the button.
- [ ] `GET setupCheckUrl` with the saved key returns `ready: true`; with a wrong key returns 401.

## 7. Not yet verified
The button inside a real web part, and installs in more than one customer tenant.
