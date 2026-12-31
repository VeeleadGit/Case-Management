# Install guide (for the customer's admin)

The install is done from the **Azure setup** button in the case management web part. No command is run.

## Before you click
| Step | Who | What |
|---|---|---|
| A | Entra admin | Run `scripts/admin/E1-entra-api-app-and-groups.ps1`. It creates the API app registration and the managers group. Note the printed **API application ID URI** and the **group id** |
| B | SPFx / SharePoint team | The site must hold the lists in docs/SPFX-DEPLOY-HANDOVER.md section 3, including `CMConfig` |
| C | The person who clicks | Must be **Global Administrator** and **Owner** of a paid Azure subscription with AI model quota (free trials have none) |

## Install
1. In the web part press **Azure setup**. A setup page opens. Sign in. The first time, Microsoft asks you to accept "Contract AI Installer".
2. Choose the subscription, region, AI model and a short name. Enter the API application ID URI, the managers group id and your company mail domains.
3. Press **Install**. The page creates the Azure resources, then gives the app access to this one site only, then installs the code. About 15 to 20 minutes. If you close the window, open **Azure setup** again and choose **Continue**.
4. Within 2 to 10 minutes after the code installs, the app tests SharePoint, every list and column and the AI model. Only if all pass it writes `AzureBackend` and then `azureSetup` (`"stage":"done"`) into `CMConfig`. The web part then shows **Connected**.

## What the app is allowed to do
| Permission | What it allows |
|---|---|
| Graph **Sites.Selected**, role **write** on the one site | Read and write that one SharePoint site only |
| **Exchange.ManageAsApp** | Run Exchange commands limited to the roles an Exchange admin gives it. Alone it reads no mail |
| **Cognitive Services OpenAI User** on its AI account | Call the AI model. No key exists |

`Mail.Read` is never granted in Entra. Mail is read only through an Exchange mailbox scope.

## After the install: mail access (one time, by an Exchange administrator)
The setup page cannot give the app mail access, because that limit lives in Exchange. The person who runs this needs the **Exchange Administrator** role (a Global Administrator can add it to their own account in Entra, and it takes a few minutes to apply). Without it Exchange does not offer the commands and the scripts stop at once.

1. Run `scripts/admin/G2-exchange-rbac-scope.ps1` with the app's identity object ID and application ID (both are shown on the final page; add `-SkipExchangeManageAsApp -GrantExchangeAdminRole`). If another install in the tenant already made the mailbox scope, the script reuses it.
2. Run `scripts/admin/G5-mailbox-access-role.ps1` with the same object ID.
3. For each mailbox: add it to the group `grp-case-mail-auto-mailboxes` (`Add-DistributionGroupMember -Identity grp-case-mail-auto-mailboxes -Member <mailbox> -BypassSecurityGroupManagerCheck`), then switch it on in the web part. If the web part says "pending access", wait: the app retries every 15 minutes, and Exchange and Graph can take up to 2 hours to apply the change.

Adding and removing people's access later is done from the web part.

## Update and uninstall
Run **Azure setup** again with the same short name and subscription: a newer install replaces the older one. To uninstall, delete the resource group, then remove the app's site permission.

## Problems
| Symptom | Fix |
|---|---|
| "Unusual activity" on the AI account | Microsoft's check on the subscription. Open an Azure support request with the tracking id, or try again later. Do not install many times in one day |
| No AI quota | Choose another region or model, or request quota in the Azure portal |
| Pop-up blocked | Allow pop-ups for the SharePoint site and press the button again |
| Not Global Administrator or not Owner | The page says so before it creates anything |
| No `azureSetup` row after 15 minutes | Search the function app logs for `FinishSetup`. It lists the failing checks |

## Not yet verified
Models other than gpt-4.1-mini, regions other than South India, the Exchange admin scripts in a clean tenant, and an install through the real page by a customer.
