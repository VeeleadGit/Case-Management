# Install guide (for the customer's admin)

## Before you click
| Step | Who | What |
|---|---|---|
| A | Entra admin | Run `scripts/admin/E1-entra-api-app-and-groups.ps1`. It creates the API app registration and the managers group. Note the printed **API audience** and **group id** |
| B | Exchange admin | Run `scripts/admin/G2-exchange-rbac-scope.ps1` after the install (mail access, below) |
| C | Exchange admin | Run `scripts/admin/G5-mailbox-access-role.ps1` after the install (mailbox access and the case agents group) |
| D | SPFx / SharePoint team | The site must already hold the lists in docs/SPFX-API.md section 8 **and a list `CMConfig`** with columns `Title` (single line) and `Value` (multiple lines, plain text) |

## Install
1. In the SPFx web part press **Azure setup**. The Azure portal opens the form.
2. Sign in as a Global Administrator who is Owner of the subscription.
3. Fill the form. Choose a region that offers your AI model. Create a **new** resource group.
4. Press **Create**. It takes about 15 to 25 minutes.
5. Wait 5 to 10 minutes. The row `azureSetup` with `"stage": "done"` appears in `CMConfig`. The web part reads it.

## Mail access (after the install)
The template cannot grant mail access. An Exchange admin runs `G2` with the **Managed identity object id** from the deployment outputs, then `G5`. Wait about 15 minutes. Then add mailboxes in the web part.

## Update
Redeploy a newer version into the same resource group. Turn **Create the model deployment** off, because Azure may refuse to re-apply an existing model.

## Uninstall
Delete the resource group. Then a SharePoint admin removes the app's site permission (Microsoft Graph: delete the permission on the site for the function app).

## Problems
| Symptom | Cause and fix |
|---|---|
| "Unusual activity" on the AI account | Microsoft's anti-abuse check on the subscription. Open an Azure support request with the tracking id, or try later |
| Deployment fails at the Graph grants | The person is not a Global Administrator |
| No `azureSetup` row after 15 minutes | Open the function app logs and search `FinishSetup`. It lists the failing checks (a missing list or column, the AI model, or SharePoint access) |
| Model list is empty | Choose **Yes** at the portal trust prompt |

## Not yet verified
A subscription that has never used deployment scripts (the resource provider for container instances must be registered), models other than gpt-4.1-mini, other regions, and the Exchange admin scripts in a clean tenant.
