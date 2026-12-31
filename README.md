# Case management mail automation

An Azure Function app that turns mail in shared mailboxes (careers@, hr@ ...) into cases in SharePoint, writes an AI summary and a reply draft, assigns cases round-robin and merges duplicates. It never sends mail.

**One click install:** [Deploy to Azure](https://portal.azure.com/#create/Microsoft.Template/uri/https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FCase-Management%2Fv1.0.0%2Finfra%2Fazuredeploy.json/createUIDefinitionUri/https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FCase-Management%2Fv1.0.0%2Finfra%2FcreateUiDefinition.json)

The SPFx web part opens this link. A **Global Administrator who is Owner of a paid subscription** fills the form and presses **Create**. No command is run afterwards.

**SPFx team: start with [docs/SPFX-TEAM-GUIDE.md](docs/SPFX-TEAM-GUIDE.md).** Customer install guide: [docs/TEMPLATE.md](docs/TEMPLATE.md).

## What the form asks
Resource group, region, short name, AI model, SharePoint site address, and (from the access step) the API audience and the managers group. When the portal asks "Do you trust the authors' code?", choose **Yes**, or the model list stays empty.

## What it builds
Function app (Flex Consumption, Node 24) with its own identity, storage, Application Insights, an Azure OpenAI account with one model, and the app code from the GitHub release.

## What it grants (and what that allows)
| Permission | What it allows |
|---|---|
| Graph **Sites.Selected** + **write on the one site you entered** | Read and write that one SharePoint site only. Nothing else in SharePoint |
| **Exchange.ManageAsApp** | Run Exchange admin commands, limited to the Exchange roles an admin gives it (the mailbox scope group). Alone it reads no mail |
| **Cognitive Services OpenAI User** on its AI account | Call the AI model. No key exists |

Mail is read only through an Exchange mailbox scope (docs/TEMPLATE.md). `Mail.Read` is never granted in Entra.

To give the app its one-site access, the template creates a helper identity that holds two tenant-wide rights for a few minutes while a script runs, then removes them. The helper keeps no permission afterwards. This is why a Global Administrator must deploy.

## When it is finished
Within about 10 minutes the app checks SharePoint, every list and column, and the AI model. Only if all pass it saves its address and function key in the `CMConfig` list and writes the row `azureSetup` with `"stage": "done"` last.

## Cost
Pay per use. The AI model and a small storage account are the main costs. The install creates a new resource group and does not touch existing resources.
