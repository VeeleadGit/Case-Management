# Case management mail automation

An Azure Function app that turns mail in shared mailboxes (careers@, hr@ ...) into cases in SharePoint, writes an AI summary and a reply draft, assigns cases round-robin and merges duplicates. It never sends mail.

**Install:** the **Azure setup** button in the SPFx web part opens the setup page (`https://veeleadgit.github.io/Case-Management/installer/?site=<site address>&tenant=<tenant id>`). A **Global Administrator who is Owner of a paid subscription** signs in, chooses where to install and presses **Install**. No command is run.

**SPFx team: start with [docs/SPFX-AGENT-GUIDE.md](docs/SPFX-AGENT-GUIDE.md)** (it has a ready prompt for an AI coding agent), then [docs/SPFX-TEAM-GUIDE.md](docs/SPFX-TEAM-GUIDE.md). Customer install guide: [docs/TEMPLATE.md](docs/TEMPLATE.md).

## What the page asks
Subscription, region, AI model, short name, the API application ID URI, the managers group id, and your company mail domains.

## What it builds
Function app (Flex Consumption, Node 24) with its own identity, storage, Application Insights and an Azure OpenAI account with one model, in a new resource group. Then the page gives the app its access and installs the app code from the GitHub release. The template holds Azure resources only, never Microsoft Graph permissions.

## What it grants (and what that allows)
| Permission | What it allows |
|---|---|
| Graph **Sites.Selected** + **write on the one site you entered** | Read and write that one SharePoint site only. Nothing else in SharePoint |
| **Exchange.ManageAsApp** | Run Exchange admin commands, limited to the Exchange roles an admin gives it (the mailbox scope group). Alone it reads no mail |
| **Cognitive Services OpenAI User** on its AI account | Call the AI model. No key exists |

Mail is read only through an Exchange mailbox scope (docs/TEMPLATE.md). `Mail.Read` is never granted in Entra.

The page grants these with the admin's own sign-in. It also removes any wider SharePoint right (`Sites.*.All`) from the app.

## When it is finished
A timer in the app runs every 2 minutes after the install. It checks SharePoint, every list and column, and the AI model. Only if all pass it saves its address and function key in the `CMConfig` list (readable by anyone with read on that list: keep it to site owners) and writes the row `azureSetup` with `"stage": "done"` last.

## Cost
Pay per use. The AI model and a small storage account are the main costs. The install creates a new resource group and does not touch existing resources.
