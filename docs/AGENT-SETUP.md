# Checklist for an AI agent doing the setup

Ground rules: never print secrets or the function key; never delete anything you did not create; do not change a SharePoint site or Entra without the owner's go-ahead; at most one real install per day per subscription (use `az deployment group validate` for other tests); read docs/TEMPLATE.md first.

1. Confirm the admin is a Global Administrator and Owner of the subscription.
2. Confirm the SharePoint site holds the lists in docs/SPFX-DEPLOY-HANDOVER.md section 3, including `CMConfig`.
3. Run `scripts/admin/E1-entra-api-app-and-groups.ps1` and note the API application ID URI and managers group id.
4. The admin opens the setup page (README.md) from the web part and installs. Do not install for them with a script.
5. After the page says it is done, wait 10 minutes and read `CMConfig`: `azureSetup` must say `"stage":"done"`. If not, read the `FinishSetup` messages in Application Insights.
6. Run `G2` and `G5` with the identity from the install.
7. Add a test mailbox in the web part and send one mail. A case must appear.
