# Checklist for an AI agent doing the setup

Ground rules: never print secrets or the function key; never delete anything you did not create; do not change a SharePoint site or Entra without the owner's go-ahead; read docs/TEMPLATE.md first.

1. Confirm the admin is a Global Administrator and Owner of the subscription.
2. Confirm the SharePoint site holds the lists in docs/SPFX-API.md section 8 and the list `CMConfig` (`Title`, `Value`).
3. Run `scripts/admin/E1-entra-api-app-and-groups.ps1` and note the API audience and managers group id.
4. Open the Deploy link in README.md. Fill the form. Press Create.
5. After the deployment succeeds, wait 10 minutes and read `CMConfig`: the `azureSetup` row must say `"stage":"done"`. If it does not, read the `FinishSetup` messages in Application Insights.
6. Run `G2` and `G5` with the managed identity object id from the outputs.
7. In the web part add a test mailbox and send one mail. A case must appear.
