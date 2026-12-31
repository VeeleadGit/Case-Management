# SPFx handover: the Azure setup button

## 1. The button
Open this link (new tab). The Azure portal shows the install form.

```
https://portal.azure.com/#create/Microsoft.Template/uri/https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FCase-Management%2Fv1.0.0%2Finfra%2Fazuredeploy.json/createUIDefinitionUri/https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FCase-Management%2Fv1.0.0%2Finfra%2FcreateUiDefinition.json
```

`window.open(url, "_blank", "noopener")`. Nothing else is needed: no popup, no Azure permission in the web part.

## 2. Before the button works, the site needs
- All lists from docs/SPFX-API.md section 8.
- A list named **CMConfig** with `Title` (single line of text) and `Value` (multiple lines, **plain text**). Create it with your site template. The app never creates lists.

## 3. What the web part reads afterwards
Rows in `CMConfig` (column `Title`, JSON in `Value`):

| Title | Value |
|---|---|
| `AzureBackend` | `{"apiBaseUrl", "setupCheckUrl", "functionAppName", "functionKey", "templateVersion"}` |
| `azureSetup` | `{"stage":"done","completedAt":"..."}`. Written **last**, only after every check passed |

Poll `CMConfig` every 30 seconds after the button is pressed. Show **Connected** when `azureSetup` has `stage: "done"`; then use `apiBaseUrl` for the API calls in SPFX-API.md. `functionKey` is only for `GET {setupCheckUrl}` (header `x-functions-key`). Keep `CMConfig` readable by admins only: the key is a secret.

## 4. Test checklist
1. Press the button as a Global Admin; Create.
2. After 15 to 25 minutes plus 5 to 10 minutes, `azureSetup` shows done and `AzureBackend` has a working `apiBaseUrl`.
3. `GET setupCheckUrl` with the saved key returns `ready: true`; with a wrong key returns 401.
4. A non-admin cannot finish the deployment (Graph grants fail).

## 5. Not yet verified
Opening the portal form from the web part, the portal form itself (the install was tested by deploying the template directly), and more than one customer tenant.
