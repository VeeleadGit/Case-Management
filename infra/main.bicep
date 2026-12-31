// Case management mail automation: one-click template.
//
// Builds: storage, Log Analytics + Application Insights, Azure OpenAI with one model deployment, a Flex Consumption
// Function App with a system-assigned identity, the app settings and function keys, the role that lets the identity
// call the model, the app's Microsoft Graph permissions (Bicep Graph extension), the one-site SharePoint grant, and
// finally the code package from the GitHub release.
//
// It must be deployed by a Global Administrator who is Owner of the subscription: the Graph grants need that.
// It never creates SharePoint lists, mailboxes or Exchange objects, and never reads or writes mail.
extension microsoftGraphV1

targetScope = 'resourceGroup'

// ---- Basics ----

@minLength(3)
@maxLength(12)
@description('Short name (lowercase letters and digits) used to build every resource name.')
param appName string

param location string = resourceGroup().location

@description('Address of the SharePoint site that holds the Cases structure, e.g. https://contoso.sharepoint.com/sites/Cases')
param siteUrl string

@description('Directory (tenant) ID of the SharePoint tenant.')
param tenantId string = tenant().tenantId

// ---- Azure OpenAI ----

@description('Chat model, chosen in the form from the models offered in the region.')
param modelName string = 'gpt-4.1-mini'
param modelVersion string = '2025-04-14'
@description('Thousand tokens per minute.')
param modelCapacity int = 30
@description('Create the model deployment. Turn off when you redeploy to update the code and the model already exists (Azure may refuse to re-apply it).')
param deployModel bool = true
@description('Name of the model deployment the app calls.')
param modelDeploymentName string = 'summary'

// ---- Who may call the API, and which mail to handle ----

@description('Application ID URI of the API app registration (api://<client id>).')
param apiAudience string
@description('Object ID of the Entra group allowed to manage mailboxes.')
param allowedCallerGroup string
@description('Object ID of the case agents group (may use the draft button). Empty = managers only.')
param allowedAgentGroup string = ''
@description('Exchange alias of the case agents group the app adds people to. Empty = people are not added to a group.')
param exchangeAgentGroup string = ''
param exchangeScopeGroup string = 'grp-case-mail-auto-mailboxes'
@description('Comma-separated company domains. Mail from these senders is not saved.')
param internalDomains string
@description('Comma-separated domains that may be added as mailboxes and given access.')
param allowedEmailDomains string
param controlListName string = 'SharedMailboxAddress'
@description('Internal name of the column that holds the mailbox address in the control list.')
param controlListEmailColumn string = 'SharedMailAddress'
param attachmentsLibrary string = 'MailAttachments'

@description('Role the app gets on the one SharePoint site: read, write, manage or fullcontrol. The least that works is write.')
@allowed([ 'read', 'write' ])
param siteRole string = 'write'
param configListName string = 'CMConfig'

// ---- Code ----

@description('Code package of this version, attached to the GitHub release.')
param packageUri string = 'https://github.com/${loadJsonContent('release.json').repo}/releases/download/${loadJsonContent('release.json').tag}/app.zip'
@description('Optional: email address that receives failure alerts. Empty = no alert.')
param alertEmail string = ''

// ---- Names ----

var suffix = take(uniqueString(resourceGroup().id), 6)
var names = {
  storage: toLower('st${appName}${suffix}')
  func: 'func-${appName}-${suffix}'
  plan: 'plan-${appName}-${suffix}'
  appi: 'appi-${appName}-${suffix}'
  law: 'log-${appName}-${suffix}'
  aoai: 'oai-${appName}-${suffix}'
}
var deployContainer = 'app-package'
var siteParts = split(replace(replace(siteUrl, 'https://', ''), 'http://', ''), '/')
var siteHost = siteParts[0]
var sitePath = '/${join(filter(skip(siteParts, 1), (p) => !empty(p)), '/')}'
var tags = { project: 'case management mail automation' }

// ---- Monitoring ----

resource law 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: names.law
  location: location
  tags: tags
  properties: { sku: { name: 'PerGB2018' }, retentionInDays: 30 }
}

resource appi 'Microsoft.Insights/components@2020-02-02' = {
  name: names.appi
  location: location
  kind: 'web'
  tags: tags
  properties: { Application_Type: 'web', WorkspaceResourceId: law.id }
}

// ---- Storage (Functions runtime, code package, mail queues) ----

resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: names.storage
  location: location
  kind: 'StorageV2'
  sku: { name: 'Standard_LRS' }
  tags: tags
  properties: {
    minimumTlsVersion: 'TLS1_2'
    supportsHttpsTrafficOnly: true
    allowBlobPublicAccess: false
  }
}

resource blobService 'Microsoft.Storage/storageAccounts/blobServices@2023-05-01' = {
  parent: storage
  name: 'default'
}

resource container 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = {
  parent: blobService
  name: deployContainer
  properties: { publicAccess: 'None' }
}

resource queueService 'Microsoft.Storage/storageAccounts/queueServices@2023-05-01' = {
  parent: storage
  name: 'default'
}

resource mailQueue 'Microsoft.Storage/storageAccounts/queueServices/queues@2023-05-01' = {
  parent: queueService
  name: 'mail-notifications'
}

resource poisonQueue 'Microsoft.Storage/storageAccounts/queueServices/queues@2023-05-01' = {
  parent: queueService
  name: 'mail-notifications-poison'
}

// ---- Azure OpenAI (no API keys: the function's identity calls it) ----

resource aoai 'Microsoft.CognitiveServices/accounts@2024-10-01' = {
  name: names.aoai
  location: location
  kind: 'OpenAI'
  sku: { name: 'S0' }
  tags: tags
  properties: {
    customSubDomainName: names.aoai
    publicNetworkAccess: 'Enabled'
    disableLocalAuth: true
  }
}

resource model 'Microsoft.CognitiveServices/accounts/deployments@2024-10-01' = if (deployModel) {
  parent: aoai
  name: modelDeploymentName
  sku: { name: 'GlobalStandard', capacity: modelCapacity }
  properties: { model: { format: 'OpenAI', name: modelName, version: modelVersion } }
}

// ---- Function App (Flex Consumption, Linux, Node 24) ----

var storageConnection = 'DefaultEndpointsProtocol=https;AccountName=${storage.name};AccountKey=${storage.listKeys().keys[0].value};EndpointSuffix=${environment().suffixes.storage}'

resource plan 'Microsoft.Web/serverfarms@2024-04-01' = {
  name: names.plan
  location: location
  kind: 'functionapp'
  tags: tags
  sku: { name: 'FC1', tier: 'FlexConsumption' }
  properties: { reserved: true }
}

// The settings the site needs to be created. The full list follows in the "appsettings" resource.
// Signs the Graph subscription clientState. Derived from the storage account key, so it is secret and stays the
// same when the template is deployed again (a new value would make every existing subscription fail its check).
var webhookSecret = '${uniqueString(storage.listKeys().keys[0].value, 'a')}${uniqueString(storage.listKeys().keys[0].value, 'b')}${uniqueString(storage.listKeys().keys[0].value, 'c')}'

// Function keys the template creates itself (stable on redeploy). The graph-webhook key goes into the Graph webhook URL;
// the setup key is the one saved in the config list for the front end.
var webhookKeyValue = '${uniqueString(storage.listKeys().keys[0].value, 'k1')}${uniqueString(storage.listKeys().keys[0].value, 'k2')}${uniqueString(storage.listKeys().keys[0].value, 'k3')}'
var setupKeyValue = '${uniqueString(storage.listKeys().keys[0].value, 's1')}${uniqueString(storage.listKeys().keys[0].value, 's2')}${uniqueString(storage.listKeys().keys[0].value, 's3')}'

var coreSettings = {
  AzureWebJobsStorage: storageConnection
  DEPLOYMENT_STORAGE_CONNECTION_STRING: storageConnection
  APPLICATIONINSIGHTS_CONNECTION_STRING: appi.properties.ConnectionString
}

resource func 'Microsoft.Web/sites@2024-04-01' = {
  name: names.func
  location: location
  kind: 'functionapp,linux'
  tags: tags
  identity: { type: 'SystemAssigned' }
  properties: {
    serverFarmId: plan.id
    httpsOnly: true
    functionAppConfig: {
      deployment: {
        storage: {
          type: 'blobContainer'
          value: '${storage.properties.primaryEndpoints.blob}${deployContainer}'
          authentication: {
            type: 'StorageAccountConnectionString'
            storageAccountConnectionStringName: 'DEPLOYMENT_STORAGE_CONNECTION_STRING'
          }
        }
      }
      runtime: { name: 'node', version: '24' }
      scaleAndConcurrency: { maximumInstanceCount: 100, instanceMemoryMB: 2048 }
    }
    siteConfig: {
      minTlsVersion: '1.2'
      ftpsState: 'Disabled'
      cors: {
        // The browser preflight is answered by the platform, so these must be exact origins.
        allowedOrigins: [ 'https://${siteHost}' ]
        supportCredentials: false
      }
      appSettings: [
        { name: 'AzureWebJobsStorage', value: storageConnection }
        { name: 'DEPLOYMENT_STORAGE_CONNECTION_STRING', value: storageConnection }
        { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', value: appi.properties.ConnectionString }
      ]
    }
  }
  dependsOn: [ container, mailQueue, poisonQueue ]
}

var appSettings = union(coreSettings, {
  TENANT_ID: tenantId
  SP_SITE_HOSTNAME: siteHost
  SP_SITE_PATH: sitePath
  CONTROL_LIST_NAME: controlListName
  CONTROL_LIST_EMAIL_COLUMN: controlListEmailColumn
  ATTACHMENTS_LIBRARY: attachmentsLibrary
  WEBHOOK_BASE_URL: 'https://${func.properties.defaultHostName}'
  WEBHOOK_SECRET: webhookSecret
  WEBHOOK_FUNCTION_KEY: webhookKeyValue
  SETUP_KEY: setupKeyValue
  FUNCTION_APP_NAME: names.func
  TEMPLATE_VERSION: loadJsonContent('release.json').tag
  CONFIG_LIST_NAME: configListName
  INTERNAL_DOMAINS: internalDomains
  ALLOWED_EMAIL_DOMAINS: allowedEmailDomains
  ALLOWED_CALLER_GROUP: allowedCallerGroup
  SPFX_ALLOWED_ORIGIN: 'https://${siteHost}'
  API_AUDIENCE: apiAudience
  EXCHANGE_SCOPE_GROUP: exchangeScopeGroup
  AZURE_OPENAI_ENDPOINT: aoai.properties.endpoint
  AZURE_OPENAI_DEPLOYMENT: modelDeploymentName
}, empty(allowedAgentGroup) ? {} : { ALLOWED_AGENT_GROUP: allowedAgentGroup }, empty(exchangeAgentGroup) ? {} : { EXCHANGE_AGENT_GROUP: exchangeAgentGroup })

resource settings 'Microsoft.Web/sites/config@2024-04-01' = {
  parent: func
  name: 'appsettings'
  properties: appSettings
}

// ---- The identity may call the model ----

resource openAiUser 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: aoai
  name: guid(aoai.id, func.id, '5e0bd9bd-7b93-4f28-af87-19fc36ad61bd')
  properties: {
    principalId: func.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', '5e0bd9bd-7b93-4f28-af87-19fc36ad61bd') // Cognitive Services OpenAI User
  }
}

// ---- Microsoft Graph permissions of the app (Bicep Graph extension) ----
// A new identity needs a short time before Graph can see it; the wait avoids "not a valid reference update".

resource wait 'Microsoft.Resources/deploymentScripts@2023-08-01' = {
  name: 'wait-for-identities'
  location: location
  kind: 'AzureCLI'
  tags: tags
  properties: { azCliVersion: '2.63.0', retentionInterval: 'PT1H', timeout: 'PT10M', cleanupPreference: 'Always', scriptContent: 'sleep 90' }
  dependsOn: [ func, siteGranter ]
}

resource graphSp 'Microsoft.Graph/servicePrincipals@v1.0' existing = { appId: '00000003-0000-0000-c000-000000000000' }
resource exchangeSp 'Microsoft.Graph/servicePrincipals@v1.0' existing = { appId: '00000002-0000-0ff1-ce00-000000000000' }

// Sites.Selected: the app can reach only the SharePoint sites it is given (the one site below). No tenant-wide SharePoint access.
resource appSitesSelected 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  principalId: func.identity.principalId
  resourceId: graphSp.id
  appRoleId: '883ea226-0bf2-4a8f-9f9d-92c9162a727d'
  dependsOn: [ wait ]
}

// Exchange.ManageAsApp: lets the app run Exchange admin commands, limited by the Exchange roles an admin gives it (scope group).
// It does NOT allow reading mail by itself. Mail access comes only from the Exchange mailbox scope.
resource appExchange 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  principalId: func.identity.principalId
  resourceId: exchangeSp.id
  appRoleId: 'dc50a0fb-09a3-484d-be87-e023b12c6440'
  dependsOn: [ wait ]
}

// ---- One-site SharePoint access ----
// Bicep cannot create a per-site permission, so a small script does it, signed in as a helper identity that holds two
// tenant-wide rights only for the minutes it needs them. The script removes both rights before it ends. The helper
// then has no permission at all.

resource siteGranter 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: 'id-${appName}-sitegranter-${suffix}'
  location: location
  tags: tags
}

resource granterSites 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  principalId: siteGranter.properties.principalId
  resourceId: graphSp.id
  appRoleId: 'a82116e5-55eb-4c41-a434-62fe8a61c773' // Sites.FullControl.All (temporary)
  dependsOn: [ wait ]
}

resource granterRoles 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  principalId: siteGranter.properties.principalId
  resourceId: graphSp.id
  appRoleId: '06b708a9-e830-4db3-a914-8e69da51d44f' // AppRoleAssignment.ReadWrite.All (temporary, removed last)
  dependsOn: [ wait ]
}

resource granterRead 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  principalId: siteGranter.properties.principalId
  resourceId: graphSp.id
  appRoleId: '9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30' // Application.Read.All (temporary, read only)
  dependsOn: [ wait ]
}

resource siteGrant 'Microsoft.Resources/deploymentScripts@2023-08-01' = {
  name: 'grant-site-access'
  location: location
  kind: 'AzureCLI'
  tags: tags
  identity: { type: 'UserAssigned', userAssignedIdentities: { '${siteGranter.id}': {} } }
  properties: {
    azCliVersion: '2.63.0'
    retentionInterval: 'PT1H'
    timeout: 'PT45M'
    cleanupPreference: 'Always'
    environmentVariables: [
      { name: 'GRANT_CLIENT_ID', value: siteGranter.properties.clientId }
      { name: 'APP_OBJECT_ID', value: func.identity.principalId }
      { name: 'APP_NAME', value: func.name }
      { name: 'SITE_URL', value: siteUrl }
      { name: 'SITE_ROLE', value: siteRole }
      { name: 'ARRW_ROLE', value: '06b708a9-e830-4db3-a914-8e69da51d44f' }
    ]
    scriptContent: loadTextContent('site-grant.sh')
  }
  dependsOn: [ granterSites, granterRoles, granterRead, appSitesSelected ]
}

// ---- Code ----

resource code 'Microsoft.Web/sites/extensions@2024-04-01' = {
  parent: func
  name: 'onedeploy'
  properties: { packageUri: packageUri, remoteBuild: false }
  dependsOn: [ settings, openAiUser, siteGrant, appExchange ]
}

// Function keys, created after the code is installed. The graph-webhook key is the one in WEBHOOK_FUNCTION_KEY.
resource webhookKey 'Microsoft.Web/sites/host/functionKeys@2023-12-01' = {
  name: '${func.name}/default/graphwebhook'
  properties: { value: webhookKeyValue }
  dependsOn: [ code ]
}

resource setupKey 'Microsoft.Web/sites/host/functionKeys@2023-12-01' = {
  name: '${func.name}/default/setup'
  properties: { value: setupKeyValue }
  dependsOn: [ code ]
}

module alerts 'alerts.bicep' = if (!empty(alertEmail)) {
  name: 'alerts'
  params: {
    location: location
    appInsightsName: appi.name
    namePrefix: '${appName}-${suffix}'
    alertEmail: alertEmail
  }
}

// ---- Outputs ----

output apiBaseUrl string = 'https://${func.properties.defaultHostName}/api'
output setupCheckUrl string = 'https://${func.properties.defaultHostName}/api/setup/check'
output functionAppName string = func.name
output functionAppResourceId string = func.id
@description('Object ID of the Function App identity: the installer page and the admin scripts grant it access.')
output grantTo string = func.identity.principalId
output managedIdentityObjectId string = func.identity.principalId
output templateVersion string = loadJsonContent('release.json').tag
output permissions string = 'Granted by this template: Microsoft Graph Sites.Selected plus write on the one SharePoint site you gave, Exchange.ManageAsApp, and Cognitive Services OpenAI User on the AI account. Mail is read only through the Exchange mailbox scope (docs/TEMPLATE.md step C); no mail permission is granted in Entra.'
output nextSteps string = 'Wait 5 to 10 minutes. The app then checks SharePoint, every list and column and the AI model, and saves its addresses and function key in the config list; the azureSetup row with stage done appears last.'
