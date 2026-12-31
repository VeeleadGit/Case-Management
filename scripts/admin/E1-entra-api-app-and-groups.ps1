<#
.SYNOPSIS
    Step E1 (run FIRST, before the installer) - Entra objects the app needs: the API app registration and the
    "Mail automation managers" group. Prints the three values the installer asks for.

.DESCRIPTION
    Creates (or finds, by name) in your tenant:
      1. An app registration "Case mail automation API" that:
           - exposes the scope access_as_user (this is what the SPFx web part signs in with),
           - puts the user's security groups in the token (groups claim),
           - has a Single-page application redirect URI for your SharePoint address,
           - requests these DELEGATED Microsoft Graph permissions and grants admin consent for the organisation:
             User.Read, Mail.Send, Mail.Send.Shared, Mail.ReadWrite.Shared, Presence.Read.All, User.ReadBasic.All
      2. A security group "Mail automation managers" (the people who may switch mailboxes on or give access).
    It never grants Mail.Read or Mail.ReadWrite as application permissions and creates no secret or certificate.
    Run with -WhatIf first: it only prints what it would do.

    WHO MUST RUN THIS: a Global Administrator or Privileged Role Administrator.
    PREREQUISITE: Install-Module Microsoft.Graph.Applications, Microsoft.Graph.Groups,
                  Microsoft.Graph.Identity.SignIns -Scope CurrentUser

    NOT YET VERIFIED in a fresh tenant: this script has been written from the Microsoft Graph PowerShell
    documentation and has not been run end to end. Read the output of -WhatIf and check the result in the Entra
    admin centre (App registrations > Case mail automation API > Expose an API / API permissions).

.EXAMPLE
    .\E1-entra-api-app-and-groups.ps1 -TenantId <tenant id> -SharePointOrigin https://contoso.sharepoint.com -WhatIf
    .\E1-entra-api-app-and-groups.ps1 -TenantId <tenant id> -SharePointOrigin https://contoso.sharepoint.com
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)][ValidatePattern('^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$')]
    [string]$TenantId,
    [Parameter(Mandatory = $true)][ValidatePattern('^https://[a-zA-Z0-9-]+\.sharepoint\.com/?$')]
    [string]$SharePointOrigin,
    [string]$AppName = "Case mail automation API",
    [string]$ManagersGroupName = "Mail automation managers"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$GraphAppId = "00000003-0000-0000-c000-000000000000"
# Delegated Microsoft Graph permission IDs (verified against Microsoft Graph).
$Delegated = [ordered]@{
    "User.Read"             = "e1fe6dd8-ba31-4d61-89e7-88639da4683d"
    "Mail.Send"             = "e383f46e-2787-4529-855e-0e479a3ffac0"
    "Mail.Send.Shared"      = "a367ab51-6b49-43bf-a716-a1fb06d2a174"
    "Mail.ReadWrite.Shared" = "5df07973-7d5d-46ed-9847-1271055cbd51"
    "Presence.Read.All"     = "9c7a330d-35b3-4aa1-963d-cb2b9f927841"
    "User.ReadBasic.All"    = "b340eb25-3456-403f-be2f-af7a0d370277"
}
$redirect = $SharePointOrigin.TrimEnd('/') + "/"

Connect-MgGraph -TenantId $TenantId -Scopes "Application.ReadWrite.All", "Group.ReadWrite.All", "GroupMember.Read.All", "DelegatedPermissionGrant.ReadWrite.All" -NoWelcome

# --- 1. The API app registration ---
$app = Get-MgApplication -Filter "displayName eq '$AppName'" | Select-Object -First 1
if (-not $app) {
    if ($PSCmdlet.ShouldProcess($AppName, "Create app registration with scope access_as_user and the delegated Graph permissions")) {
        $scopeId = [guid]::NewGuid().ToString()
        $app = New-MgApplication -DisplayName $AppName -SignInAudience "AzureADMyOrg" `
            -GroupMembershipClaims "SecurityGroup" `
            -Spa @{ RedirectUris = @($redirect) } `
            -Api @{
                RequestedAccessTokenVersion = 2
                Oauth2PermissionScopes      = @(@{
                    Id                      = $scopeId
                    Value                   = "access_as_user"
                    Type                    = "User"
                    IsEnabled               = $true
                    AdminConsentDisplayName = "Use the case mail automation API as the signed-in user"
                    AdminConsentDescription = "Lets the web part call the case mail automation API on behalf of the signed-in user."
                    UserConsentDisplayName  = "Use the case mail automation API"
                    UserConsentDescription  = "Lets the web part call the case mail automation API for you."
                })
            } `
            -RequiredResourceAccess @(@{
                ResourceAppId  = $GraphAppId
                ResourceAccess = @($Delegated.Values | ForEach-Object { @{ Id = $_; Type = "Scope" } })
            })
        Update-MgApplication -ApplicationId $app.Id -IdentifierUris @("api://$($app.AppId)")
        Write-Host "[CREATED] App registration '$AppName' ($($app.AppId))." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] App registration '$AppName' already exists ($($app.AppId)). Check its settings by hand." -ForegroundColor Yellow
}

# --- 2. Enterprise application (service principal) and admin consent for the organisation ---
if ($app) {
    $sp = Get-MgServicePrincipal -Filter "appId eq '$($app.AppId)'" | Select-Object -First 1
    if (-not $sp -and $PSCmdlet.ShouldProcess($AppName, "Create the enterprise application")) {
        $sp = New-MgServicePrincipal -AppId $app.AppId
    }
    if ($sp) {
        $graphSp = Get-MgServicePrincipal -Filter "appId eq '$GraphAppId'"
        $grants = Get-MgOauth2PermissionGrant -Filter "clientId eq '$($sp.Id)'"
        function Grant($resourceId, $scope) {
            if ($grants | Where-Object { $_.ResourceId -eq $resourceId -and $_.ConsentType -eq "AllPrincipals" }) { return }
            if ($PSCmdlet.ShouldProcess($scope, "Grant admin consent for the organisation")) {
                New-MgOauth2PermissionGrant -ClientId $sp.Id -ConsentType "AllPrincipals" -ResourceId $resourceId -Scope $scope | Out-Null
            }
        }
        Grant $graphSp.Id ($Delegated.Keys -join " ")
        Grant $sp.Id "access_as_user"
    }
}

# --- 3. The managers group ---
$group = Get-MgGroup -Filter "displayName eq '$ManagersGroupName'" | Select-Object -First 1
if (-not $group) {
    if ($PSCmdlet.ShouldProcess($ManagersGroupName, "Create security group")) {
        $group = New-MgGroup -DisplayName $ManagersGroupName -MailEnabled:$false -SecurityEnabled:$true -MailNickname "mailautomationmanagers"
        Write-Host "[CREATED] Group '$ManagersGroupName'." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] Group '$ManagersGroupName' already exists." -ForegroundColor Yellow
}

Write-Host ""
Write-Host "Give these to the installer:" -ForegroundColor Cyan
if ($app)   { Write-Host "  API application ID URI .......... api://$($app.AppId)" }
if ($group) { Write-Host "  Managers group object ID ........ $($group.Id)" }
Write-Host "Add the people who manage mailboxes to '$ManagersGroupName'. The case agents group comes from the Exchange step (G5)."
Disconnect-MgGraph | Out-Null
