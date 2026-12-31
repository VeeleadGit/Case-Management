<#
.SYNOPSIS
    ADMIN GATE G2 — Configure Exchange Online RBAC for Applications & mailbox scope group.

.DESCRIPTION
    WHAT THIS DOES:
      1. Inspects whether legacy Application Access Policies exist in Exchange Online
         and reports whether RBAC for Applications (modern) or Application Access Policy
         is currently in use.
      2. (Optional, requires Global Admin / Privileged Role Admin) Grants the Entra app
         role `Exchange.ManageAsApp` on Office 365 Exchange Online to the Function App's
         managed identity so it can call Exchange Online admin operations.
      3. Creates (idempotently) the mail-enabled security group
         `grp-case-mail-auto-mailboxes` which defines the exact set of mailboxes the
         Function App is allowed to read.
      4. Creates (idempotently) an Exchange Management Scope (`CaseMailAuto-MailboxScope`)
         filtered strictly to members of `grp-case-mail-auto-mailboxes`.
      5. Registers the Function App's managed identity as an Exchange Service Principal.
      6. Assigns `Application Mail.Read` (RBAC for Applications) scoped strictly to
         `CaseMailAuto-MailboxScope` so the Function App can NEVER read mailboxes outside
         that group.
      7. Optionally assigns an Exchange management role (`Recipient Management` or a
         custom role) if `-GrantExchangeAdminRole` is specified so `ManageMailbox` can
         convert user mailboxes to shared mailboxes and add mailboxes to the scope group.

    WHY THIS IS NEEDED:
      Without this Exchange RBAC scope, granting Microsoft Graph `Mail.Read` would allow
      the app to read every mailbox in the tenant. Never grant `Mail.Read` in Entra; use only this scoped assignment.

    WHO MUST RUN THIS:
      - Exchange Administrator (steps 1, 3–7 in Exchange Online PowerShell).
      - Global Administrator or Privileged Role Administrator (step 2: `Exchange.ManageAsApp`
        Entra app role assignment, unless skipped with `-SkipExchangeManageAsApp`).

    PREREQUISITES:
      Install-Module ExchangeOnlineManagement -Scope CurrentUser
      Install-Module Microsoft.Graph.Applications -Scope CurrentUser  # needed for step 2

.EXAMPLE
    .\G2-exchange-rbac-scope.ps1 -ManagedIdentityAppId "<APP_ID_FROM_G1_OR_ENTRA>"
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [string]$TenantId,
    [Parameter(Mandatory = $true)]
    [string]$ManagedIdentityObjectId,
    [Parameter(Mandatory = $true)]
    [string]$ManagedIdentityAppId,
    [string]$ScopeGroupAlias = "grp-case-mail-auto-mailboxes",
    [string]$ScopeGroupDisplayName = "Case Mail Auto Scoped Mailboxes",
    [string]$ManagementScopeName = "CaseMailAuto-MailboxScope",
    [switch]$SkipExchangeManageAsApp,
    [switch]$GrantExchangeAdminRole
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Well-known Office 365 Exchange Online AppId
$ExchangeOnlineAppId = "00000002-0000-0ff1-ce00-000000000000"

# --- Step 1 (Entra): Grant Exchange.ManageAsApp (requires Global/Privileged Role Admin) ---
if (-not $SkipExchangeManageAsApp) {
    Write-Host "Step 1: Checking/granting Exchange.ManageAsApp in Entra ID..." -ForegroundColor Cyan
    Connect-MgGraph -TenantId $TenantId -Scopes "AppRoleAssignment.ReadWrite.All", "Application.Read.All" | Out-Null

    $exoSp = Get-MgServicePrincipal -Filter "appId eq '$ExchangeOnlineAppId'"
    if (-not $exoSp) {
        throw "Could not find Office 365 Exchange Online service principal ($ExchangeOnlineAppId)."
    }

    $manageAsAppRole = $exoSp.AppRoles | Where-Object {
        $_.Value -eq "Exchange.ManageAsApp" -and $_.AllowedMemberTypes -contains "Application"
    } | Select-Object -First 1

    if (-not $manageAsAppRole) {
        throw "AppRole 'Exchange.ManageAsApp' not found on Exchange Online service principal."
    }

    $existing = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityObjectId |
        Where-Object { $_.ResourceId -eq $exoSp.Id -and $_.AppRoleId -eq $manageAsAppRole.Id }

    if ($existing) {
        Write-Host "[OK] Exchange.ManageAsApp is already assigned." -ForegroundColor Yellow
    } elseif ($PSCmdlet.ShouldProcess($ManagedIdentityObjectId, "Assign Exchange.ManageAsApp")) {
        New-MgServicePrincipalAppRoleAssignment `
            -ServicePrincipalId $ManagedIdentityObjectId `
            -PrincipalId $ManagedIdentityObjectId `
            -ResourceId $exoSp.Id `
            -AppRoleId $manageAsAppRole.Id | Out-Null
        Write-Host "[GRANTED] Exchange.ManageAsApp assigned." -ForegroundColor Green
    }
} else {
    Write-Warning "Skipped Exchange.ManageAsApp assignment (-SkipExchangeManageAsApp). Ensure a Global/Privileged Role Admin grants it if Exchange admin automation is required."
}

# --- Step 2: Connect to Exchange Online ---
Write-Host ""
Write-Host "Step 2: Connecting to Exchange Online..." -ForegroundColor Cyan
Connect-ExchangeOnline -ShowBanner:$false

# --- Step 3: Check legacy Application Access Policies vs RBAC for Applications ---
Write-Host ""
Write-Host "Step 3: Checking for legacy Application Access Policies..." -ForegroundColor Cyan
$legacyPolicies = @(Get-ApplicationAccessPolicy -ErrorAction SilentlyContinue)
if ($legacyPolicies.Count -gt 0) {
    Write-Warning "Found $($legacyPolicies.Count) legacy Application Access Policy entries in this tenant."
    Write-Warning "Note: Microsoft recommends RBAC for Applications; legacy Application Access Policies are deprecated and do not conflict unless targeting the same AppId ($ManagedIdentityAppId)."
    $legacyForThisApp = $legacyPolicies | Where-Object { $_.AppId -eq $ManagedIdentityAppId }
    if ($legacyForThisApp) {
        Write-Warning "An existing legacy ApplicationAccessPolicy targets this AppId!"
    }
} else {
    Write-Host "[OK] No legacy Application Access Policies found. Using modern RBAC for Applications." -ForegroundColor Green
}

# --- Step 4: Create mail-enabled security group (idempotent) ---
Write-Host ""
Write-Host "Step 4: Ensuring mail-enabled security group '$ScopeGroupAlias'..." -ForegroundColor Cyan
$group = Get-DistributionGroup -Identity $ScopeGroupAlias -ErrorAction SilentlyContinue
if (-not $group) {
    if ($PSCmdlet.ShouldProcess($ScopeGroupAlias, "Create mail-enabled security group")) {
        $group = New-DistributionGroup `
            -Name $ScopeGroupDisplayName `
            -Alias $ScopeGroupAlias `
            -Type Security
        Write-Host "[CREATED] Mail-enabled security group '$($group.PrimarySmtpAddress)'." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] Group '$ScopeGroupAlias' already exists ($($group.PrimarySmtpAddress))." -ForegroundColor Yellow
}

$groupDn = $group.DistinguishedName
Write-Host "Group DistinguishedName: $groupDn"

# --- Step 5: Create Exchange Management Scope filtered to group membership ---
Write-Host ""
Write-Host "Step 5: Ensuring Exchange Management Scope '$ManagementScopeName'..." -ForegroundColor Cyan
$scope = Get-ManagementScope -Identity $ManagementScopeName -ErrorAction SilentlyContinue
$recipientFilter = "MemberOfGroup -eq '$groupDn'"
if (-not $scope) {
    # Another install in this tenant may already have made a scope with the same filter (Exchange refuses a duplicate): reuse it.
    $same = Get-ManagementScope | Where-Object { $_.ScopeRestrictionType -eq "RecipientScope" -and $_.RecipientFilter -eq $recipientFilter } | Select-Object -First 1
    if ($same) {
        $scope = $same
        $ManagementScopeName = $same.Name
        Write-Host "[OK] Reusing the existing management scope '$ManagementScopeName' (same filter)." -ForegroundColor Yellow
    }
}
if (-not $scope) {
    if ($PSCmdlet.ShouldProcess($ManagementScopeName, "Create ManagementScope with filter $recipientFilter")) {
        $scope = New-ManagementScope `
            -Name $ManagementScopeName `
            -RecipientRestrictionFilter $recipientFilter
        Write-Host "[CREATED] Management scope '$ManagementScopeName'." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] Management scope '$ManagementScopeName' already exists (Filter: $($scope.RecipientFilter))." -ForegroundColor Yellow
}

# --- Step 6: Register Managed Identity as an Exchange Service Principal ---
Write-Host ""
Write-Host "Step 6: Ensuring Exchange Service Principal for the function app..." -ForegroundColor Cyan
$exoAppSp = Get-ServicePrincipal -Identity $ManagedIdentityObjectId -ErrorAction SilentlyContinue
if (-not $exoAppSp) {
    if ($PSCmdlet.ShouldProcess($ManagedIdentityObjectId, "Register Exchange ServicePrincipal")) {
        $exoAppSp = New-ServicePrincipal `
            -AppId $ManagedIdentityAppId `
            -ObjectId $ManagedIdentityObjectId `
            -DisplayName "the function app"
        Write-Host "[CREATED] Exchange Service Principal registered." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] Exchange Service Principal already registered." -ForegroundColor Yellow
}

# --- Step 7: Assign scoped Application Mail.Read (RBAC for Applications) ---
Write-Host ""
Write-Host "Step 7: Assigning scoped 'Application Mail.Read'..." -ForegroundColor Cyan
# One assignment per function app, so a second install in the same tenant gets its own.
$assignmentName = "CaseMailAuto-AppMailRead-" + $ManagedIdentityObjectId.Substring(0, 8)
$existingRoleAssignment = Get-ManagementRoleAssignment -Identity $assignmentName -ErrorAction SilentlyContinue
if (-not $existingRoleAssignment) {
    if ($PSCmdlet.ShouldProcess($assignmentName, "Assign Application Mail.Read scoped to $ManagementScopeName")) {
        New-ManagementRoleAssignment `
            -Name $assignmentName `
            -App $ManagedIdentityObjectId `
            -Role "Application Mail.Read" `
            -CustomResourceScope $ManagementScopeName | Out-Null
        Write-Host "[GRANTED] 'Application Mail.Read' scoped to '$ManagementScopeName'." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] Role assignment '$assignmentName' already exists." -ForegroundColor Yellow
}

# --- Step 8 (Optional): Grant Exchange admin role for converting mailboxes & managing group ---
Write-Host ""
if ($GrantExchangeAdminRole) {
    Write-Host "Step 8: Checking Exchange admin role assignment for mailbox conversion & group management..." -ForegroundColor Cyan
    Write-Warning "For least privilege, consider creating a custom Exchange role limited to Set-Mailbox (Type=Shared) and Add-DistributionGroupMember rather than full Recipient Management."
    $roleGroup = Get-RoleGroup -Identity "Recipient Management"
    $members = Get-RoleGroupMember -Identity "Recipient Management"
    if ($members | Where-Object { $_.ExternalDirectoryObjectId -eq $ManagedIdentityObjectId -or $_.Guid -eq $exoAppSp.Guid }) {
        Write-Host "[OK] Service principal is already in Recipient Management." -ForegroundColor Yellow
    } elseif ($PSCmdlet.ShouldProcess("Recipient Management", "Add the function app service principal")) {
        Add-RoleGroupMember -Identity $roleGroup.Identity -Member $ManagedIdentityObjectId
        Write-Host "[GRANTED] Added the function app to Recipient Management." -ForegroundColor Green
    }
} else {
    Write-Host "Step 8: Skipped Exchange admin role assignment (pass -GrantExchangeAdminRole or create a custom least-privilege role for Set-Mailbox / Add-DistributionGroupMember)." -ForegroundColor Yellow
}

Write-Host ""
Write-Host "Verification summary (read-only):" -ForegroundColor Cyan
Write-Host "  - Scope group email (for EXCHANGE_SCOPE_GROUP_EMAIL): $($group.PrimarySmtpAddress)"
Write-Host "  - Run Test-ServicePrincipalAuthorization -Identity $ManagedIdentityObjectId -Resource <test-mailbox> after adding a test mailbox to the group."
Write-Host "  - Next: verify the scope (a call for a mailbox outside the group must return 403). Do NOT grant Mail.Read in Entra."
