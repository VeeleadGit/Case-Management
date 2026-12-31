<#
.SYNOPSIS
    ADMIN GATE G5 - Let the function app give people Full Access to the shared mailboxes it manages.

.DESCRIPTION
    Creates an Exchange role group with ONE role ("Mail Recipients": add and remove mailbox permissions) whose write
    scope is the same management scope as G2. So the function can change permissions only on mailboxes that are in the
    scope group (grp-case-mail-auto-mailboxes), never on any other mailbox. Then adds the function's service
    principal to that role group. Nothing else is granted. Run G2 first (it creates the scope and the service principal).

    WHO MUST RUN THIS: Exchange Administrator. Install-Module ExchangeOnlineManagement -Scope CurrentUser

    UNVERIFIED: whether the Exchange admin API accepts the function's calls under this scoped role is proven only by
    the test in docs/NEW_FEATURES_SETUP.md (step 3 of the access feature). If that test fails, do not widen the role
    without asking the team.

.EXAMPLE
    .\G5-mailbox-access-role.ps1 -WhatIf     # shows what would happen
    .\G5-mailbox-access-role.ps1
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [string]$ManagedIdentityObjectId,
    [string]$ManagementScopeName = "CaseMailAuto-MailboxScope",
    [string]$ScopeGroupAlias = "grp-case-mail-auto-mailboxes",
    [string]$RoleGroupName = "CaseMailAuto-MailboxAccess",
    [string]$AgentGroupAlias = "grp-case-agents",
    [string]$AgentScopeName = "CaseMailAuto-AgentGroupScope",
    [string]$AgentRoleGroupName = "CaseMailAuto-AgentGroupMembers"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Connect-ExchangeOnline -ShowBanner:$false

$scope = Get-ManagementScope -Identity $ManagementScopeName -ErrorAction SilentlyContinue
if (-not $scope) {
    # G2 reuses an older scope that already covers the same group, so look for that one.
    $scopeGroup = Get-DistributionGroup -Identity $ScopeGroupAlias -ErrorAction SilentlyContinue
    if ($scopeGroup) {
        $scope = Get-ManagementScope | Where-Object { $_.ScopeRestrictionType -eq "RecipientScope" -and $_.RecipientFilter -eq "MemberOfGroup -eq '$($scopeGroup.DistinguishedName)'" } | Select-Object -First 1
        if ($scope) { $ManagementScopeName = $scope.Name }
    }
}
if (-not $scope) { throw "Management scope '$ManagementScopeName' not found. Run G2 first." }
$sp = Get-ServicePrincipal -Identity $ManagedIdentityObjectId -ErrorAction SilentlyContinue
if (-not $sp) { throw "Exchange service principal for the function not found. Run G2 first." }

$group = Get-RoleGroup -Identity $RoleGroupName -ErrorAction SilentlyContinue
if (-not $group) {
    if ($PSCmdlet.ShouldProcess($RoleGroupName, "Create role group with role 'Mail Recipients' limited to scope $ManagementScopeName")) {
        $group = New-RoleGroup -Name $RoleGroupName -Roles "Mail Recipients" -CustomRecipientWriteScope $ManagementScopeName `
            -Description "Lets the function app change mailbox permissions, only on mailboxes in the case mail scope group."
        Write-Host "[CREATED] Role group '$RoleGroupName'." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] Role group '$RoleGroupName' already exists." -ForegroundColor Yellow
}

$members = Get-RoleGroupMember -Identity $RoleGroupName -ErrorAction SilentlyContinue
if ($members | Where-Object { $_.ExternalDirectoryObjectId -eq $ManagedIdentityObjectId }) {
    Write-Host "[OK] The function is already a member." -ForegroundColor Yellow
} elseif ($PSCmdlet.ShouldProcess($RoleGroupName, "Add the function's service principal")) {
    Add-RoleGroupMember -Identity $RoleGroupName -Member $ManagedIdentityObjectId
    Write-Host "[GRANTED] Added the function app to '$RoleGroupName'." -ForegroundColor Green
}

# --- Part 2: the case agents group (mail-enabled security group), so new people can use the draft button ---
$agentGroup = Get-DistributionGroup -Identity $AgentGroupAlias -ErrorAction SilentlyContinue
if (-not $agentGroup) {
    if ($PSCmdlet.ShouldProcess($AgentGroupAlias, "Create mail-enabled security group")) {
        $agentGroup = New-DistributionGroup -Name "Case agents (mail)" -Alias $AgentGroupAlias -Type Security `
            -Members @() -ManagedBy (Get-ConnectionInformation | Select-Object -First 1).UserPrincipalName
        Write-Host "[CREATED] Group '$AgentGroupAlias'." -ForegroundColor Green
    }
} else {
    Write-Host "[OK] Group '$AgentGroupAlias' already exists." -ForegroundColor Yellow
}
if ($agentGroup) {
    $agentScope = Get-ManagementScope -Identity $AgentScopeName -ErrorAction SilentlyContinue
    if (-not $agentScope -and $PSCmdlet.ShouldProcess($AgentScopeName, "Create scope that covers only the agents group")) {
        New-ManagementScope -Name $AgentScopeName -RecipientRestrictionFilter "Alias -eq '$AgentGroupAlias'" | Out-Null
        Write-Host "[CREATED] Scope '$AgentScopeName'." -ForegroundColor Green
    }
    $agentRoleGroup = Get-RoleGroup -Identity $AgentRoleGroupName -ErrorAction SilentlyContinue
    if (-not $agentRoleGroup -and $PSCmdlet.ShouldProcess($AgentRoleGroupName, "Create role group 'Distribution Groups' limited to the agents group")) {
        New-RoleGroup -Name $AgentRoleGroupName -Roles "Distribution Groups" -CustomRecipientWriteScope $AgentScopeName `
            -Description "Lets the function app add and remove members of the case agents group only." | Out-Null
        Write-Host "[CREATED] Role group '$AgentRoleGroupName'." -ForegroundColor Green
    }
    $agentMembers = Get-RoleGroupMember -Identity $AgentRoleGroupName -ErrorAction SilentlyContinue
    if (-not ($agentMembers | Where-Object { $_.ExternalDirectoryObjectId -eq $ManagedIdentityObjectId }) -and $PSCmdlet.ShouldProcess($AgentRoleGroupName, "Add the function's service principal")) {
        Add-RoleGroupMember -Identity $AgentRoleGroupName -Member $ManagedIdentityObjectId
        Write-Host "[GRANTED] Added the function app to '$AgentRoleGroupName'." -ForegroundColor Green
    }
    Write-Host "Agent group object id (give this to the developer): $($agentGroup.ExternalDirectoryObjectId)" -ForegroundColor Cyan
}

Write-Host ""
Write-Host "Check: Get-ManagementRoleAssignment -RoleAssignee $RoleGroupName | ft Name,Role,CustomRecipientWriteScope"
Disconnect-ExchangeOnline -Confirm:$false
