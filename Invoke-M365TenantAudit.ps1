#Requires -Version 5.1
<#
.SYNOPSIS
    Read-only Microsoft 365 tenant audit for assessments and tenant-to-tenant (T2T) migration planning.

.DESCRIPTION
    Inventories users, licensing (direct vs group-based), Exchange Online, OneDrive (per user),
    SharePoint, Teams, groups and tenant policies (Conditional Access, auth methods, cross-tenant
    access, etc.). Outputs CSV + JSON per area and a summary HTML with prioritised findings.

    Shared tenant? Use -Domain to scope users, mailboxes, OneDrive, groups, teams and sites to
    one or more domains. Tenant-wide objects (policies, transport rules, connectors) cannot be
    split by domain and are always exported in full.

.PARAMETER Domain          One or more domains to scope to (UPN/mail domain). Omit for whole tenant.
.PARAMETER OutputPath      Parent folder for results. A timestamped subfolder is created.
.PARAMETER InactiveDays    Days without sign-in to treat a licensed user as inactive. Default 90.
.PARAMETER Modules         Sections to run. Default: all.
.PARAMETER IncludeGuests   Include guest users in the user inventory.
.PARAMETER IncludeMailboxPermissions  Full Access / Send As for ALL mailboxes (default: non-user mailboxes only).
.PARAMETER IncludeSPODetail   Use the SharePoint Online module for per-site sharing/lock state + tenant settings.
.PARAMETER IncludeTeamsPolicies  Use the MicrosoftTeams module to export Teams policies + per-user assignments.
.PARAMETER DisableReportConcealment  Temporarily turns off "conceal user names" in M365 usage reports
                           (needed to get real UPNs) and restores it afterwards. Needs Global/Reports admin.
.PARAMETER TenantId        Optional tenant ID/domain for Connect-MgGraph (useful for partner/GDAP access).
.PARAMETER UseDeviceCode   Sign in with a device code (browser on any device) instead of the pop-up.
.PARAMETER DisableWAM      Turn off Windows Account Manager sign-in (fixes many 'One or more errors occurred' failures).

.EXAMPLE
    .\Invoke-M365TenantAudit.ps1 -OutputPath C:\Audits
.EXAMPLE
    .\Invoke-M365TenantAudit.ps1 -Domain contoso.co.ke,contoso.com -DisableReportConcealment -IncludeMailboxPermissions
.EXAMPLE
    .\Invoke-M365TenantAudit.ps1 -Modules Licensing,Users,Policies

.NOTES
    Install once:  Install-Module Microsoft.Graph, ExchangeOnlineManagement -Scope CurrentUser
    Optional:      Microsoft.Online.SharePoint.PowerShell (Windows PowerShell 5.1), MicrosoftTeams
    Everything is read-only except the optional report-concealment toggle.
#>
[CmdletBinding()]
param(
    [string[]]$Domain,
    [string]$OutputPath = '.\M365-Tenant-Audit',
    [int]$InactiveDays = 90,
    [ValidateSet('Licensing', 'Users', 'Exchange', 'OneDrive', 'SharePoint', 'Teams', 'Groups', 'Policies')]
    [string[]]$Modules = @('Licensing', 'Users', 'Exchange', 'OneDrive', 'SharePoint', 'Teams', 'Groups', 'Policies'),
    [switch]$IncludeGuests,
    [switch]$IncludeMailboxPermissions,
    [switch]$IncludeSPODetail,
    [switch]$IncludeTeamsPolicies,
    [switch]$DisableReportConcealment,
    [string]$TenantId,
    [switch]$UseDeviceCode,
    [switch]$DisableWAM
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

# ----------------------------------------------------------------------------- state & helpers
. (Join-Path $PSScriptRoot "parts\00-Helpers.ps1")

# ----------------------------------------------------------------------------- setup
$stamp = Get-Date -Format 'yyyyMMdd-HHmm'
$script:Out = Join-Path $OutputPath "audit-$stamp"
New-Item -ItemType Directory -Path (Join-Path $script:Out 'raw') -Force | Out-Null
$script:Out = (Resolve-Path $script:Out).Path

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    throw 'Microsoft.Graph module missing. Run: Install-Module Microsoft.Graph -Scope CurrentUser'
}
$needExo = $Modules -contains 'Exchange'
if ($needExo -and -not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    throw 'ExchangeOnlineManagement missing. Run: Install-Module ExchangeOnlineManagement -Scope CurrentUser (or drop Exchange from -Modules)'
}

$scopes = @(
    'User.Read.All', 'Group.Read.All', 'Directory.Read.All', 'Organization.Read.All', 'Domain.Read.All',
    'AuditLog.Read.All', 'Reports.Read.All', 'Policy.Read.All', 'Application.Read.All',
    'RoleManagement.Read.Directory', 'Team.ReadBasic.All', 'Channel.ReadBasic.All',
    'SharePointTenantSettings.Read.All', 'DeviceManagementConfiguration.Read.All',
    'DeviceManagementManagedDevices.Read.All'
)
if ($DisableReportConcealment) { $scopes += 'ReportSettings.ReadWrite.All' } else { $scopes += 'ReportSettings.Read.All' }

Write-Step 'Connecting to Microsoft Graph'
if ($DisableWAM) { try { Set-MgGraphOption -DisableLoginByWAM $true } catch { Write-Warn 'Set-MgGraphOption unavailable - update Microsoft.Graph.Authentication.' } }
$cp = @{ Scopes = $scopes; NoWelcome = $true; ContextScope = 'Process' }
if ($TenantId) { $cp.TenantId = $TenantId }
if ($UseDeviceCode) { $cp.UseDeviceAuthentication = $true }
try { Connect-MgGraph @cp | Out-Null }
catch {
    $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
    throw "Graph sign-in failed: $($e.Message)`nTry -DisableWAM or -UseDeviceCode, and check module versions (see README troubleshooting)."
}
$ctx = Get-MgContext
if (-not $ctx) { throw 'Not connected to Microsoft Graph.' }
Write-Host "    Signed in as $($ctx.Account) | Tenant $($ctx.TenantId)"
$missingScopes = @($scopes | Where-Object { $ctx.Scopes -notcontains $_ })
if ($missingScopes.Count) { Write-Warn "Scopes not granted (related sections may fail): $($missingScopes -join ', ')" }

$connected = @{ Exo = $false; Spo = $false; Teams = $false }
$concealmentChanged = $false

try {
    try { $org = Get-MgOrganization | Select-Object -First 1 }
    catch {
        $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
        throw "Get-MgOrganization failed: $($e.Message)"
    }
    $initialDomain = ($org.VerifiedDomains | Where-Object { $_.IsInitial }).Name
    $tenantPrefix = $initialDomain -replace '\.onmicrosoft\.com$', ''
    Write-Host "    Tenant: $($org.DisplayName) ($($org.Id)) | Initial domain: $initialDomain"
    if ($Domain.Count) { Write-Host "    Domain filter: $($Domain -join ', ')" -ForegroundColor Green }
    else { Write-Host '    Domain filter: none (whole tenant)' -ForegroundColor Green }

    # Usage reports hide UPNs by default
    $rs = Try-Get { Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/admin/reportSettings' }
    if ($rs -and $rs.displayConcealedNames) {
        if ($DisableReportConcealment) {
            Invoke-MgGraphRequest -Method PATCH -Uri 'https://graph.microsoft.com/v1.0/admin/reportSettings' -Body @{ displayConcealedNames = $false } | Out-Null
            $concealmentChanged = $true
            Write-Warn 'Report name concealment turned OFF for this run (will be restored at the end).'
            Start-Sleep -Seconds 10
        }
        else {
            Write-Warn 'Usage reports are concealing user names - per-user mailbox/OneDrive/Teams data will not match. Re-run with -DisableReportConcealment.'
            $script:Errors.Add([pscustomobject]@{ Section = 'Setup'; Error = 'Report concealment is ON; usage data cannot be matched to users.' })
        }
    }

    # ------------------------------------------------------------------------- SKUs
    $skus = @(Get-MgSubscribedSku -All)
    foreach ($s in $skus) { $script:SkuPart["$($s.SkuId)"] = $s.SkuPartNumber }

    # ------------------------------------------------------------------------- users (always; scoping base)
    Write-Step 'Loading users'
    $props = 'id', 'displayName', 'userPrincipalName', 'mail', 'accountEnabled', 'userType', 'department', 'jobTitle',
             'companyName', 'officeLocation', 'usageLocation', 'createdDateTime', 'onPremisesSyncEnabled',
             'assignedLicenses', 'licenseAssignmentStates', 'proxyAddresses', 'lastPasswordChangeDateTime'
    try { $allUsers = @(Get-MgUser -All -PageSize 999 -Property ($props + 'signInActivity')) }
    catch {
        Write-Warn 'signInActivity unavailable (needs Entra ID P1+). Continuing without sign-in data.'
        $allUsers = @(Get-MgUser -All -PageSize 999 -Property $props)
    }
    foreach ($u in $allUsers) { $script:IdName[$u.Id] = $u.UserPrincipalName }

    $users = @($allUsers | Where-Object {
            if ($_.UserType -eq 'Guest') { [bool]$IncludeGuests }
            else { (Test-InScope $_.UserPrincipalName) -or (Test-InScope $_.Mail) }
        })
    $userByUpn = @{}
    foreach ($u in $users) { $userByUpn[$u.UserPrincipalName.ToLower()] = $u }
    function Test-UserInScope([string]$Upn) { if ($Upn) { $userByUpn.ContainsKey($Upn.ToLower()) } else { $false } }
    Write-Host "    $($users.Count) users in scope (of $($allUsers.Count) in tenant)"

    # ------------------------------------------------------------------------- SECTIONS (each file honours -Modules)
    . (Join-Path $PSScriptRoot "parts\10-Licensing-Users.ps1")
    . (Join-Path $PSScriptRoot "parts\20-Exchange.ps1")
    . (Join-Path $PSScriptRoot "parts\30-OneDrive.ps1")
    . (Join-Path $PSScriptRoot "parts\40-SharePoint.ps1")
    . (Join-Path $PSScriptRoot "parts\50-Groups.ps1")
    . (Join-Path $PSScriptRoot "parts\60-Teams.ps1")
    . (Join-Path $PSScriptRoot "parts\70-Policies.ps1")

    # ------------------------------------------------------------------------- SUMMARY
    Write-Step 'Writing summary'
    Export-Csv2 'findings' ($script:Findings | Sort-Object { switch ($_.Severity) { 'High' { 0 } 'Medium' { 1 } 'Low' { 2 } default { 3 } } }, Area)
    Export-Csv2 'audit-errors' $script:Errors
    $enc = { param($s) [System.Net.WebUtility]::HtmlEncode("$s") }
    $frag = {
        param($rows)
        $list = @($rows | ForEach-Object { $_ })
        if ($list.Count -eq 0) { return '<p><em>None</em></p>' }
        ($list | ConvertTo-Html -Fragment) -join "`n"
    }
    $sorted = @($script:Findings | Sort-Object { switch ($_.Severity) { 'High' { 0 } 'Medium' { 1 } 'Low' { 2 } default { 3 } } }, Area)
    $skuFile = Join-Path $script:Out '01-license-skus.csv'
    $skuHtml = if (Test-Path $skuFile) { & $frag (Import-Csv $skuFile | Select-Object SkuPartNumber, FriendlyName, Purchased, ConsumedTenantWide, AvailableTenantWide, AssignedInScope) } else { '<p><em>Not collected</em></p>' }
    $scopeText = if ($Domain.Count) { "Domain filter: $($Domain -join ', ')" } else { 'Whole tenant' }
    $html = @"
<!DOCTYPE html><html><head><meta charset="utf-8"><title>M365 Tenant Audit - $(& $enc $org.DisplayName)</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222}h1{margin-bottom:0}h2{border-bottom:2px solid #0078d4;padding-bottom:4px;margin-top:32px}
table{border-collapse:collapse;font-size:13px;margin:8px 0}th{background:#0078d4;color:#fff;text-align:left}td,th{border:1px solid #ccc;padding:4px 8px}
.meta{color:#555}</style></head><body>
<h1>Microsoft 365 Tenant Audit</h1>
<p class="meta">$(& $enc $org.DisplayName) | $(& $enc $initialDomain) | $(& $enc $scopeText) | Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') | Users in scope: $($users.Count) | Inactive threshold: $InactiveDays days</p>
<h2>Findings</h2>$(& $frag $sorted)
<h2>License SKUs</h2>$skuHtml
<h2>Collected data</h2>$(& $frag ($script:Counts.GetEnumerator() | ForEach-Object { [pscustomobject]@{ Dataset = $_.Key; Rows = $_.Value } }))
<h2>Sections that failed or were skipped</h2>$(& $frag $script:Errors)
<p class="meta">Tenant-wide objects (policies, transport rules, connectors, apps) are exported in full and are not filtered by domain. Group-owned SharePoint sites are matched to a domain by owner only.</p>
</body></html>
"@
    $htmlPath = Join-Path $script:Out 'Audit-Summary.html'
    $html | Set-Content -Path $htmlPath -Encoding UTF8

    Write-Host ''
    Write-Host "Done. Output: $script:Out" -ForegroundColor Green
    Write-Host "Open: $htmlPath" -ForegroundColor Green
    if ($script:Errors.Count) { Write-Warn "$($script:Errors.Count) section(s) had errors - see audit-errors.csv (usually missing admin role, licence or module)." }
}
finally {
    if ($concealmentChanged) {
        Try-Get { Invoke-MgGraphRequest -Method PATCH -Uri 'https://graph.microsoft.com/v1.0/admin/reportSettings' -Body @{ displayConcealedNames = $true } } | Out-Null
        Write-Host 'Report name concealment restored.' -ForegroundColor Green
    }
    if ($connected.Exo) { Try-Get { Disconnect-ExchangeOnline -Confirm:$false } | Out-Null }
    if ($connected.Spo) { Try-Get { Disconnect-SPOService } | Out-Null }
    if ($connected.Teams) { Try-Get { Disconnect-MicrosoftTeams } | Out-Null }
    Try-Get { Disconnect-MgGraph } | Out-Null
}
