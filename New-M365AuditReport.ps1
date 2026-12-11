#Requires -Version 5.1
<#
.SYNOPSIS
    Turns an Invoke-M365TenantAudit.ps1 output folder into an executive assessment report:
    scored dashboard, findings with recommendations, phased remediation roadmap, business case
    and (optionally) tenant-to-tenant migration readiness with a wave plan.

.DESCRIPTION
    Reads the CSV/JSON files produced by the audit - no tenant connection or sign-in needed, so it is safe
    to run offline or on the consultant's machine. Produces:
      M365-Assessment-Report.html   self-contained report (open in a browser, Print > Save as PDF)
      remediation-plan.csv          roadmap items with owner/target-date columns for tracking
      migration-waves.csv           per-user wave assignment (T2T-Migration scenario only)
      report-summary.json           scores and key figures (for dashboards / re-use)

.PARAMETER AuditPath      Audit folder (audit-YYYYMMDD-HHmm). Default: newest audit-* folder under -AuditRoot.
.PARAMETER AuditRoot      Where to look for the newest audit folder. Default C:\Audits.
.PARAMETER OutputPath     Where to write the report. Default: inside the audit folder.
.PARAMETER CustomerName   Name shown on the report. Default: tenant display name from the audit.
.PARAMETER PreparedBy     Author/company shown on the cover.
.PARAMETER Scenario       Assessment (default), T2T-Migration (adds migration readiness + wave plan), or Security.
.PARAMETER TargetTenant   Target tenant name/domain (T2T-Migration), shown in the report.
.PARAMETER InactiveDays   Inactivity threshold for licensed users. Default 90.
.PARAMETER Currency       Currency label. Default USD.
.PARAMETER EngineerRate   Blended hourly rate used for effort costing. Default 50.
.PARAMETER PriceFile      CSV with columns SkuPartNumber,PricePerUserMonth to override the built-in indicative prices.
.PARAMETER WaveSize       Users per migration wave. Default 50.
.PARAMETER Open           Open the report in the default browser when done.

.EXAMPLE
    .\New-M365AuditReport.ps1 -CustomerName "Contoso Ltd" -PreparedBy "Cloud Productivity Solutions" -Open
.EXAMPLE
    .\New-M365AuditReport.ps1 -AuditPath C:\Audits\audit-20261210-1159 -Scenario T2T-Migration -TargetTenant fabrikam.onmicrosoft.com -PriceFile .\prices.csv
#>
[CmdletBinding()]
param(
    [string]$AuditPath,
    [string]$AuditRoot = 'C:\Audits',
    [string]$OutputPath,
    [string]$CustomerName,
    [string]$PreparedBy,
    [ValidateSet('Assessment', 'T2T-Migration', 'Security')][string]$Scenario = 'Assessment',
    [string]$TargetTenant,
    [int]$InactiveDays = 90,
    [string]$Currency = 'USD',
    [double]$EngineerRate = 50,
    [string]$PriceFile,
    [int]$WaveSize = 50,
    [switch]$Open
)

$ErrorActionPreference = 'Stop'
$Today = Get-Date
. (Join-Path $PSScriptRoot 'report\Charts.ps1')
. (Join-Path $PSScriptRoot 'report\Checks.ps1')
. (Join-Path $PSScriptRoot 'report\Html.ps1')

function Get-Weight([string]$sev) { switch ($sev) { 'High' { 3 } 'Medium' { 2 } default { 1 } } }

# ----------------------------------------------------------------------------- locate + load audit data
if (-not $AuditPath) {
    $latest = Get-ChildItem -Path $AuditRoot -Directory -Filter 'audit-*' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $latest) { throw "No audit-* folder found under $AuditRoot. Run Invoke-M365TenantAudit.ps1 first or pass -AuditPath." }
    $AuditPath = $latest.FullName
}
$AuditPath = (Resolve-Path $AuditPath).Path
if (-not $OutputPath) { $OutputPath = $AuditPath }
New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
Write-Host "[*] Reading audit data from $AuditPath" -ForegroundColor Cyan

function Get-DS([string]$Name, [string]$Anchor) {
    $p = Join-Path $AuditPath "$Name.csv"
    if (Test-Path $p) { return , @(Import-Csv -Path $p) }
    if ($Anchor -and (Test-Path (Join-Path $AuditPath "$Anchor.csv"))) { return , @() }
    return $null
}
function Get-Json([string]$Name) {
    $p = Join-Path $AuditPath "$Name.json"
    if (-not (Test-Path $p)) { return $null }
    try { $j = Get-Content -Path $p -Raw -Encoding UTF8 | ConvertFrom-Json; return @($j)[0] } catch { return $null }
}

$D = @{}
$D.Users = Get-DS '02-users' $null
if ($null -eq $D.Users) { throw "02-users.csv not found in $AuditPath. Run the audit with at least -Modules Licensing,Users." }
$D.Skus = Get-DS '01-license-skus' $null
$D.Assign = Get-DS '03-license-assignments' '02-users'
$D.Mbx = Get-DS '10-exchange-mailboxes' $null
$D.MbxPerm = Get-DS '11-exchange-mailbox-permissions' '10-exchange-mailboxes'
$D.Dkim = Get-DS '12-exchange-dkim' $null
$D.Rules = Get-DS '12-exchange-transport-rules' '10-exchange-mailboxes'
$D.ConnIn = Get-DS '12-exchange-inbound-connectors' '10-exchange-mailboxes'
$D.ConnOut = Get-DS '12-exchange-outbound-connectors' '10-exchange-mailboxes'
$D.OD = Get-DS '20-onedrive-usage' '20-onedrive-not-provisioned'
$D.ODMissing = Get-DS '20-onedrive-not-provisioned' $null
$D.Sites = Get-DS '30-sharepoint-sites' $null
$D.Groups = Get-DS '40-groups' $null
$D.Teams = Get-DS '50-teams' '40-groups'
$D.Domains = Get-DS '60-domains' $null
$D.CA = Get-DS '61-ca-policies' '60-domains'
$D.Roles = Get-DS '63-admin-role-members' '60-domains'
$D.AppRegs = Get-DS '64-app-registrations' '60-domains'
$D.IntuneComp = Get-DS '65-intune-compliance-policies' '60-domains'
$D.IntuneConf = Get-DS '65-intune-config-profiles' '60-domains'
$D.Devices = Get-DS '65-intune-managed-devices' '60-domains'
$D.Errors = Get-DS 'audit-errors' $null
$D.SecDef = Get-Json '62-security-defaults'
$orgJson = Get-Json '60-tenant-organization'

$TenantDomain = ''
if ($orgJson -and $orgJson.VerifiedDomains) { $TenantDomain = (@($orgJson.VerifiedDomains | Where-Object { $_.IsInitial }) | Select-Object -First 1).Name }
if (-not $CustomerName) { $CustomerName = if ($orgJson -and $orgJson.DisplayName) { $orgJson.DisplayName } else { 'Customer' } }
$ScopeText = 'Whole tenant'; $AuditDate = (Get-Item $AuditPath).LastWriteTime.ToString('d MMM yyyy')
$sumHtml = Join-Path $AuditPath 'Audit-Summary.html'
if (Test-Path $sumHtml) {
    $m = [regex]::Match((Get-Content $sumHtml -Raw -Encoding UTF8), 'Domain filter: ([^|<]+?)\s*(\||<)')
    if ($m.Success) { $ScopeText = "Domain filter: $($m.Groups[1].Value.Trim())" }
    elseif ((Get-Content $sumHtml -Raw -Encoding UTF8) -match 'Whole tenant') { $ScopeText = 'Whole tenant' }
}

# ----------------------------------------------------------------------------- run checks + score
Write-Host '[*] Running checks' -ForegroundColor Cyan
$hoursByEffort = @{ S = 4; M = 16; L = 40 }
$Results = foreach ($c in $Checks) {
    $r = $null
    try { $r = @(& $c.Test)[-1] } catch { $r = Skip "Check error: $($_.Exception.Message)" }
    if ($null -eq $r -or -not $r.Status) { $r = Skip 'Check returned no result.' }
    [pscustomobject]@{
        Id = $c.Id; Pillar = $c.Pillar; Title = $c.Title; Severity = $c.Severity; Effort = $c.Effort; Phase = $c.Phase; Value = $c.Value
        Recommendation = $c.Rec; Status = $r.Status; Detail = $r.Detail; Count = $r.Count; Hours = [double]$hoursByEffort[$c.Effort]
    }
}
$Results = @($Results)
function Get-Pts([string]$s) { switch ($s) { 'Pass' { 1.0 } 'Warn' { 0.5 } 'Fail' { 0.0 } default { $null } } }
$PillarScores = foreach ($pl in $Pillars) {
    $num = 0.0; $den = 0.0
    foreach ($r in ($Results | Where-Object { $_.Pillar -eq $pl })) {
        $pts = Get-Pts $r.Status
        if ($null -ne $pts) { $w = Get-Weight $r.Severity; $num += $w * $pts; $den += $w }
    }
    [pscustomobject]@{ Pillar = $pl; Score = $(if ($den -gt 0) { [int][math]::Round(100 * $num / $den) } else { $null }) }
}
$PillarScores = @($PillarScores)
$scored = @($PillarScores | Where-Object { $null -ne $_.Score })
$Overall = if ($scored.Count -gt 0) { [int][math]::Round(($scored | Measure-Object Score -Average).Average) } else { 0 }
Write-Host "    Overall score: $Overall / 100 ($(Get-Rating $Overall))"

# ----------------------------------------------------------------------------- KPIs
$users = @($D.Users)
$members = @($users | Where-Object { $_.UserType -eq 'Member' })
$K = @{
    Users = $users.Count
    Enabled = @($users | Where-Object { IsTrue $_.Enabled }).Count
    Licensed = @($users | Where-Object { (Num $_.LicenseCount) -gt 0 }).Count
    Synced = @($users | Where-Object { IsTrue $_.Synced }).Count
    Mailboxes = @($D.Mbx).Count
    MbxGB = (SumP $D.Mbx 'PrimaryGB'); ArchGB = (SumP $D.Mbx 'ArchiveGB')
    ODCount = @($D.OD).Count; ODGB = (SumP $D.OD 'UsedGB')
    Sites = @($D.Sites | Where-Object { $_.Template -notmatch 'SPSPERS' }).Count
    SiteGB = (SumP (@($D.Sites | Where-Object { $_.Template -notmatch 'SPSPERS' })) 'UsedGB')
    Teams = @($D.Teams).Count; Groups = @($D.Groups).Count
    CA = @($D.CA | Where-Object { $_.State -ne 'disabled' }).Count
    GA = @($D.Roles | Where-Object { $_.Role -eq 'Global Administrator' } | Select-Object -ExpandProperty Member -Unique).Count
}
$K.TotalGB = $K.MbxGB + $K.ArchGB + $K.ODGB + $K.SiteGB

# ----------------------------------------------------------------------------- savings (indicative list prices, USD per user per month)
$Price = @{
    ENTERPRISEPACK = 23; ENTERPRISEPREMIUM = 38; STANDARDPACK = 10; DESKLESSPACK = 4; SPE_E3 = 36; SPE_E5 = 57; SPE_F1 = 8
    SPB = 22; O365_BUSINESS_PREMIUM = 12.5; O365_BUSINESS_ESSENTIALS = 6; EXCHANGESTANDARD = 4; EXCHANGEENTERPRISE = 8
    AAD_PREMIUM = 6; AAD_PREMIUM_P2 = 9; POWER_BI_PRO = 14; MCOEV = 8; MCOMEETADV = 4; VISIOCLIENT = 15; PROJECTPREMIUM = 55
}
$PriceSource = 'Built-in indicative USD list prices'
if ($PriceFile) {
    foreach ($row in (Import-Csv $PriceFile)) { $Price[$row.SkuPartNumber] = Num $row.PricePerUserMonth }
    $PriceSource = "Custom price file ($PriceFile)"
}
$script:unpriced = 0
function Get-LicCost($licenses) {
    $t = 0.0
    foreach ($l in ("$licenses" -split ';' | Where-Object { $_ })) { if ($Price.ContainsKey($l)) { $t += $Price[$l] } else { $script:unpriced++ } }
    $t
}
$disabledLic = @($users | Where-Object { -not (IsTrue $_.Enabled) -and (Num $_.LicenseCount) -gt 0 })
$haveSignin = @($users | Where-Object { $_.DaysSinceSignIn -ne '' }).Count -gt 0
$inactiveLic = if ($haveSignin) { @($users | Where-Object { (IsTrue $_.Enabled) -and (Num $_.LicenseCount) -gt 0 -and ($_.DaysSinceSignIn -eq '' -or (Num $_.DaysSinceSignIn) -gt $InactiveDays) }) } else { @() }
$mDis = 0.0; foreach ($u in $disabledLic) { $mDis += Get-LicCost $u.Licenses }
$mIna = 0.0; foreach ($u in $inactiveLic) { $mIna += Get-LicCost $u.Licenses }
$mUnused = 0.0; $unusedSeats = 0
foreach ($s in @($D.Skus | Where-Object { (Num $_.Purchased) -gt 0 -and (Num $_.Purchased) -lt 10000 -and (Num $_.AvailableTenantWide) -gt 0 -and $_.Status -eq 'Enabled' })) {
    if ($Price.ContainsKey($s.SkuPartNumber)) {
        $buffer = [math]::Ceiling((Num $s.Purchased) * 0.05)
        $excess = [math]::Max(0, (Num $s.AvailableTenantWide) - $buffer)
        $mUnused += $excess * $Price[$s.SkuPartNumber]; $unusedSeats += $excess
    }
}
$SavRows = @(
    [pscustomobject]@{ Name = 'Licenses on disabled accounts'; Accounts = $disabledLic.Count; Monthly = $mDis; Annual = $mDis * 12; Basis = 'Reclaim immediately' },
    [pscustomobject]@{ Name = "Licenses on users inactive $InactiveDays+ days"; Accounts = $inactiveLic.Count; Monthly = $mIna; Annual = $mIna * 12; Basis = $(if ($haveSignin) { 'After manager validation' } else { 'Sign-in data unavailable' }) },
    [pscustomobject]@{ Name = 'Unassigned seats above a 5% buffer'; Accounts = [int]$unusedSeats; Monthly = $mUnused; Annual = $mUnused * 12; Basis = 'Right-size at renewal' }
)
$Savings = @{ Rows = $SavRows; AnnualTotal = ($mDis + $mIna + $mUnused) * 12; Unpriced = $script:unpriced }

# ----------------------------------------------------------------------------- remediation + roadmap
$OpenItems = @($Results | Where-Object { $_.Status -in 'Fail', 'Warn' })
$Roadmap = @($OpenItems | Sort-Object Phase, @{ e = { - (Get-Weight $_.Severity) } }, Id)
$remHours = 0.0; foreach ($r in $Roadmap) { $remHours += $r.Hours }
$Remediation = @{ Hours = $remHours; Cost = $remHours * $EngineerRate }
$Payback = 'n/a'
if ($Savings.AnnualTotal -gt 0 -and $Remediation.Cost -gt 0) {
    $months = $Remediation.Cost / ($Savings.AnnualTotal / 12)
    $Payback = if ($months -lt 1) { '< 1 month' } else { "$([math]::Round($months, 1)) months" }
}
elseif ($Savings.AnnualTotal -gt 0) { $Payback = 'Immediate' }

# ----------------------------------------------------------------------------- migration sizing + waves
$mb = @($D.Mbx)
$largeMb = @($mb | Where-Object { (Num $_.PrimaryGB) -gt 50 }).Count
$archMb = @($mb | Where-Object { IsTrue $_.ArchiveEnabled }).Count
$holdMb = @($mb | Where-Object { (IsTrue $_.LitigationHold) -or $_.InPlaceHolds -ne '' }).Count
$nonUser = @($mb | Where-Object { $_.Type -ne 'UserMailbox' }).Count
$teamsAll = @($D.Teams)
$chTeams = @($teamsAll | Where-Object { (Num $_.PrivateChannels) -gt 0 -or (Num $_.SharedChannels) -gt 0 }).Count
$bigOD = @($D.OD | Where-Object { (Num $_.UsedGB) -gt 100 }).Count
$siteList = @($D.Sites | Where-Object { $_.Template -notmatch 'SPSPERS' })
$bigSites = @($siteList | Where-Object { (Num $_.UsedGB) -gt 100 }).Count
$fed = @($D.Domains | Where-Object { $_.AuthenticationType -eq 'Federated' }).Count
$caN = @($D.CA).Count; $intN = @($D.IntuneComp).Count + @($D.IntuneConf).Count; $appN = @($D.AppRegs).Count

$flagDefs = @(
    @{ Flag = 'Mailboxes over 50 GB'; Count = $largeMb; Why = 'Long-running batches; check target quota and tool support.' },
    @{ Flag = 'Mailboxes with online archive'; Count = $archMb; Why = 'Archives are sized and migrated separately.' },
    @{ Flag = 'Mailboxes on hold'; Count = $holdMb; Why = 'Holds do not migrate - agree compliance approach.' },
    @{ Flag = 'Shared / room / equipment mailboxes'; Count = $nonUser; Why = 'Recreate and re-grant delegation per wave.' },
    @{ Flag = 'Teams with private/shared channels'; Count = $chTeams; Why = 'Extra tooling steps; test in pilot.' },
    @{ Flag = 'OneDrive accounts over 100 GB'; Count = $bigOD; Why = 'Throttling risk; dedicated windows.' },
    @{ Flag = 'SharePoint sites over 100 GB'; Count = $bigSites; Why = 'Split or schedule separately.' },
    @{ Flag = 'Federated domains'; Count = $fed; Why = 'Authentication must be converted at domain move.' },
    @{ Flag = 'Intune policies'; Count = $intN; Why = 'Recreate profiles; devices re-enrol.' },
    @{ Flag = 'App registrations'; Count = $appN; Why = 'Re-register, re-consent, rotate secrets.' }
)
$pts = 0
if ($largeMb -gt 0) { $pts++ }; if ($archMb -gt 0) { $pts++ }; if ($holdMb -gt 0) { $pts++ }; if ($chTeams -gt 0) { $pts++ }
if ($K.Users -gt 500) { $pts++ }; if ($K.TotalGB -gt 5120) { $pts++ }; if ($fed -gt 0) { $pts++ }; if ($intN -gt 0) { $pts++ }
$cx = if ($pts -ge 5) { 'High' } elseif ($pts -ge 3) { 'Medium' } else { 'Low' }
$why = "$pts of 8 complexity indicators present"

$eff = New-Object System.Collections.Generic.List[object]
function AddEff($n, $drv, $h) { $eff.Add([pscustomobject]@{ Name = $n; Driver = $drv; Hours = [double]$h }) }
$licUsers = $K.Licensed
$waveStdN = 0
# per-user list for waves
$mbIdx = @{}; foreach ($m in $mb) { if ($m.UserPrincipalName) { $mbIdx[$m.UserPrincipalName.ToLower()] = $m } }
$odIdx = @{}; foreach ($o in @($D.OD)) { if ($o.Owner) { $odIdx[$o.Owner.ToLower()] = $o } }
$cand = @($members | Where-Object { (IsTrue $_.Enabled) -and (Num $_.LicenseCount) -gt 0 } | ForEach-Object {
        $m = $mbIdx[$_.UserPrincipalName.ToLower()]; $o = $odIdx[$_.UserPrincipalName.ToLower()]
        $mg = if ($m) { Num $m.PrimaryGB } else { 0 }; $ag = if ($m) { Num $m.ArchiveGB } else { 0 }; $og = if ($o) { Num $o.UsedGB } else { 0 }
        $flags = @(); if ($mg -gt 50) { $flags += 'Large mailbox' }; if ($m -and (IsTrue $m.ArchiveEnabled)) { $flags += 'Archive' }
        if ($m -and ((IsTrue $m.LitigationHold) -or $m.InPlaceHolds -ne '')) { $flags += 'Hold' }; if ($m -and ($m.ForwardingSmtp -ne '' -or $m.ForwardingAddress -ne '')) { $flags += 'Forwarding' }
        if ($og -gt 100) { $flags += 'Large OneDrive' }
        [pscustomobject]@{ UserPrincipalName = $_.UserPrincipalName; DisplayName = $_.DisplayName; Department = $_.Department; MailboxGB = $mg; ArchiveGB = $ag; OneDriveGB = $og
            Footprint = $mg + $ag + $og; Complex = ($flags -contains 'Large mailbox' -or $flags -contains 'Hold' -or $flags -contains 'Archive' -or $flags -contains 'Large OneDrive'); Flags = ($flags -join ';') }
    })
$pilotN = [math]::Min(15, $cand.Count)
$pilot = @($cand | Sort-Object Footprint | Select-Object -First $pilotN)
$pilotIds = @{}; foreach ($p in $pilot) { $pilotIds[$p.UserPrincipalName] = $true }
$rest = @($cand | Where-Object { -not $pilotIds.ContainsKey($_.UserPrincipalName) })
$std = @($rest | Where-Object { -not $_.Complex } | Sort-Object Department, UserPrincipalName)
$cplx = @($rest | Where-Object { $_.Complex } | Sort-Object Department, UserPrincipalName)
$assign = New-Object System.Collections.Generic.List[object]
foreach ($p in $pilot) { $assign.Add([pscustomobject]@{ UserPrincipalName = $p.UserPrincipalName; DisplayName = $p.DisplayName; Department = $p.Department; Wave = 'Wave 0 - Pilot'; MailboxGB = [math]::Round($p.MailboxGB, 1); ArchiveGB = [math]::Round($p.ArchiveGB, 1); OneDriveGB = [math]::Round($p.OneDriveGB, 1); Flags = $p.Flags }) }
$wn = 0
for ($i = 0; $i -lt $std.Count; $i++) {
    if ($i % $WaveSize -eq 0) { $wn++ }
    $p = $std[$i]; $assign.Add([pscustomobject]@{ UserPrincipalName = $p.UserPrincipalName; DisplayName = $p.DisplayName; Department = $p.Department; Wave = "Wave $wn"; MailboxGB = [math]::Round($p.MailboxGB, 1); ArchiveGB = [math]::Round($p.ArchiveGB, 1); OneDriveGB = [math]::Round($p.OneDriveGB, 1); Flags = $p.Flags })
}
$cwStart = $wn
for ($i = 0; $i -lt $cplx.Count; $i++) {
    if ($i % $WaveSize -eq 0) { $wn++ }
    $p = $cplx[$i]; $assign.Add([pscustomobject]@{ UserPrincipalName = $p.UserPrincipalName; DisplayName = $p.DisplayName; Department = $p.Department; Wave = "Wave $wn (complex)"; MailboxGB = [math]::Round($p.MailboxGB, 1); ArchiveGB = [math]::Round($p.ArchiveGB, 1); OneDriveGB = [math]::Round($p.OneDriveGB, 1); Flags = $p.Flags })
}
$waveCount = $wn + $(if ($pilotN -gt 0) { 1 } else { 0 })
$waveSummary = @($assign | Group-Object Wave | Sort-Object { [int]([regex]::Match($_.Name, '\d+').Value) } | ForEach-Object {
        $g = $_.Group
        [pscustomobject]@{ Wave = $_.Name; Users = $g.Count; 'Mailbox GB' = (N (SumP $g 'MailboxGB') 0); 'Archive GB' = (N (SumP $g 'ArchiveGB') 0); 'OneDrive GB' = (N (SumP $g 'OneDriveGB') 0); 'Flagged users' = @($g | Where-Object { $_.Flags -ne '' }).Count }
    })

AddEff 'Discovery, planning and communications' "$licUsers users" (24 + 0.05 * $licUsers)
AddEff 'Target tenant preparation (domains, licensing, security baseline)' "$caN CA policies, $intN Intune policies, $appN app registrations" (16 + 1.0 * $caN + 0.5 * $intN + 1.5 * $appN)
AddEff 'Identity and group provisioning' "$licUsers users, $($K.Groups) groups" (8 + 0.05 * $licUsers + 0.02 * $K.Groups)
AddEff 'Exchange mailbox migration' "$($K.Mailboxes) mailboxes ($largeMb large, $archMb archives, $nonUser shared/resource)" (0.2 * $K.Mailboxes + 3 * $largeMb + 1 * $archMb + 0.5 * $nonUser)
AddEff 'OneDrive migration' "$($K.ODCount) accounts ($bigOD over 100 GB)" (0.1 * $K.ODCount + 2 * $bigOD)
AddEff 'SharePoint migration' "$($K.Sites) sites ($bigSites over 100 GB)" (0.75 * $K.Sites + 3 * $bigSites)
AddEff 'Teams migration' "$($K.Teams) teams ($chTeams with private/shared channels)" (1.5 * $K.Teams + 2 * $chTeams)
AddEff 'Pilot and wave execution' "$waveCount waves" (6 * $waveCount)
AddEff 'Cut-over, decommission and hypercare' "$licUsers users" (16 + 0.1 * $licUsers)
$migHours = 0.0; foreach ($e in $eff) { $migHours += $e.Hours }
$weeks = 4 + [math]::Max(1, $waveCount) + 2

$track = @(
    [pscustomobject]@{ Stage = '1. Discover and plan'; Timing = 'Weeks 1-2'; Activities = 'Confirm scope, exclusions (disabled/inactive users), holds and compliance needs, communication plan.' },
    [pscustomobject]@{ Stage = '2. Prepare target tenant'; Timing = 'Weeks 2-5'; Activities = "Verify domains, licensing, MFA/Conditional Access baseline ($caN policies), Exchange config, Teams/SharePoint settings, Intune ($intN policies)." },
    [pscustomobject]@{ Stage = '3. Identity and groups'; Timing = 'Weeks 3-6'; Activities = "Provision $licUsers users and groups; plan UPN/mail domain strategy and coexistence (free/busy, GAL sync)." },
    [pscustomobject]@{ Stage = '4. Pilot'; Timing = 'Week 6-7'; Activities = "Migrate $pilotN pilot users incl. one shared mailbox and one Teams channel; validate and fix tooling issues." },
    [pscustomobject]@{ Stage = '5. Migration waves'; Timing = "$([math]::Max(1, $waveCount - 1)) week(s)"; Activities = "Waves of up to $WaveSize users; complex users last. Pre-sync content, then final delta at cut-over." },
    [pscustomobject]@{ Stage = '6. Cut-over'; Timing = 'Final wave'; Activities = 'Move domains/MX, update Autodiscover/DNS, reconfigure clients and devices, re-enrol Intune devices.' },
    [pscustomobject]@{ Stage = '7. Decommission and hypercare'; Timing = '+4 weeks'; Activities = 'Support window, validate data, remove source licenses, then retire source tenant per retention policy.' }
)
$Mig = @{ Complexity = $cx; ComplexityWhy = $why; Flags = $flagDefs; EffortRows = $eff; Hours = $migHours; HoursLow = $migHours * 0.8; HoursHigh = $migHours * 1.3
    Cost = $migHours * $EngineerRate; Weeks = $weeks; WaveCount = $waveCount; WaveSummary = $waveSummary; Track = $track }

$Assumptions = @(
    @{ Name = 'Engineer blended rate'; Value = "$(Money $EngineerRate) per hour" }, @{ Name = 'Price source'; Value = $PriceSource }
    @{ Name = 'Remediation effort per item'; Value = 'Small 4 h, Medium 16 h, Large 40 h' }, @{ Name = 'Inactive user threshold'; Value = "$InactiveDays days" }
    @{ Name = 'Unused-seat buffer'; Value = '5% of purchased seats kept as growth buffer' }, @{ Name = 'Migration range'; Value = '-20% / +30% around the estimate' }
    @{ Name = 'Wave size'; Value = "$WaveSize users (pilot 15)" }, @{ Name = 'Scenario'; Value = $Scenario + $(if ($TargetTenant) { " to $TargetTenant" } else { '' }) }
) | ForEach-Object { [pscustomobject]$_ }
$Coverage = Get-ChildItem $AuditPath -Filter *.csv -File | Where-Object { $_.Name -notmatch '^(findings|audit-errors)\.csv$' } | Sort-Object Name | ForEach-Object {
    [pscustomobject]@{ Name = $_.BaseName; Rows = @(Import-Csv $_.FullName).Count }
}

# ----------------------------------------------------------------------------- write outputs
Write-Host '[*] Writing report' -ForegroundColor Cyan
$out = Join-Path $OutputPath 'M365-Assessment-Report.html'
(New-ReportHtml) | Set-Content -Path $out -Encoding UTF8

$phaseDate = @{ 1 = $Today.AddDays(30); 2 = $Today.AddDays(90); 3 = $Today.AddDays(180) }
$Roadmap | ForEach-Object {
    [pscustomobject]@{ Phase = $_.Phase; Id = $_.Id; Area = $_.Pillar; Action = $_.Title; Status = $_.Status; Severity = $_.Severity; Effort = $_.Effort; EstimatedHours = $_.Hours
        Benefit = $_.Value; Finding = $_.Detail; Recommendation = $_.Recommendation; TargetDate = $phaseDate[[int]$_.Phase].ToString('yyyy-MM-dd'); Owner = ''; Progress = 'Not started' }
} | Export-Csv -Path (Join-Path $OutputPath 'remediation-plan.csv') -NoTypeInformation -Encoding UTF8

if ($Scenario -eq 'T2T-Migration') { $assign | Export-Csv -Path (Join-Path $OutputPath 'migration-waves.csv') -NoTypeInformation -Encoding UTF8 }

[pscustomobject]@{
    Customer = $CustomerName; Tenant = $TenantDomain; Scope = $ScopeText; Generated = $Today.ToString('s'); Scenario = $Scenario; OverallScore = $Overall
    Pillars = $PillarScores; Counts = @{ Fail = @($Results | Where-Object Status -eq 'Fail').Count; Warn = @($Results | Where-Object Status -eq 'Warn').Count; Pass = @($Results | Where-Object Status -eq 'Pass').Count }
    AnnualSavings = $Savings.AnnualTotal; RemediationHours = $Remediation.Hours; MigrationHours = $migHours; MigrationComplexity = $cx
} | ConvertTo-Json -Depth 6 | Set-Content -Path (Join-Path $OutputPath 'report-summary.json') -Encoding UTF8

Write-Host ''
Write-Host "Done. Score $Overall/100 ($(Get-Rating $Overall)). Report: $out" -ForegroundColor Green
Write-Host "Also written: remediation-plan.csv, report-summary.json$(if ($Scenario -eq 'T2T-Migration') { ', migration-waves.csv' })" -ForegroundColor Green
if ($Open) { Start-Process $out }
