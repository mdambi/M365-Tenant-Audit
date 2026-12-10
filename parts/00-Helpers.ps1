# Shared state and helper functions
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
$script:Findings = New-Object System.Collections.Generic.List[object]
$script:Errors   = New-Object System.Collections.Generic.List[object]
$script:Counts   = [ordered]@{}
$script:Files    = New-Object System.Collections.Generic.List[string]
$script:SkuPart  = @{}
$script:IdName   = @{}      # GUID -> display name (users, groups) for readable CA exports
$script:Usage    = @{}      # cached usage reports
$Domain = @($Domain | Where-Object { $_ } | ForEach-Object { $_.Trim().ToLower() })

$FriendlySku = @{
    ENTERPRISEPACK = 'Office 365 E3'; ENTERPRISEPREMIUM = 'Office 365 E5'; STANDARDPACK = 'Office 365 E1'
    DESKLESSPACK = 'Office 365 F3'; SPE_E3 = 'Microsoft 365 E3'; SPE_E5 = 'Microsoft 365 E5'; SPE_F1 = 'Microsoft 365 F3'
    SPB = 'Microsoft 365 Business Premium'; O365_BUSINESS_PREMIUM = 'Microsoft 365 Business Standard'
    O365_BUSINESS_ESSENTIALS = 'Microsoft 365 Business Basic'; EXCHANGESTANDARD = 'Exchange Online (Plan 1)'
    EXCHANGEENTERPRISE = 'Exchange Online (Plan 2)'; EMS = 'EMS E3'; EMSPREMIUM = 'EMS E5'
    AAD_PREMIUM = 'Entra ID P1'; AAD_PREMIUM_P2 = 'Entra ID P2'; POWER_BI_PRO = 'Power BI Pro'
    POWER_BI_STANDARD = 'Power BI (free)'; FLOW_FREE = 'Power Automate Free'; TEAMS_EXPLORATORY = 'Teams Exploratory'
    MCOEV = 'Teams Phone Standard'; MCOMEETADV = 'Audio Conferencing'; WIN_DEF_ATP = 'Defender for Endpoint P2'
    ATP_ENTERPRISE = 'Defender for Office 365 P1'; THREAT_INTELLIGENCE = 'Defender for Office 365 P2'
    INTUNE_A = 'Intune Plan 1'; VISIOCLIENT = 'Visio Plan 2'; PROJECTPREMIUM = 'Project Plan 5'
}

function Write-Step([string]$m) { Write-Host "[*] $m" -ForegroundColor Cyan }
function Write-Warn([string]$m) { Write-Host "[!] $m" -ForegroundColor Yellow }

function Test-InScope([string]$Address) {
    if (-not $Domain -or $Domain.Count -eq 0) { return $true }
    if ([string]::IsNullOrWhiteSpace($Address) -or $Address -notmatch '@') { return $false }
    return ($Domain -contains ($Address -split '@')[-1].ToLower())
}

function Add-Finding([string]$Area, [string]$Severity, [string]$Title, $Count, [string]$Action) {
    if ($null -ne $Count -and [int]$Count -le 0) { return }
    $script:Findings.Add([pscustomobject]@{ Area = $Area; Severity = $Severity; Finding = $Title; Count = $Count; Recommendation = $Action })
}

function ConvertTo-FlatRow($o) {
    $h = [ordered]@{}
    foreach ($p in $o.PSObject.Properties) {
        $v = $p.Value
        if ($null -eq $v) { $h[$p.Name] = '' }
        elseif ($v -is [string] -or $v -is [ValueType]) { $h[$p.Name] = $v }
        elseif ($v -is [System.Collections.IEnumerable]) { $h[$p.Name] = (@($v) | ForEach-Object { "$_" }) -join ';' }
        else { $h[$p.Name] = "$v" }
    }
    [pscustomobject]$h
}

function Export-Both([string]$Name, $Data, [switch]$JsonOnly) {
    $rows = @($Data | Where-Object { $null -ne $_ })
    $script:Counts[$Name] = $rows.Count
    $json = Join-Path $script:Out "$Name.json"
    $rows | ConvertTo-Json -Depth 10 -WarningAction SilentlyContinue | Set-Content -Path $json -Encoding UTF8
    $script:Files.Add("$Name.json")
    if (-not $JsonOnly -and $rows.Count -gt 0) {
        $csv = Join-Path $script:Out "$Name.csv"
        $rows | ForEach-Object { ConvertTo-FlatRow $_ } | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
        $script:Files.Add("$Name.csv")
    }
}

function Export-Csv2([string]$Name, $Data) {
    $rows = @($Data | Where-Object { $null -ne $_ })
    $script:Counts[$Name] = $rows.Count
    if ($rows.Count -gt 0) {
        $rows | Export-Csv -Path (Join-Path $script:Out "$Name.csv") -NoTypeInformation -Encoding UTF8
        $script:Files.Add("$Name.csv")
    }
}

function Invoke-Section([string]$Name, [scriptblock]$Block) {
    Write-Step $Name
    try { . $Block }
    catch {
        $msg = $_.Exception.Message
        Write-Warn "  '$Name' failed: $msg"
        $script:Errors.Add([pscustomobject]@{ Section = $Name; Error = $msg })
    }
}

function Try-Get([scriptblock]$Block) { try { & $Block } catch { $null } }

function Resolve-Sku($id) {
    $pn = $script:SkuPart["$id"]
    if ($pn) { $pn } else { "$id" }
}

function ToGB($v) { if ($v -match '^\d+$') { [math]::Round([int64]$v / 1GB, 2) } else { $null } }

function Get-Col($row, [string[]]$Names) {
    foreach ($n in $Names) {
        $p = $row.PSObject.Properties[$n]
        if ($p -and "$($p.Value)" -ne '') { return $p.Value }
    }
    $null
}

function Get-UsageReport([string]$Cmdlet, [string]$Name) {
    if ($script:Usage.ContainsKey($Name)) { return $script:Usage[$Name] }
    $restFn = @{
        'mailbox-usage'       = 'getMailboxUsageDetail'
        'onedrive-usage'      = 'getOneDriveUsageAccountDetail'
        'sharepoint-usage'    = 'getSharePointSiteUsageDetail'
        'teams-user-activity' = 'getTeamsUserActivityUserDetail'
    }[$Name]
    $file = Join-Path $script:Out "raw\$Name.csv"
    $rows = @()
    try {
        # 1) module cmdlet
        try { & $Cmdlet -Period D180 -OutFile $file -ErrorAction Stop } catch { Write-Verbose "cmdlet failed: $($_.Exception.Message)" }
        # 2) REST fallback
        if (-not (Test-Path $file) -and $restFn) {
            Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/reports/$restFn(period='D180')" -OutputFilePath $file -ErrorAction Stop
        }
        if (Test-Path $file) { $rows = @(Import-Csv -Path $file) }
        else { Write-Warn "  No '$Name' report data returned (new/demo tenant, or the report is not ready yet - can take 24-48h)." }
    }
    catch {
        Write-Warn "  Could not get '$Name' report: $($_.Exception.Message)"
        $script:Errors.Add([pscustomobject]@{ Section = "Usage report: $Name"; Error = $_.Exception.Message })
    }
    $script:Usage[$Name] = $rows
    $rows
}

function ConvertTo-Bytes([string]$s) {
    $m = [regex]::Match("$s", '\(([\d,]+) bytes\)')
    if ($m.Success) { [int64]($m.Groups[1].Value -replace ',', '') } else { $null }
}

function Resolve-Ids($ids) {
    (@($ids) | Where-Object { $_ } | ForEach-Object {
        if ($script:IdName.ContainsKey("$_")) { "$($script:IdName["$_"]) [$_]" } else { "$_" }
    }) -join '; '
}
