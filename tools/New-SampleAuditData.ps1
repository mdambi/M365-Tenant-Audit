<#
.SYNOPSIS  Generates a fake audit folder (no tenant needed) so you can preview New-M365AuditReport.ps1.
.EXAMPLE   .\tools\New-SampleAuditData.ps1 -OutputPath C:\Audits\audit-sample
           .\New-M365AuditReport.ps1 -AuditPath C:\Audits\audit-sample -Scenario T2T-Migration -Open
#>
param([string]$OutputPath = '.\audit-sample', [int]$Users = 120)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
$rnd = New-Object System.Random 42
$depts = 'Finance', 'Sales', 'IT', 'HR', 'Operations', 'Legal', 'Marketing'
$skuList = 'SPE_E3', 'ENTERPRISEPACK', 'O365_BUSINESS_PREMIUM', 'POWER_BI_PRO'
$u = 1..$Users | ForEach-Object {
    $i = $_; $dis = ($i % 17 -eq 0); $lic = ($i % 13 -ne 0)
    $sku = if ($lic) { $skuList[$i % 3] } else { '' }
    [pscustomobject]@{
        UserPrincipalName = "user$i@contoso.com"; DisplayName = "User $i"; Mail = "user$i@contoso.com"; PrimarySmtp = "user$i@contoso.com"; AliasCount = 2
        UserType = 'Member'; Enabled = (-not $dis); Synced = ($i % 3 -ne 0); Department = $depts[$i % 7]; JobTitle = 'Staff'; Company = 'Contoso'; Office = 'Nairobi'
        UsageLocation = $(if ($i % 11 -eq 0) { '' } else { 'KE' }); Created = '2022-01-01'; LastPasswordChange = '2026-01-01'
        LastSignIn = ''; DaysSinceSignIn = $(if ($i % 9 -eq 0) { '' } else { $rnd.Next(0, 200) })
        LicenseCount = $(if ($lic) { 1 } else { 0 }); Licenses = $sku; DirectLicenses = $sku; GroupLicenses = ''
        LicenseErrors = $(if ($i % 29 -eq 0) { 'SPE_E3:CountViolation' } else { '' })
        MfaRegistered = $(if ($i % 5 -eq 0) { 'False' } else { 'True' }); AuthMethods = 'microsoftAuthenticatorPush'
    }
}
$u | Export-Csv "$OutputPath\02-users.csv" -NoTypeInformation
@(
    [pscustomobject]@{ SkuPartNumber = 'SPE_E3'; FriendlyName = 'Microsoft 365 E3'; SkuId = 'a'; Status = 'Enabled'; Purchased = 60; Suspended = 0; Warning = 0; ConsumedTenantWide = 38; AvailableTenantWide = 22; AssignedInScope = 38; ServicePlans = '' }
    [pscustomobject]@{ SkuPartNumber = 'ENTERPRISEPACK'; FriendlyName = 'Office 365 E3'; SkuId = 'b'; Status = 'Enabled'; Purchased = 40; Suspended = 0; Warning = 0; ConsumedTenantWide = 38; AvailableTenantWide = 2; AssignedInScope = 38; ServicePlans = '' }
    [pscustomobject]@{ SkuPartNumber = 'O365_BUSINESS_PREMIUM'; FriendlyName = 'Microsoft 365 Business Standard'; SkuId = 'c'; Status = 'Enabled'; Purchased = 50; Suspended = 0; Warning = 0; ConsumedTenantWide = 36; AvailableTenantWide = 14; AssignedInScope = 36; ServicePlans = '' }
    [pscustomobject]@{ SkuPartNumber = 'FLOW_FREE'; FriendlyName = 'Power Automate Free'; SkuId = 'd'; Status = 'Enabled'; Purchased = 10000; Suspended = 0; Warning = 0; ConsumedTenantWide = 20; AvailableTenantWide = 9980; AssignedInScope = 20; ServicePlans = '' }
) | Export-Csv "$OutputPath\01-license-skus.csv" -NoTypeInformation
$u | Where-Object { $_.LicenseCount -eq 1 } | ForEach-Object { [pscustomobject]@{ UserPrincipalName = $_.UserPrincipalName; Sku = $_.Licenses; Source = $(if ($_.Department -eq 'IT') { 'Group' } else { 'Direct' }); State = 'Active'; Error = ''; DisabledPlans = '' } } | Export-Csv "$OutputPath\03-license-assignments.csv" -NoTypeInformation

$mb = $u | Where-Object { $_.LicenseCount -eq 1 } | ForEach-Object {
    $i = [int]($_.UserPrincipalName -replace '\D', '')
    [pscustomobject]@{ PrimarySmtp = $_.Mail; UserPrincipalName = $_.UserPrincipalName; DisplayName = $_.DisplayName; Type = 'UserMailbox'; PrimaryGB = [math]::Round($rnd.NextDouble() * $(if ($i % 25 -eq 0) { 120 } else { 15 }), 2)
        ItemCount = 5000; ArchiveEnabled = ($i % 7 -eq 0); ArchiveGB = $(if ($i % 7 -eq 0) { [math]::Round($rnd.NextDouble() * 30, 1) } else { '' })
        LitigationHold = ($i % 31 -eq 0); InPlaceHolds = ''; ForwardingSmtp = $(if ($i % 41 -eq 0) { 'smtp:x@gmail.com' } else { '' }); ForwardingAddress = ''
        AuditEnabled = $true; HiddenFromGAL = $false }
}
$mb += 1..6 | ForEach-Object { [pscustomobject]@{ PrimarySmtp = "shared$_@contoso.com"; UserPrincipalName = "shared$_@contoso.com"; DisplayName = "Shared $_"; Type = 'SharedMailbox'; PrimaryGB = 4; ItemCount = 100; ArchiveEnabled = $false; ArchiveGB = ''; LitigationHold = $false; InPlaceHolds = ''; ForwardingSmtp = ''; ForwardingAddress = ''; AuditEnabled = $true; HiddenFromGAL = $false } }
$mb | Export-Csv "$OutputPath\10-exchange-mailboxes.csv" -NoTypeInformation
1..14 | ForEach-Object { [pscustomobject]@{ Mailbox = "shared$(1 + $_ % 6)@contoso.com"; Type = 'SharedMailbox'; Permission = 'FullAccess'; Grantee = "user$_@contoso.com"; Rights = 'FullAccess' } } | Export-Csv "$OutputPath\11-exchange-mailbox-permissions.csv" -NoTypeInformation
@([pscustomobject]@{ Domain = 'contoso.com'; Enabled = $false }, [pscustomobject]@{ Domain = 'contoso.onmicrosoft.com'; Enabled = $true }) | Export-Csv "$OutputPath\12-exchange-dkim.csv" -NoTypeInformation
1..5 | ForEach-Object { [pscustomobject]@{ Name = "Rule $_"; State = 'Enabled' } } | Export-Csv "$OutputPath\12-exchange-transport-rules.csv" -NoTypeInformation

$u | Where-Object { $_.LicenseCount -eq 1 } | Select-Object -First 100 | ForEach-Object { [pscustomobject]@{ Owner = $_.UserPrincipalName; DisplayName = $_.DisplayName; SiteUrl = 'x'; Files = $rnd.Next(100, 90000); ActiveFiles = 10; UsedGB = [math]::Round($rnd.NextDouble() * 40, 2); AllocatedGB = 1024; LastActivity = '2026-11-20'; IsDeleted = 'False' } } | Export-Csv "$OutputPath\20-onedrive-usage.csv" -NoTypeInformation
$u | Where-Object { $_.LicenseCount -eq 1 } | Select-Object -Last 8 | Select-Object UserPrincipalName, DisplayName | Export-Csv "$OutputPath\20-onedrive-not-provisioned.csv" -NoTypeInformation
1..40 | ForEach-Object { [pscustomobject]@{ SiteUrl = "https://contoso.sharepoint.com/sites/s$_"; Owner = "user$_@contoso.com"; OwnerName = "User $_"; Template = 'Group'; Files = 500; ActiveFiles = 20; PageViews = 10; UsedGB = [math]::Round($rnd.NextDouble() * 60, 2); AllocatedGB = 25600; LastActivity = $(if ($_ % 4 -eq 0) { '' } else { '2026-10-02' }); IsDeleted = 'False'; InScopeByOwner = $true } } | Export-Csv "$OutputPath\30-sharepoint-sites.csv" -NoTypeInformation
1..30 | ForEach-Object { [pscustomobject]@{ Name = "Group $_"; Id = "g$_"; Mail = "g$_@contoso.com"; Type = 'Microsoft 365'; DomainMatch = 'n/a'; Dynamic = ($_ % 10 -eq 0); MembershipRule = ''; IsTeam = ($_ -le 18); Visibility = 'Private'; Synced = $false; GroupLicensed = $false; Created = '2025-01-01' } } | Export-Csv "$OutputPath\40-groups.csv" -NoTypeInformation
1..18 | ForEach-Object { [pscustomobject]@{ Team = "Team $_"; Id = "g$_"; Mail = "g$_@contoso.com"; Visibility = 'Private'; Created = '2025-01-01'; Owners = $(if ($_ % 6 -eq 0) { '' } else { 'user1@contoso.com' }); OwnerCount = $(if ($_ % 6 -eq 0) { 0 } elseif ($_ % 2 -eq 0) { 2 } else { 1 }); MemberCount = 12; Channels = 4; PrivateChannels = $(if ($_ % 5 -eq 0) { 1 } else { 0 }); SharedChannels = 0; Description = '' } } | Export-Csv "$OutputPath\50-teams.csv" -NoTypeInformation

@([pscustomobject]@{ Id = 'contoso.com'; IsVerified = $true; IsDefault = $true; IsInitial = $false; AuthenticationType = 'Managed' }, [pscustomobject]@{ Id = 'contoso.co.ke'; IsVerified = $true; IsDefault = $false; IsInitial = $false; AuthenticationType = 'Federated' }, [pscustomobject]@{ Id = 'old.contoso.com'; IsVerified = $false; IsDefault = $false; IsInitial = $false; AuthenticationType = 'Managed' }) | Export-Csv "$OutputPath\60-domains.csv" -NoTypeInformation
@([pscustomobject]@{ DisplayName = 'Contoso'; Id = '0000'; VerifiedDomains = @([pscustomobject]@{ Name = 'contoso.onmicrosoft.com'; IsInitial = $true }) }) | ConvertTo-Json -Depth 5 | Set-Content "$OutputPath\60-tenant-organization.json"
@([pscustomobject]@{ Name = 'Block legacy auth'; State = 'enabled'; IncludeUsers = 'All'; GrantControls = 'block'; ClientAppTypes = 'exchangeActiveSync;other' }, [pscustomobject]@{ Name = 'MFA all (report-only)'; State = 'enabledForReportingButNotEnforced'; IncludeUsers = 'All'; GrantControls = 'mfa'; ClientAppTypes = 'all' }) | Export-Csv "$OutputPath\61-ca-policies.csv" -NoTypeInformation
@([pscustomobject]@{ IsEnabled = $false }) | ConvertTo-Json | Set-Content "$OutputPath\62-security-defaults.json"
1..9 | ForEach-Object { [pscustomobject]@{ Role = 'Global Administrator'; Member = "admin$_@contoso.com"; Name = "Admin $_"; ObjectType = 'user' } } | Export-Csv "$OutputPath\63-admin-role-members.csv" -NoTypeInformation
@([pscustomobject]@{ DisplayName = 'HR App'; AppId = '1'; Secrets = 1; Certs = 0; NextExpiry = (Get-Date).AddDays(-10).ToString('s') }, [pscustomobject]@{ DisplayName = 'Portal'; AppId = '2'; Secrets = 1; Certs = 0; NextExpiry = (Get-Date).AddDays(200).ToString('s') }) | Export-Csv "$OutputPath\64-app-registrations.csv" -NoTypeInformation
1..6 | ForEach-Object { [pscustomobject]@{ Name = "Compliance $_" } } | Export-Csv "$OutputPath\65-intune-compliance-policies.csv" -NoTypeInformation
1..40 | ForEach-Object { [pscustomobject]@{ DeviceName = "PC$_"; OperatingSystem = 'Windows'; ComplianceState = 'compliant'; UserPrincipalName = "user$_@contoso.com" } } | Export-Csv "$OutputPath\65-intune-managed-devices.csv" -NoTypeInformation
@([pscustomobject]@{ Section = 'Usage report: onedrive-usage'; Error = 'No data (sample)' }) | Export-Csv "$OutputPath\audit-errors.csv" -NoTypeInformation
"<html><body>Whole tenant</body></html>" | Set-Content "$OutputPath\Audit-Summary.html"
Write-Host "Sample audit data written to $OutputPath"
