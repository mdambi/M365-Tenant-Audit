# Users, licensing, group-based licensing
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
# ------------------------------------------------------------------------- LICENSING + USERS
if ($Modules -contains 'Licensing' -or $Modules -contains 'Users') {
    Invoke-Section 'Users & licensing' {
        $cutoff = (Get-Date).AddDays(-$InactiveDays)
        $mfa = @{}
        Try-Get { Get-MgReportAuthenticationMethodUserRegistrationDetail -All } | ForEach-Object { if ($_) { $mfa[$_.Id] = $_ } }

        $userRows = foreach ($u in $users) {
            $direct = @(); $group = @(); $errs = @()
            foreach ($st in $u.LicenseAssignmentStates) {
                $n = Resolve-Sku $st.SkuId
                if ($st.AssignedByGroup) { $group += $n } else { $direct += $n }
                if ($st.Error -and $st.Error -ne 'None') { $errs += "$($n):$($st.Error)" }
            }
            $last = @($u.SignInActivity.LastSignInDateTime, $u.SignInActivity.LastNonInteractiveSignInDateTime) |
                Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1
            $days = if ($last) { [int]((Get-Date) - [datetime]$last).TotalDays } else { $null }
            $primary = ($u.ProxyAddresses | Where-Object { $_ -cmatch '^SMTP:' } | Select-Object -First 1) -replace '^SMTP:', ''
            $reg = $mfa[$u.Id]
            [pscustomobject]@{
                UserPrincipalName = $u.UserPrincipalName; DisplayName = $u.DisplayName; Mail = $u.Mail
                PrimarySmtp = $primary; AliasCount = @($u.ProxyAddresses).Count
                UserType = $u.UserType; Enabled = $u.AccountEnabled; Synced = [bool]$u.OnPremisesSyncEnabled
                Department = $u.Department; JobTitle = $u.JobTitle; Company = $u.CompanyName; Office = $u.OfficeLocation
                UsageLocation = $u.UsageLocation; Created = $u.CreatedDateTime; LastPasswordChange = $u.LastPasswordChangeDateTime
                LastSignIn = $last; DaysSinceSignIn = $days
                LicenseCount = @($u.AssignedLicenses).Count
                Licenses = ((@($u.AssignedLicenses) | ForEach-Object { Resolve-Sku $_.SkuId }) -join ';')
                DirectLicenses = (($direct | Select-Object -Unique) -join ';')
                GroupLicenses = (($group | Select-Object -Unique) -join ';')
                LicenseErrors = ($errs -join ';')
                MfaRegistered = if ($reg) { $reg.IsMfaRegistered } else { $null }
                AuthMethods = if ($reg) { ($reg.MethodsRegistered -join ';') } else { '' }
            }
        }
        Export-Csv2 '02-users' $userRows

        # SKU inventory with in-scope usage
        $inScopeCount = @{}
        foreach ($u in $users) { foreach ($l in $u.AssignedLicenses) { $inScopeCount["$($l.SkuId)"] = 1 + [int]$inScopeCount["$($l.SkuId)"] } }
        $skuRows = foreach ($s in $skus) {
            [pscustomobject]@{
                SkuPartNumber = $s.SkuPartNumber; FriendlyName = $FriendlySku[$s.SkuPartNumber]; SkuId = $s.SkuId
                Status = $s.CapabilityStatus; Purchased = $s.PrepaidUnits.Enabled; Suspended = $s.PrepaidUnits.Suspended
                Warning = $s.PrepaidUnits.Warning; ConsumedTenantWide = $s.ConsumedUnits
                AvailableTenantWide = ($s.PrepaidUnits.Enabled - $s.ConsumedUnits)
                AssignedInScope = [int]$inScopeCount["$($s.SkuId)"]
                ServicePlans = (($s.ServicePlans | Select-Object -ExpandProperty ServicePlanName) -join ';')
            }
        }
        Export-Csv2 '01-license-skus' $skuRows

        # per-user x per-license rows incl. disabled plans (for exact replication in target tenant)
        $planNames = @{}
        foreach ($s in $skus) { foreach ($p in $s.ServicePlans) { $planNames["$($p.ServicePlanId)"] = $p.ServicePlanName } }
        $assign = foreach ($u in $users) {
            foreach ($st in $u.LicenseAssignmentStates) {
                [pscustomobject]@{
                    UserPrincipalName = $u.UserPrincipalName; Sku = (Resolve-Sku $st.SkuId)
                    Source = if ($st.AssignedByGroup) { 'Group' } else { 'Direct' }
                    GroupId = $st.AssignedByGroup; GroupName = $script:IdName["$($st.AssignedByGroup)"]
                    State = $st.State; Error = $st.Error
                    DisabledPlans = ((@($st.DisabledPlans) | ForEach-Object { $planNames["$_"] }) -join ';')
                }
            }
        }
        Export-Csv2 '03-license-assignments' $assign

        # findings
        $lic = @($userRows | Where-Object { $_.LicenseCount -gt 0 })
        Add-Finding 'Licensing' 'High' 'Disabled accounts still holding licenses' @($lic | Where-Object { -not $_.Enabled }).Count 'Reclaim licenses / confirm leavers are not migrated.'
        Add-Finding 'Licensing' 'Medium' "Licensed enabled users with no sign-in for $InactiveDays+ days (or never)" @($lic | Where-Object { $_.Enabled -and ($null -eq $_.DaysSinceSignIn -or $_.DaysSinceSignIn -gt $InactiveDays) }).Count 'Review before migration; candidates to exclude or archive.'
        Add-Finding 'Licensing' 'High' 'Users with license assignment errors' @($userRows | Where-Object { $_.LicenseErrors }).Count 'Fix conflicts (usage location, duplicate service plans) in source before cutover.'
        Add-Finding 'Licensing' 'Low' 'Enabled member accounts with no license' @($userRows | Where-Object { $_.Enabled -and $_.UserType -eq 'Member' -and $_.LicenseCount -eq 0 }).Count 'Service/shared/orphaned accounts? Decide whether they migrate.'
        Add-Finding 'Licensing' 'Low' 'Licensed users with no usage location' @($lic | Where-Object { -not $_.UsageLocation }).Count 'Set UsageLocation in target before assigning licenses.'
        Add-Finding 'Identity' 'High' 'Enabled members with no MFA method registered' @($userRows | Where-Object { $_.Enabled -and $_.UserType -eq 'Member' -and $_.MfaRegistered -eq $false }).Count 'Plan MFA re-registration; methods do not migrate between tenants.'
        Add-Finding 'Identity' 'Info' 'On-premises synced accounts in scope' @($userRows | Where-Object { $_.Synced }).Count 'Hard/soft match plan needed for hybrid identity.'
        Add-Finding 'Identity' 'Info' 'Cloud-only accounts in scope' @($userRows | Where-Object { -not $_.Synced -and $_.UserType -eq 'Member' }).Count 'Recreate or migrate via third-party tool.'
    }
    Invoke-Section 'Group-based licensing' {
        $gl = @(Get-MgGroup -All -Property id, displayName, assignedLicenses, licenseProcessingState, mail |
            Where-Object { $_.AssignedLicenses.Count -gt 0 })
        $rows = $gl | ForEach-Object {
            [pscustomobject]@{
                Group = $_.DisplayName; GroupId = $_.Id; Mail = $_.Mail
                Skus = ((@($_.AssignedLicenses) | ForEach-Object { Resolve-Sku $_.SkuId }) -join ';')
                DisabledPlansCount = (@($_.AssignedLicenses | ForEach-Object { @($_.DisabledPlans).Count } | Measure-Object -Sum).Sum)
                ProcessingState = $_.LicenseProcessingState.State
            }
        }
        Export-Csv2 '04-license-groups' $rows
    }
}
