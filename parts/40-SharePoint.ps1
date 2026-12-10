# SharePoint sites and tenant settings
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
# ------------------------------------------------------------------------- SHAREPOINT
if ($Modules -contains 'SharePoint') {
    Invoke-Section 'SharePoint sites' {
        $sp = Get-UsageReport 'Get-MgReportSharePointSiteUsageDetail' 'sharepoint-usage'
        $rows = foreach ($r in $sp) {
            $owner = Get-Col $r 'Owner Principal Name'
            [pscustomobject]@{
                SiteUrl = (Get-Col $r 'Site URL'); Owner = $owner; OwnerName = (Get-Col $r 'Owner Display Name')
                Template = (Get-Col $r 'Root Web Template'); Files = (Get-Col $r 'File Count'); ActiveFiles = (Get-Col $r 'Active File Count')
                PageViews = (Get-Col $r 'Page View Count'); UsedGB = ToGB (Get-Col $r 'Storage Used (Byte)')
                AllocatedGB = ToGB (Get-Col $r 'Storage Allocated (Byte)'); LastActivity = (Get-Col $r 'Last Activity Date')
                IsDeleted = (Get-Col $r 'Is Deleted')
                InScopeByOwner = if ($Domain.Count) { Test-InScope $owner } else { $true }
            }
        }
        Export-Csv2 '30-sharepoint-sites' $rows
        if ($Domain.Count) { Write-Warn '  Sites are matched to the domain by owner only; group-owned sites may need manual attribution (see InScopeByOwner).' }

        $scoped = @($rows | Where-Object { $_.InScopeByOwner -and $_.Template -notmatch 'SPSPERS' })
        Add-Finding 'SharePoint' 'Info' 'Sites in scope' $scoped.Count 'Site-by-site migration scope.'
        Add-Finding 'SharePoint' 'Info' 'Total SharePoint data in scope (GB)' ([math]::Round((@($scoped | Measure-Object UsedGB -Sum).Sum), 0)) 'Capacity planning.'
        Add-Finding 'SharePoint' 'Medium' 'Sites over 100 GB' @($scoped | Where-Object { $_.UsedGB -gt 100 }).Count 'Split or schedule separately.'
        Add-Finding 'SharePoint' 'Low' 'Sites with no activity in 180 days' @($scoped | Where-Object { -not $_.LastActivity }).Count 'Candidates to archive rather than migrate.'

        # tenant sharing settings via Graph
        $st = Try-Get { Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/admin/sharepoint/settings' }
        if ($st) { Export-Both '31-sharepoint-tenant-settings-graph' @([pscustomobject]$st) -JsonOnly }
    }

    if ($IncludeSPODetail) {
        Invoke-Section 'SharePoint Online module detail' {
            if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) { throw 'Microsoft.Online.SharePoint.PowerShell not installed.' }
            Connect-SPOService -Url "https://$tenantPrefix-admin.sharepoint.com"
            $connected.Spo = $true
            $sites = Get-SPOSite -Limit All -IncludePersonalSite:$false | Select-Object Url, Title, Owner, Template, StorageUsageCurrent, StorageQuota,
                SharingCapability, LockState, LastContentModifiedDate, ConditionalAccessPolicy, SensitivityLabel, GroupId, IsTeamsConnected, HubSiteId
            Export-Csv2 '32-sharepoint-sites-spo' $sites
            Export-Both '32-sharepoint-tenant-spo' (Get-SPOTenant) -JsonOnly
            Add-Finding 'SharePoint' 'Medium' 'Sites allowing anonymous (Anyone) links' @($sites | Where-Object { $_.SharingCapability -eq 'ExternalUserAndGuestSharing' }).Count 'Review external sharing posture before replicating.'
            Add-Finding 'SharePoint' 'Low' 'Sites with a sensitivity label' @($sites | Where-Object { $_.SensitivityLabel }).Count 'Recreate labels in target before migrating.'
        }
    }
}
