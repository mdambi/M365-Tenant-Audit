# OneDrive per user
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
# ------------------------------------------------------------------------- ONEDRIVE
if ($Modules -contains 'OneDrive') {
    Invoke-Section 'OneDrive per user' {
        $od = Get-UsageReport 'Get-MgReportOneDriveUsageAccountDetail' 'onedrive-usage'
        $rows = foreach ($r in $od) {
            $upn = Get-Col $r 'Owner Principal Name', 'User Principal Name'
            if (-not (Test-UserInScope $upn)) { continue }
            [pscustomobject]@{
                Owner = $upn; DisplayName = (Get-Col $r 'Owner Display Name', 'Display Name'); SiteUrl = (Get-Col $r 'Site URL')
                Files = (Get-Col $r 'File Count'); ActiveFiles = (Get-Col $r 'Active File Count')
                UsedGB = ToGB (Get-Col $r 'Storage Used (Byte)'); AllocatedGB = ToGB (Get-Col $r 'Storage Allocated (Byte)')
                LastActivity = (Get-Col $r 'Last Activity Date'); IsDeleted = (Get-Col $r 'Is Deleted')
            }
        }
        Export-Csv2 '20-onedrive-usage' $rows
        $have = @{}; foreach ($r in $rows) { $have[$r.Owner.ToLower()] = $true }
        $missing = @($users | Where-Object { $_.AccountEnabled -and $_.AssignedLicenses.Count -gt 0 -and $_.UserType -eq 'Member' -and -not $have.ContainsKey($_.UserPrincipalName.ToLower()) })
        Export-Csv2 '20-onedrive-not-provisioned' ($missing | Select-Object UserPrincipalName, DisplayName)
        Add-Finding 'OneDrive' 'Info' 'Total OneDrive data in scope (GB)' ([math]::Round((@($rows | Measure-Object UsedGB -Sum).Sum), 0)) 'Capacity planning.'
        Add-Finding 'OneDrive' 'Medium' 'OneDrive accounts over 100 GB' @($rows | Where-Object { $_.UsedGB -gt 100 }).Count 'Plan longer migration windows / throttling.'
        Add-Finding 'OneDrive' 'Low' 'Licensed users without a provisioned OneDrive' $missing.Count 'Nothing to migrate for these users.'
        Add-Finding 'OneDrive' 'Low' 'OneDrive accounts with no activity in 180 days' @($rows | Where-Object { -not $_.LastActivity }).Count 'Candidates to skip.'
    }
}
