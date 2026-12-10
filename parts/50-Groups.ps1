# Groups
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
# ------------------------------------------------------------------------- GROUPS
if ($Modules -contains 'Groups') {
    Invoke-Section 'Groups' {
        $gp = 'id', 'displayName', 'mail', 'mailEnabled', 'securityEnabled', 'groupTypes', 'membershipRule', 'membershipRuleProcessingState',
              'createdDateTime', 'visibility', 'onPremisesSyncEnabled', 'resourceProvisioningOptions', 'assignedLicenses'
        $groups = @(Get-MgGroup -All -Property $gp)
        foreach ($g in $groups) { $script:IdName[$g.Id] = $g.DisplayName }
        $rows = foreach ($g in $groups) {
            $type = if ($g.GroupTypes -contains 'Unified') { 'Microsoft 365' }
            elseif ($g.MailEnabled -and $g.SecurityEnabled) { 'Mail-enabled security' }
            elseif ($g.MailEnabled) { 'Distribution' } else { 'Security' }
            $match = if (-not $Domain.Count) { 'n/a' } elseif ($g.Mail) { if (Test-InScope $g.Mail) { 'yes' } else { 'no' } } else { 'unknown' }
            [pscustomobject]@{
                Name = $g.DisplayName; Id = $g.Id; Mail = $g.Mail; Type = $type; DomainMatch = $match
                Dynamic = ($g.GroupTypes -contains 'DynamicMembership'); MembershipRule = $g.MembershipRule
                IsTeam = ($g.ResourceProvisioningOptions -contains 'Team'); Visibility = $g.Visibility
                Synced = [bool]$g.OnPremisesSyncEnabled; GroupLicensed = ($g.AssignedLicenses.Count -gt 0); Created = $g.CreatedDateTime
            }
        }
        Export-Csv2 '40-groups' $rows
        Add-Finding 'Groups' 'Info' 'Dynamic groups (rules must be re-created)' @($rows | Where-Object { $_.Dynamic }).Count 'Membership rules reference tenant attributes; review and re-create.'
    }
}
