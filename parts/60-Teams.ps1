# Teams, activity and policies
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
# ------------------------------------------------------------------------- TEAMS
if ($Modules -contains 'Teams') {
    Invoke-Section 'Teams' {
        $teamGroups = @(Get-MgGroup -All -Filter "resourceProvisioningOptions/Any(x:x eq 'Team')" -Property id, displayName, mail, visibility, createdDateTime, description)
        $rows = New-Object System.Collections.Generic.List[object]
        $i = 0
        foreach ($t in $teamGroups) {
            $i++; if ($i % 25 -eq 0) { Write-Host "    team $i/$($teamGroups.Count)" }
            $owners = @(Try-Get { Get-MgGroupOwner -GroupId $t.Id -All } | Where-Object { $_ })
            $ownerUpns = @($owners | Where-Object { $_.AdditionalProperties } | ForEach-Object { $_.AdditionalProperties['userPrincipalName'] } | Where-Object { $_ })
            $inScope = (-not $Domain.Count) -or (Test-InScope $t.Mail) -or (@($ownerUpns | Where-Object { Test-InScope $_ }).Count -gt 0)
            if (-not $inScope) { continue }
            $members = Try-Get { Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/groups/$($t.Id)/members/`$count" -Headers @{ ConsistencyLevel = 'eventual' } }
            $ch = @(Try-Get { Get-MgTeamChannel -TeamId $t.Id -All } | Where-Object { $_ })
            $rows.Add([pscustomobject]@{
                    Team = $t.DisplayName; Id = $t.Id; Mail = $t.Mail; Visibility = $t.Visibility; Created = $t.CreatedDateTime
                    Owners = ($ownerUpns -join ';'); OwnerCount = $ownerUpns.Count; MemberCount = $members
                    Channels = $ch.Count
                    PrivateChannels = @($ch | Where-Object { $_.MembershipType -eq 'private' }).Count
                    SharedChannels = @($ch | Where-Object { $_.MembershipType -eq 'shared' }).Count
                    Description = $t.Description
                })
        }
        Export-Csv2 '50-teams' $rows
        Add-Finding 'Teams' 'Info' 'Teams in scope' $rows.Count 'Teams structure must be recreated; chat history needs a dedicated tool.'
        Add-Finding 'Teams' 'Medium' 'Teams with private/shared channels' @($rows | Where-Object { $_.PrivateChannels -gt 0 -or $_.SharedChannels -gt 0 }).Count 'Private/shared channel migration needs extra care.'
        Add-Finding 'Teams' 'Medium' 'Teams with no owner' @($rows | Where-Object { $_.OwnerCount -eq 0 }).Count 'Assign owners before migrating.'
        Add-Finding 'Teams' 'Low' 'Teams with a single owner' @($rows | Where-Object { $_.OwnerCount -eq 1 }).Count 'Resilience risk.'

        $ta = Try-Get { Get-UsageReport 'Get-MgReportTeamUserActivityUserDetail' 'teams-user-activity' }
        $trows = foreach ($r in @($ta)) {
            $upn = Get-Col $r 'User Principal Name'
            if (-not (Test-UserInScope $upn)) { continue }
            [pscustomobject]@{
                User = $upn; LastActivity = (Get-Col $r 'Last Activity Date'); TeamChat = (Get-Col $r 'Team Chat Message Count')
                PrivateChat = (Get-Col $r 'Private Chat Message Count'); Calls = (Get-Col $r 'Call Count'); Meetings = (Get-Col $r 'Meeting Count')
                MeetingsOrganized = (Get-Col $r 'Meetings Organized Count'); IsDeleted = (Get-Col $r 'Is Deleted')
            }
        }
        Export-Csv2 '51-teams-user-activity' $trows
    }

    if ($IncludeTeamsPolicies) {
        Invoke-Section 'Teams policies (MicrosoftTeams module)' {
            if (-not (Get-Module -ListAvailable -Name MicrosoftTeams)) { throw 'MicrosoftTeams module not installed.' }
            Connect-MicrosoftTeams | Out-Null
            $connected.Teams = $true
            $pol = [ordered]@{
                'meeting' = 'Get-CsTeamsMeetingPolicy'; 'messaging' = 'Get-CsTeamsMessagingPolicy'; 'calling' = 'Get-CsTeamsCallingPolicy'
                'app-permission' = 'Get-CsTeamsAppPermissionPolicy'; 'app-setup' = 'Get-CsTeamsAppSetupPolicy'; 'channels' = 'Get-CsTeamsChannelsPolicy'
                'events' = 'Get-CsTeamsEventsPolicy'; 'live-events' = 'Get-CsTeamsMeetingBroadcastPolicy'; 'federation' = 'Get-CsTenantFederationConfiguration'
                'client-config' = 'Get-CsTeamsClientConfiguration'; 'guest-meeting' = 'Get-CsTeamsGuestMeetingConfiguration'; 'guest-messaging' = 'Get-CsTeamsGuestMessagingConfiguration'
            }
            foreach ($k in $pol.Keys) { Export-Both "52-teams-policy-$k" (Try-Get { & $pol[$k] }) }
            $cs = Get-CsOnlineUser | Where-Object { Test-InScope $_.UserPrincipalName } |
                Select-Object UserPrincipalName, TeamsMeetingPolicy, TeamsMessagingPolicy, TeamsCallingPolicy, TeamsAppPermissionPolicy, TeamsAppSetupPolicy,
                    TeamsChannelsPolicy, TeamsEventsPolicy, OnlineVoiceRoutingPolicy, EnterpriseVoiceEnabled, LineUri
            Export-Csv2 '53-teams-user-policy-assignments' $cs
            Add-Finding 'Teams' 'Medium' 'Users with a non-default Teams policy assigned' @($cs | Where-Object { $_.TeamsMeetingPolicy -or $_.TeamsMessagingPolicy -or $_.TeamsCallingPolicy -or $_.TeamsAppPermissionPolicy -or $_.TeamsAppSetupPolicy }).Count 'Recreate custom policies and re-assign in target.'
            Add-Finding 'Teams' 'High' 'Users with Teams Phone / LineUri numbers' @($cs | Where-Object { $_.LineUri }).Count 'Number porting / Direct Routing plan needed.'
        }
    }
}
