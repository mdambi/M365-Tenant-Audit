# Tenant policies: domains, CA, auth, roles, apps, Intune
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
# ------------------------------------------------------------------------- POLICIES
if ($Modules -contains 'Policies') {
    Invoke-Section 'Tenant, domains & directory' {
        Export-Both '60-tenant-organization' @($org) -JsonOnly
        Export-Both '60-domains' (Get-MgDomain -All | Select-Object Id, IsVerified, IsDefault, IsInitial, IsAdminManaged, AuthenticationType, PasswordValidityPeriodInDays, PasswordNotificationWindowInDays, SupportedServices)
        Export-Both '60-directory-settings' (Try-Get { Get-MgDirectorySetting -All }) -JsonOnly
        Add-Finding 'Tenant' 'Info' 'Federated (ADFS/3rd-party) domains' @((Get-MgDomain -All) | Where-Object { $_.AuthenticationType -eq 'Federated' }).Count 'Federation must be reconfigured or removed per domain move.'
    }

    Invoke-Section 'Conditional Access' {
        # resolve groups for readable policy exports
        if (-not ($Modules -contains 'Groups')) {
            Try-Get { Get-MgGroup -All -Property id, displayName | ForEach-Object { $script:IdName[$_.Id] = $_.DisplayName } } | Out-Null
        }
        $loc = @(Get-MgIdentityConditionalAccessNamedLocation -All)
        foreach ($l in $loc) { $script:IdName[$l.Id] = $l.DisplayName }
        Export-Both '61-ca-named-locations' $loc

        $ca = @(Get-MgIdentityConditionalAccessPolicy -All)
        Export-Both '61-ca-policies-full' $ca -JsonOnly
        $rows = foreach ($p in $ca) {
            $c = $p.Conditions
            [pscustomobject]@{
                Name = $p.DisplayName; State = $p.State; Created = $p.CreatedDateTime; Modified = $p.ModifiedDateTime
                IncludeUsers = (Resolve-Ids $c.Users.IncludeUsers); ExcludeUsers = (Resolve-Ids $c.Users.ExcludeUsers)
                IncludeGroups = (Resolve-Ids $c.Users.IncludeGroups); ExcludeGroups = (Resolve-Ids $c.Users.ExcludeGroups)
                IncludeRoles = ($c.Users.IncludeRoles -join ';'); IncludeGuests = [bool]$c.Users.IncludeGuestsOrExternalUsers
                IncludeApps = ($c.Applications.IncludeApplications -join ';'); ExcludeApps = ($c.Applications.ExcludeApplications -join ';')
                UserActions = ($c.Applications.IncludeUserActions -join ';')
                Platforms = ($c.Platforms.IncludePlatforms -join ';'); ClientAppTypes = ($c.ClientAppTypes -join ';')
                IncludeLocations = (Resolve-Ids $c.Locations.IncludeLocations); ExcludeLocations = (Resolve-Ids $c.Locations.ExcludeLocations)
                SignInRisk = ($c.SignInRiskLevels -join ';'); UserRisk = ($c.UserRiskLevels -join ';')
                GrantControls = ($p.GrantControls.BuiltInControls -join ';'); GrantOperator = $p.GrantControls.Operator
                AuthStrength = $p.GrantControls.AuthenticationStrength.DisplayName
                SignInFrequency = if ($p.SessionControls.SignInFrequency.IsEnabled) { "$($p.SessionControls.SignInFrequency.Value) $($p.SessionControls.SignInFrequency.Type)" } else { '' }
                PersistentBrowser = $p.SessionControls.PersistentBrowser.Mode
            }
        }
        Export-Csv2 '61-ca-policies' $rows
        Add-Finding 'Policies' 'High' 'Conditional Access policies (enabled / report-only)' @($ca | Where-Object { $_.State -ne 'disabled' }).Count 'Recreate in target (group/user/location GUIDs differ). See 61-ca-policies-full.json.'
        Add-Finding 'Policies' 'Medium' 'Conditional Access named locations' $loc.Count 'Recreate before the policies that reference them.'
    }

    Invoke-Section 'Authentication & identity policies' {
        $sd = Try-Get { Get-MgPolicyIdentitySecurityDefaultEnforcementPolicy }
        if ($sd) { Export-Both '62-security-defaults' @($sd) -JsonOnly; if ($sd.IsEnabled) { Add-Finding 'Policies' 'Info' 'Security Defaults enabled (1 = yes)' 1 'Target tenant needs equivalent baseline (SD or CA).' } }
        $am = Try-Get { Get-MgPolicyAuthenticationMethodPolicy }
        if ($am) {
            Export-Both '62-auth-methods-policy' @($am.AuthenticationMethodConfigurations | ForEach-Object { [pscustomobject]@{ Method = $_.Id; State = $_.State } })
            Export-Both '62-auth-methods-policy-full' @($am) -JsonOnly
        }
        Export-Both '62-auth-strengths' (Try-Get { Get-MgPolicyAuthenticationStrengthPolicy -All })
        Export-Both '62-authorization-policy' (Try-Get { Get-MgPolicyAuthorizationPolicy }) -JsonOnly
        Export-Both '62-cross-tenant-access-policy' (Try-Get { Get-MgPolicyCrossTenantAccessPolicy }) -JsonOnly
        Export-Both '62-cross-tenant-access-partners' (Try-Get { Get-MgPolicyCrossTenantAccessPolicyPartner -All }) -JsonOnly
        Export-Both '62-cross-tenant-access-default' (Try-Get { Get-MgPolicyCrossTenantAccessPolicyDefault }) -JsonOnly
    }

    Invoke-Section 'Admin roles' {
        $rows = foreach ($r in (Get-MgDirectoryRole -All)) {
            foreach ($m in @(Try-Get { Get-MgDirectoryRoleMember -DirectoryRoleId $r.Id -All } | Where-Object { $_ -and $_.AdditionalProperties })) {
                [pscustomobject]@{ Role = $r.DisplayName; Member = $m.AdditionalProperties['userPrincipalName']; Name = $m.AdditionalProperties['displayName']; ObjectType = $m.AdditionalProperties['@odata.type'] -replace '#microsoft.graph.', '' }
            }
        }
        Export-Csv2 '63-admin-role-members' $rows
        Add-Finding 'Policies' 'Medium' 'Global Administrator assignments' @($rows | Where-Object { $_.Role -eq 'Global Administrator' }).Count 'Keep to 2-4 accounts; PIM-eligible assignments are not shown here.'
    }

    Invoke-Section 'Applications' {
        $sp = @(Get-MgServicePrincipal -All -Property id, appId, displayName, appOwnerOrganizationId, accountEnabled, appRoleAssignmentRequired, tags, servicePrincipalType |
            Where-Object { $_.Tags -contains 'WindowsAzureActiveDirectoryIntegratedApp' } |
            Select-Object DisplayName, AppId, AppOwnerOrganizationId, AccountEnabled, AppRoleAssignmentRequired, ServicePrincipalType)
        Export-Csv2 '64-enterprise-apps' $sp
        $apps = @(Get-MgApplication -All -Property id, appId, displayName, signInAudience, createdDateTime, passwordCredentials, keyCredentials |
            Select-Object DisplayName, AppId, SignInAudience, CreatedDateTime,
            @{n = 'Secrets'; e = { @($_.PasswordCredentials).Count } }, @{n = 'Certs'; e = { @($_.KeyCredentials).Count } },
            @{n = 'NextExpiry'; e = { (@($_.PasswordCredentials.EndDateTime) + @($_.KeyCredentials.EndDateTime) | Where-Object { $_ } | Sort-Object | Select-Object -First 1) } })
        Export-Csv2 '64-app-registrations' $apps
        Add-Finding 'Apps' 'Medium' 'App registrations (must be recreated; secrets/certs cannot be exported)' $apps.Count 'Re-register, re-consent and rotate credentials in target.'
        Add-Finding 'Apps' 'Medium' 'Enterprise apps with user assignment required' @($sp | Where-Object { $_.AppRoleAssignmentRequired }).Count 'Assignments are per object ID; recreate after users exist.'
    }

    Invoke-Section 'Intune / device management' {
        $comp = @(Get-MgDeviceManagementDeviceCompliancePolicy -All)
        $conf = @(Get-MgDeviceManagementDeviceConfiguration -All)
        Export-Both '65-intune-compliance-policies' $comp
        Export-Both '65-intune-config-profiles' $conf
        $dev = @(Get-MgDeviceManagementManagedDevice -All -Property id, deviceName, operatingSystem, osVersion, complianceState, userPrincipalName, managementAgent, enrolledDateTime)
        Export-Csv2 '65-intune-managed-devices' ($dev | Where-Object { (-not $Domain.Count) -or (Test-InScope $_.UserPrincipalName) } |
            Select-Object DeviceName, OperatingSystem, OsVersion, ComplianceState, UserPrincipalName, ManagementAgent, EnrolledDateTime)
        Add-Finding 'Intune' 'High' 'Intune compliance + configuration policies' ($comp.Count + $conf.Count) 'Export/import via Intune tenant-to-tenant tooling; devices must be re-enrolled.'
        Add-Finding 'Intune' 'Medium' 'Intune managed devices (tenant-wide)' $dev.Count 'Device wipe/re-enrol or Autopilot re-registration planning.'
    }
}
