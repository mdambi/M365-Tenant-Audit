# Assessment checks. Each check reads the loaded audit data in $D and returns Status (Pass/Warn/Fail/Info/NA), Detail, Count.
# Dot-sourced by New-M365AuditReport.ps1 - edit thresholds, wording and recommendations here.

function Res([string]$Status, [string]$Detail, [int]$Count = 0) { @{ Status = $Status; Detail = $Detail; Count = $Count } }
function Skip([string]$Why = 'Data not collected in this audit run.') { @{ Status = 'NA'; Detail = $Why; Count = 0 } }
function IsTrue($v) { "$v" -eq 'True' }
function Pct([double]$part, [double]$whole) { if ($whole -le 0) { 0 } else { [math]::Round(100 * $part / $whole) } }

$script:Pillars = @('Identity & Access', 'Licensing', 'Messaging', 'Data & Storage', 'Collaboration', 'Governance & Policy')

$script:Checks = @(
    # ----------------------------------------------------------------- Identity & Access
    @{ Id = 'ID-01'; Pillar = 'Identity & Access'; Title = 'MFA registered for enabled members'; Severity = 'High'; Effort = 'M'; Phase = 1; Value = 'Risk'
        Rec = 'Run an MFA registration campaign and require MFA through Conditional Access. Aim for 100% registered before any migration - methods do not transfer between tenants.'
        Test = {
            if ($null -eq $D.Users) { return Skip }
            $m = @($D.Users | Where-Object { (IsTrue $_.Enabled) -and $_.UserType -eq 'Member' -and $_.MfaRegistered -ne '' })
            if ($m.Count -eq 0) { return Skip 'MFA registration data unavailable (needs AuditLog.Read.All and Entra ID P1).' }
            $bad = @($m | Where-Object { $_.MfaRegistered -eq 'False' })
            $p = Pct $bad.Count $m.Count
            $s = if ($bad.Count -eq 0) { 'Pass' } elseif ($p -lt 10) { 'Warn' } else { 'Fail' }
            Res $s "$($bad.Count) of $($m.Count) enabled members ($p%) have no MFA method registered." $bad.Count
        } },
    @{ Id = 'ID-02'; Pillar = 'Identity & Access'; Title = 'Baseline sign-in protection (Security Defaults or Conditional Access)'; Severity = 'High'; Effort = 'M'; Phase = 1; Value = 'Risk'
        Rec = 'Enable Security Defaults, or better, deploy a Conditional Access baseline (MFA for all, block legacy authentication, MFA for admins, compliant/known device for sensitive apps).'
        Test = {
            if ($null -eq $D.CA -and $null -eq $D.SecDef) { return Skip 'Policies section was not part of this audit.' }
            $en = @($D.CA | Where-Object { $_.State -ne 'disabled' })
            $sd = ($D.SecDef -and (IsTrue $D.SecDef.IsEnabled))
            if ($en.Count -gt 0) { return Res 'Pass' "$($en.Count) Conditional Access policies are enabled or in report-only mode." $en.Count }
            if ($sd) { return Res 'Pass' 'Security Defaults are enabled.' 1 }
            Res 'Fail' 'No Conditional Access policies and Security Defaults are off.' 0
        } },
    @{ Id = 'ID-03'; Pillar = 'Identity & Access'; Title = 'MFA required for all users by policy'; Severity = 'High'; Effort = 'S'; Phase = 1; Value = 'Risk'
        Rec = 'Create (or switch from report-only to enforced) a Conditional Access policy requiring MFA for all users and all cloud apps, with a tested break-glass exclusion.'
        Test = {
            if ($null -eq $D.CA) { return Skip 'Policies section was not part of this audit.' }
            $sd = ($D.SecDef -and (IsTrue $D.SecDef.IsEnabled))
            $pol = @($D.CA | Where-Object { $_.State -eq 'enabled' -and $_.GrantControls -match 'mfa' -and $_.IncludeUsers -match 'All' })
            if ($pol.Count -gt 0) { return Res 'Pass' "$($pol.Count) enforced policy(ies) require MFA for all users." $pol.Count }
            if ($sd) { return Res 'Pass' 'Security Defaults enforce MFA.' 1 }
            $any = @($D.CA | Where-Object { $_.State -ne 'disabled' })
            if ($any.Count -gt 0) { return Res 'Warn' 'Conditional Access exists but no enforced policy requires MFA for all users (some may be report-only).' 0 }
            Res 'Fail' 'Nothing enforces MFA for all users.' 0
        } },
    @{ Id = 'ID-04'; Pillar = 'Identity & Access'; Title = 'Legacy authentication blocked'; Severity = 'High'; Effort = 'S'; Phase = 1; Value = 'Risk'
        Rec = 'Block legacy authentication with Conditional Access after confirming no business apps depend on it (check sign-in logs for legacy clients first).'
        Test = {
            if ($null -eq $D.CA) { return Skip 'Policies section was not part of this audit.' }
            if ($D.SecDef -and (IsTrue $D.SecDef.IsEnabled)) { return Res 'Pass' 'Security Defaults block legacy authentication.' 1 }
            $pol = @($D.CA | Where-Object { $_.State -eq 'enabled' -and $_.ClientAppTypes -match 'exchangeActiveSync|other' -and $_.GrantControls -match 'block' })
            if ($pol.Count -gt 0) { Res 'Pass' "$($pol.Count) policy(ies) block legacy authentication." $pol.Count } else { Res 'Warn' 'No enforced policy blocks legacy authentication clients.' 0 }
        } },
    @{ Id = 'ID-05'; Pillar = 'Identity & Access'; Title = 'Number of Global Administrators'; Severity = 'Medium'; Effort = 'S'; Phase = 1; Value = 'Risk'
        Rec = 'Keep 2-4 permanent Global Administrators (plus break-glass accounts). Move everyone else to least-privilege roles and use PIM for just-in-time access.'
        Test = {
            if ($null -eq $D.Roles) { return Skip 'Policies section was not part of this audit.' }
            $ga = @($D.Roles | Where-Object { $_.Role -eq 'Global Administrator' } | Select-Object -ExpandProperty Member -Unique)
            $n = $ga.Count
            if ($n -ge 2 -and $n -le 5) { Res 'Pass' "$n Global Administrators." $n }
            elseif ($n -le 1 -or $n -le 10) { Res 'Warn' "$n Global Administrator(s) - recommended range is 2-5." $n }
            else { Res 'Fail' "$n Global Administrators - far above the recommended 2-5." $n }
        } },
    @{ Id = 'ID-06'; Pillar = 'Identity & Access'; Title = 'Identity model (synced vs cloud-only)'; Severity = 'Low'; Effort = 'S'; Phase = 3; Value = 'Migration'
        Rec = 'Synced accounts need a hard/soft-match or re-provisioning plan; cloud-only accounts must be recreated or moved with a migration tool.'
        Test = {
            if ($null -eq $D.Users) { return Skip }
            $m = @($D.Users | Where-Object { $_.UserType -eq 'Member' })
            $sy = @($m | Where-Object { IsTrue $_.Synced }).Count
            Res 'Info' "$sy synced from on-premises AD, $($m.Count - $sy) cloud-only (members)." $sy
        } },

    # ----------------------------------------------------------------- Licensing
    @{ Id = 'LI-01'; Pillar = 'Licensing'; Title = 'Disabled accounts still holding licenses'; Severity = 'Medium'; Effort = 'S'; Phase = 1; Value = 'Cost'
        Rec = 'Remove licenses from disabled accounts (convert leavers to shared mailboxes or archive first where data must be retained). Automate with a leaver workflow.'
        Test = {
            if ($null -eq $D.Users) { return Skip }
            $x = @($D.Users | Where-Object { -not (IsTrue $_.Enabled) -and (Num $_.LicenseCount) -gt 0 })
            if ($x.Count -eq 0) { Res 'Pass' 'No disabled accounts hold licenses.' 0 } else { Res 'Fail' "$($x.Count) disabled accounts still consume licenses." $x.Count }
        } },
    @{ Id = 'LI-02'; Pillar = 'Licensing'; Title = 'Licensed users inactive beyond threshold'; Severity = 'Medium'; Effort = 'M'; Phase = 2; Value = 'Cost'
        Rec = 'Review inactive licensed accounts with line managers; reclaim licenses or downgrade to cheaper plans. Exclude these users from the migration scope where appropriate.'
        Test = {
            if ($null -eq $D.Users) { return Skip }
            $lic = @($D.Users | Where-Object { (IsTrue $_.Enabled) -and (Num $_.LicenseCount) -gt 0 })
            if (@($D.Users | Where-Object { $_.DaysSinceSignIn -ne '' }).Count -eq 0) { return Skip 'Sign-in activity unavailable (needs Entra ID P1).' }
            $x = @($lic | Where-Object { $_.DaysSinceSignIn -eq '' -or (Num $_.DaysSinceSignIn) -gt $InactiveDays })
            $p = Pct $x.Count $lic.Count
            $s = if ($x.Count -eq 0) { 'Pass' } elseif ($p -lt 10) { 'Warn' } else { 'Fail' }
            Res $s "$($x.Count) of $($lic.Count) licensed users ($p%) have not signed in for $InactiveDays+ days (or never)." $x.Count
        } },
    @{ Id = 'LI-03'; Pillar = 'Licensing'; Title = 'License assignment errors'; Severity = 'High'; Effort = 'S'; Phase = 1; Value = 'Governance'
        Rec = 'Resolve group-based licensing conflicts (missing usage location, overlapping service plans, insufficient seats) so assignments are deterministic.'
        Test = {
            if ($null -eq $D.Users) { return Skip }
            $x = @($D.Users | Where-Object { $_.LicenseErrors -ne '' })
            if ($x.Count -eq 0) { Res 'Pass' 'No license assignment errors.' 0 } else { Res 'Fail' "$($x.Count) users have license assignment errors." $x.Count }
        } },
    @{ Id = 'LI-04'; Pillar = 'Licensing'; Title = 'Purchased but unassigned licenses'; Severity = 'Low'; Effort = 'S'; Phase = 2; Value = 'Cost'
        Rec = 'Right-size subscriptions at renewal; reduce seat counts where unassigned licenses exceed a small growth buffer.'
        Test = {
            if ($null -eq $D.Skus) { return Skip }
            $x = @($D.Skus | Where-Object { (Num $_.Purchased) -gt 0 -and (Num $_.Purchased) -lt 10000 -and (Num $_.AvailableTenantWide) -gt 0 -and $_.Status -eq 'Enabled' })
            $seats = 0; foreach ($s in $x) { $seats += (Num $s.AvailableTenantWide) }
            $pur = SumP $x 'Purchased'
            $p = Pct $seats $pur
            if ($seats -le 0) { Res 'Pass' 'All purchased seats are assigned.' 0 }
            elseif ($p -lt 10) { Res 'Pass' "$seats unassigned seats ($p% of purchased) - within a normal buffer." ([int]$seats) }
            else { Res 'Warn' "$seats unassigned seats across $($x.Count) SKUs ($p% of purchased)." ([int]$seats) }
        } },
    @{ Id = 'LI-05'; Pillar = 'Licensing'; Title = 'Group-based licensing adoption'; Severity = 'Low'; Effort = 'M'; Phase = 3; Value = 'Governance'
        Rec = 'Move direct license assignments to group-based licensing (by department/role) to make joiners/movers/leavers automatic and migrations repeatable.'
        Test = {
            if ($null -eq $D.Assign) { return Skip }
            $tot = @($D.Assign).Count
            $users = @($D.Assign | Select-Object -ExpandProperty UserPrincipalName -Unique).Count
            if ($users -lt 25) { return Res 'Info' "Only $users licensed users - group-based licensing is optional at this size." 0 }
            $grp = @($D.Assign | Where-Object { $_.Source -eq 'Group' }).Count
            $p = Pct $grp $tot
            if ($p -ge 50) { Res 'Pass' "$p% of license assignments come from groups." $grp } else { Res 'Warn' "Only $p% of license assignments come from groups ($grp of $tot)." $grp }
        } },
    @{ Id = 'LI-06'; Pillar = 'Licensing'; Title = 'Licensed users missing usage location'; Severity = 'Low'; Effort = 'S'; Phase = 2; Value = 'Governance'
        Rec = 'Set a usage location on every licensed user (required to assign licenses and for data residency features); populate it from HR data or a default.'
        Test = {
            if ($null -eq $D.Users) { return Skip }
            $x = @($D.Users | Where-Object { (Num $_.LicenseCount) -gt 0 -and $_.UsageLocation -eq '' })
            if ($x.Count -eq 0) { Res 'Pass' 'All licensed users have a usage location.' 0 } else { Res 'Warn' "$($x.Count) licensed users have no usage location." $x.Count }
        } },

    # ----------------------------------------------------------------- Messaging
    @{ Id = 'EX-01'; Pillar = 'Messaging'; Title = 'Mailboxes forwarding mail externally'; Severity = 'High'; Effort = 'S'; Phase = 1; Value = 'Risk'
        Rec = 'Review every mailbox-level forward; remove unapproved ones, disable automatic external forwarding in the outbound spam policy, and alert on new forwarding rules.'
        Test = {
            if ($null -eq $D.Mbx) { return Skip }
            $x = @($D.Mbx | Where-Object { $_.ForwardingSmtp -ne '' -or $_.ForwardingAddress -ne '' })
            if ($x.Count -eq 0) { Res 'Pass' 'No mailbox-level forwarding configured.' 0 } else { Res 'Fail' "$($x.Count) mailboxes have forwarding configured." $x.Count }
        } },
    @{ Id = 'EX-02'; Pillar = 'Messaging'; Title = 'Mailbox auditing enabled'; Severity = 'Medium'; Effort = 'S'; Phase = 2; Value = 'Risk'
        Rec = 'Enable mailbox auditing for all mailboxes (on by default in most tenants) and keep audit retention aligned with your compliance requirements.'
        Test = {
            if ($null -eq $D.Mbx) { return Skip }
            $x = @($D.Mbx | Where-Object { $_.Type -eq 'UserMailbox' -and $_.AuditEnabled -eq 'False' })
            if ($x.Count -eq 0) { Res 'Pass' 'Auditing is enabled on all user mailboxes.' 0 } else { Res 'Warn' "$($x.Count) user mailboxes have auditing disabled." $x.Count }
        } },
    @{ Id = 'EX-03'; Pillar = 'Messaging'; Title = 'DKIM enabled on custom domains'; Severity = 'Medium'; Effort = 'S'; Phase = 2; Value = 'Risk'
        Rec = 'Publish the DKIM CNAME records and enable signing for every custom domain; pair with SPF and a DMARC policy moving from none to quarantine/reject.'
        Test = {
            if ($null -eq $D.Dkim) { return Skip }
            $c = @($D.Dkim | Where-Object { $_.Domain -notmatch 'onmicrosoft\.com$' })
            if ($c.Count -eq 0) { return Skip 'No custom-domain DKIM configuration returned.' }
            $x = @($c | Where-Object { $_.Enabled -eq 'False' })
            if ($x.Count -eq 0) { Res 'Pass' "DKIM is enabled on all $($c.Count) custom domains." 0 } else { Res 'Warn' "DKIM is not enabled on $($x.Count) of $($c.Count) custom domains." $x.Count }
        } },
    @{ Id = 'EX-04'; Pillar = 'Messaging'; Title = 'Large mailboxes (over 50 GB primary)'; Severity = 'Medium'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Plan these mailboxes as separate, longer-running migration batches; consider trimming or archiving first and check target license/quota limits.'
        Test = {
            if ($null -eq $D.Mbx) { return Skip }
            $x = @($D.Mbx | Where-Object { (Num $_.PrimaryGB) -gt 50 })
            Res 'Info' "$($x.Count) mailboxes exceed 50 GB." $x.Count
        } },
    @{ Id = 'EX-05'; Pillar = 'Messaging'; Title = 'Online archives'; Severity = 'Medium'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Confirm the chosen migration method supports archive mailboxes (including auto-expanding archives) and size them separately in the plan.'
        Test = {
            if ($null -eq $D.Mbx) { return Skip }
            $x = @($D.Mbx | Where-Object { IsTrue $_.ArchiveEnabled })
            Res 'Info' "$($x.Count) mailboxes have an online archive ($(N (SumP $x 'ArchiveGB') 0) GB known archive data)." $x.Count
        } },
    @{ Id = 'EX-06'; Pillar = 'Messaging'; Title = 'Mailboxes on litigation or in-place hold'; Severity = 'High'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Holds do not move with the mailbox. Agree with Legal/Compliance how holds are preserved (re-apply in target before migration, or retain source tenant).'
        Test = {
            if ($null -eq $D.Mbx) { return Skip }
            $x = @($D.Mbx | Where-Object { (IsTrue $_.LitigationHold) -or $_.InPlaceHolds -ne '' })
            Res 'Info' "$($x.Count) mailboxes are under a hold." $x.Count
        } },
    @{ Id = 'EX-07'; Pillar = 'Messaging'; Title = 'Shared, room and equipment mailboxes with delegation'; Severity = 'Medium'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Recreate shared/resource mailboxes in the target and re-grant Full Access / Send As in the same wave as the users who use them.'
        Test = {
            if ($null -eq $D.Mbx) { return Skip }
            $x = @($D.Mbx | Where-Object { $_.Type -ne 'UserMailbox' })
            $perm = if ($null -ne $D.MbxPerm) { @($D.MbxPerm).Count } else { 0 }
            Res 'Info' "$($x.Count) non-user mailboxes and $perm delegated permission entries recorded." $x.Count
        } },
    @{ Id = 'EX-08'; Pillar = 'Messaging'; Title = 'Mail flow configuration to recreate'; Severity = 'Medium'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Document and recreate transport rules and connectors in the target; plan the MX / SPF / DKIM / DMARC cut-over per domain.'
        Test = {
            if ($null -eq $D.Mbx) { return Skip }
            $tr = if ($null -ne $D.Rules) { @($D.Rules).Count } else { 0 }
            $cn = 0; foreach ($k in 'ConnIn', 'ConnOut') { if ($null -ne $D[$k]) { $cn += @($D[$k]).Count } }
            Res 'Info' "$tr transport rules and $cn connectors." ($tr + $cn)
        } },

    # ----------------------------------------------------------------- Data & Storage
    @{ Id = 'DA-01'; Pillar = 'Data & Storage'; Title = 'Inactive SharePoint sites (no activity in 180 days)'; Severity = 'Low'; Effort = 'M'; Phase = 2; Value = 'Cost'
        Rec = 'Archive or delete stale sites (apply site lifecycle policies) before migrating - it reduces cost, risk and migration time.'
        Test = {
            if ($null -eq $D.Sites) { return Skip }
            $s = @($D.Sites | Where-Object { $_.Template -notmatch 'SPSPERS' -and $_.IsDeleted -ne 'True' })
            if ($s.Count -eq 0) { return Skip 'No sites returned (usage report may be empty for new tenants).' }
            $x = @($s | Where-Object { $_.LastActivity -eq '' })
            $p = Pct $x.Count $s.Count
            if ($p -lt 15) { Res 'Pass' "$($x.Count) of $($s.Count) sites ($p%) have no activity in 180 days." $x.Count } else { Res 'Warn' "$($x.Count) of $($s.Count) sites ($p%) have no activity in 180 days." $x.Count }
        } },
    @{ Id = 'DA-02'; Pillar = 'Data & Storage'; Title = 'Very large OneDrive accounts or sites (over 100 GB)'; Severity = 'Medium'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Schedule large accounts/sites in dedicated waves with throttling headroom; ask owners to clean up before migration.'
        Test = {
            if ($null -eq $D.OD -and $null -eq $D.Sites) { return Skip }
            $o = @($D.OD | Where-Object { (Num $_.UsedGB) -gt 100 }).Count
            $s = @($D.Sites | Where-Object { (Num $_.UsedGB) -gt 100 -and $_.Template -notmatch 'SPSPERS' }).Count
            Res 'Info' "$o OneDrive accounts and $s sites exceed 100 GB." ($o + $s)
        } },
    @{ Id = 'DA-03'; Pillar = 'Data & Storage'; Title = 'Licensed users without a provisioned OneDrive'; Severity = 'Low'; Effort = 'S'; Phase = 3; Value = 'Migration'
        Rec = 'Nothing to migrate for these users; pre-provision OneDrive in the target only if users need it on day one.'
        Test = {
            if ($null -eq $D.ODMissing) { return Skip }
            Res 'Info' "$(@($D.ODMissing).Count) licensed, enabled users have no OneDrive provisioned." @($D.ODMissing).Count
        } },

    # ----------------------------------------------------------------- Collaboration
    @{ Id = 'CO-01'; Pillar = 'Collaboration'; Title = 'Teams with no owner'; Severity = 'Medium'; Effort = 'S'; Phase = 2; Value = 'Governance'
        Rec = 'Assign at least two owners to every team (or archive it). Ownerless teams cannot be managed and cause approval bottlenecks.'
        Test = {
            if ($null -eq $D.Teams) { return Skip }
            if (@($D.Teams).Count -eq 0) { return Skip 'No teams returned.' }
            $x = @($D.Teams | Where-Object { (Num $_.OwnerCount) -eq 0 })
            if ($x.Count -eq 0) { Res 'Pass' 'Every team has an owner.' 0 } else { Res 'Fail' "$($x.Count) of $(@($D.Teams).Count) teams have no owner." $x.Count }
        } },
    @{ Id = 'CO-02'; Pillar = 'Collaboration'; Title = 'Teams with a single owner'; Severity = 'Low'; Effort = 'S'; Phase = 2; Value = 'Governance'
        Rec = 'Add a second owner to single-owner teams to avoid orphaned teams when someone leaves.'
        Test = {
            if ($null -eq $D.Teams -or @($D.Teams).Count -eq 0) { return Skip }
            $x = @($D.Teams | Where-Object { (Num $_.OwnerCount) -eq 1 })
            $p = Pct $x.Count @($D.Teams).Count
            if ($p -le 25) { Res 'Pass' "$($x.Count) teams ($p%) have a single owner." $x.Count } else { Res 'Warn' "$($x.Count) teams ($p%) have a single owner." $x.Count }
        } },
    @{ Id = 'CO-03'; Pillar = 'Collaboration'; Title = 'Teams with private or shared channels'; Severity = 'Medium'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Private and shared channels use separate sites and need extra handling in Teams migration tools - test them in the pilot.'
        Test = {
            if ($null -eq $D.Teams) { return Skip }
            $x = @($D.Teams | Where-Object { (Num $_.PrivateChannels) -gt 0 -or (Num $_.SharedChannels) -gt 0 })
            Res 'Info' "$($x.Count) teams have private or shared channels." $x.Count
        } },
    @{ Id = 'CO-04'; Pillar = 'Collaboration'; Title = 'Dynamic membership groups'; Severity = 'Low'; Effort = 'S'; Phase = 3; Value = 'Migration'
        Rec = 'Re-create dynamic rules in the target after user attributes are populated, then validate membership before using them for licensing or access.'
        Test = {
            if ($null -eq $D.Groups) { return Skip }
            $x = @($D.Groups | Where-Object { IsTrue $_.Dynamic })
            Res 'Info' "$($x.Count) dynamic groups." $x.Count
        } },

    # ----------------------------------------------------------------- Governance & Policy
    @{ Id = 'GV-01'; Pillar = 'Governance & Policy'; Title = 'App registration secrets and certificates expiring'; Severity = 'High'; Effort = 'S'; Phase = 1; Value = 'Risk'
        Rec = 'Rotate expired/expiring credentials now, move to certificates or managed identities, and set an owner and expiry alert for every app registration.'
        Test = {
            if ($null -eq $D.AppRegs) { return Skip 'Policies section was not part of this audit.' }
            $now = Get-Date; $exp = 0; $soon = 0
            foreach ($a in @($D.AppRegs)) {
                $d = [datetime]::MinValue
                if ($a.NextExpiry -ne '' -and [datetime]::TryParse($a.NextExpiry, [ref]$d)) { if ($d -lt $now) { $exp++ } elseif ($d -lt $now.AddDays(30)) { $soon++ } }
            }
            if ($exp -gt 0) { Res 'Fail' "$exp app registrations have an expired credential and $soon more expire within 30 days." ($exp + $soon) }
            elseif ($soon -gt 0) { Res 'Warn' "$soon app registrations have a credential expiring within 30 days." $soon }
            else { Res 'Pass' 'No expired or imminently expiring app credentials.' 0 }
        } },
    @{ Id = 'GV-02'; Pillar = 'Governance & Policy'; Title = 'Unverified domains in the tenant'; Severity = 'Low'; Effort = 'S'; Phase = 2; Value = 'Governance'
        Rec = 'Verify or remove unverified domains; they block domain moves and can indicate abandoned onboarding.'
        Test = {
            if ($null -eq $D.Domains) { return Skip 'Policies section was not part of this audit.' }
            $x = @($D.Domains | Where-Object { $_.IsVerified -eq 'False' })
            if ($x.Count -eq 0) { Res 'Pass' 'All domains are verified.' 0 } else { Res 'Warn' "$($x.Count) domains are not verified." $x.Count }
        } },
    @{ Id = 'GV-03'; Pillar = 'Governance & Policy'; Title = 'Federated domains'; Severity = 'Medium'; Effort = 'M'; Phase = 3; Value = 'Migration'
        Rec = 'Federation must be converted (managed authentication/PHS/PTA) or reconfigured when a domain moves between tenants - include in cut-over planning.'
        Test = {
            if ($null -eq $D.Domains) { return Skip 'Policies section was not part of this audit.' }
            $x = @($D.Domains | Where-Object { $_.AuthenticationType -eq 'Federated' })
            Res 'Info' "$($x.Count) federated domain(s)." $x.Count
        } },
    @{ Id = 'GV-04'; Pillar = 'Governance & Policy'; Title = 'Intune policies and managed devices'; Severity = 'Medium'; Effort = 'L'; Phase = 3; Value = 'Migration'
        Rec = 'Devices must be unenrolled/re-enrolled (or re-registered in Autopilot) in the target tenant; export and recreate compliance and configuration profiles first.'
        Test = {
            if ($null -eq $D.IntuneComp -and $null -eq $D.IntuneConf -and $null -eq $D.Devices) { return Skip 'Intune data not collected (no licence or Policies section not run).' }
            $p = @($D.IntuneComp).Count + @($D.IntuneConf).Count
            Res 'Info' "$p Intune compliance/configuration policies and $(@($D.Devices).Count) managed devices in scope." $p
        } },
    @{ Id = 'GV-05'; Pillar = 'Governance & Policy'; Title = 'Audit data gaps (sections that failed or returned nothing)'; Severity = 'Low'; Effort = 'S'; Phase = 2; Value = 'Governance'
        Rec = 'Resolve missing roles, licenses or report data and re-run the audit so the assessment is complete (see Appendix).'
        Test = {
            $e = @($D.Errors)
            if ($e.Count -eq 0) { Res 'Pass' 'No audit sections reported errors.' 0 } else { Res 'Warn' "$($e.Count) audit section(s) reported errors: results in those areas may be incomplete." $e.Count }
        } }
)
