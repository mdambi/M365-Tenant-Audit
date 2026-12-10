# Exchange Online
# Dot-sourced by Invoke-M365TenantAudit.ps1 - not meant to be run on its own.
# ------------------------------------------------------------------------- EXCHANGE
if ($Modules -contains 'Exchange') {
    Invoke-Section 'Exchange Online' {
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        $connected.Exo = $true

        $mbxUsage = @{}
        if ($Modules -contains 'Exchange') {
            foreach ($r in (Try-Get { Get-UsageReport 'Get-MgReportMailboxUsageDetail' 'mailbox-usage' })) {
                $k = Get-Col $r 'User Principal Name'
                if ($k) { $mbxUsage[$k.ToLower()] = $r }
            }
        }

        $exoProps = 'RecipientTypeDetails', 'ArchiveStatus', 'AutoExpandingArchiveEnabled', 'LitigationHoldEnabled', 'LitigationHoldDuration',
            'ForwardingSmtpAddress', 'ForwardingAddress', 'DeliverToMailboxAndForward', 'RetentionPolicy', 'GrantSendOnBehalfTo',
            'HiddenFromAddressListsEnabled', 'InPlaceHolds', 'AuditEnabled', 'WhenCreated', 'IsDirSynced', 'ProhibitSendQuota',
            'RetainDeletedItemsFor', 'SingleItemRecoveryEnabled', 'EmailAddresses', 'ExternalDirectoryObjectId'
        $mbx = @(Get-EXOMailbox -ResultSize Unlimited -Properties $exoProps | Where-Object { Test-InScope $_.PrimarySmtpAddress })
        Write-Host "    $($mbx.Count) mailboxes in scope"

        $i = 0
        $rows = foreach ($m in $mbx) {
            $i++; if ($i % 100 -eq 0) { Write-Host "    mailbox detail $i/$($mbx.Count)" }
            $u = $mbxUsage[$m.UserPrincipalName.ToLower()]
            $archBytes = $null
            if ($m.ArchiveStatus -eq 'Active') {
                $st = Try-Get { Get-EXOMailboxStatistics -Identity $m.ExternalDirectoryObjectId -Archive }
                if ($st) { $archBytes = ConvertTo-Bytes "$($st.TotalItemSize)" }
            }
            [pscustomobject]@{
                PrimarySmtp = $m.PrimarySmtpAddress; UserPrincipalName = $m.UserPrincipalName; DisplayName = $m.DisplayName
                Type = $m.RecipientTypeDetails; Created = $m.WhenCreated; DirSynced = $m.IsDirSynced
                PrimaryGB = if ($u) { ToGB (Get-Col $u 'Storage Used (Byte)') } else { $null }
                ItemCount = if ($u) { Get-Col $u 'Item Count' } else { $null }
                DeletedItemsGB = if ($u) { ToGB (Get-Col $u 'Deleted Item Size (Byte)') } else { $null }
                LastActivity = if ($u) { Get-Col $u 'Last Activity Date' } else { $null }
                ArchiveEnabled = ($m.ArchiveStatus -eq 'Active'); AutoExpandingArchive = $m.AutoExpandingArchiveEnabled
                ArchiveGB = if ($archBytes) { [math]::Round($archBytes / 1GB, 2) } else { $null }
                SendQuota = "$($m.ProhibitSendQuota)"
                LitigationHold = $m.LitigationHoldEnabled; LitigationHoldDuration = $m.LitigationHoldDuration
                InPlaceHolds = (@($m.InPlaceHolds) -join ';')
                RetentionPolicy = $m.RetentionPolicy; AuditEnabled = $m.AuditEnabled
                ForwardingSmtp = $m.ForwardingSmtpAddress; ForwardingAddress = $m.ForwardingAddress; KeepCopy = $m.DeliverToMailboxAndForward
                HiddenFromGAL = $m.HiddenFromAddressListsEnabled
                SendOnBehalf = (@($m.GrantSendOnBehalfTo) -join ';')
                Aliases = ((@($m.EmailAddresses) | Where-Object { $_ -cmatch '^smtp:' }) -replace '^smtp:', '' ) -join ';'
            }
        }
        Export-Csv2 '10-exchange-mailboxes' $rows

        # permissions: non-user mailboxes always, user mailboxes with -IncludeMailboxPermissions
        $targets = if ($IncludeMailboxPermissions) { $mbx } else { @($mbx | Where-Object { $_.RecipientTypeDetails -ne 'UserMailbox' }) }
        $perm = New-Object System.Collections.Generic.List[object]
        $i = 0
        foreach ($m in $targets) {
            $i++; if ($i % 50 -eq 0) { Write-Host "    permissions $i/$($targets.Count)" }
            Try-Get {
                Get-EXOMailboxPermission -Identity $m.ExternalDirectoryObjectId -ResultSize Unlimited |
                    Where-Object { $_.User -ne 'NT AUTHORITY\SELF' -and -not $_.IsInherited -and -not $_.Deny } |
                    ForEach-Object { $perm.Add([pscustomobject]@{ Mailbox = $m.PrimarySmtpAddress; Type = $m.RecipientTypeDetails; Permission = 'FullAccess'; Grantee = $_.User; Rights = ($_.AccessRights -join ';') }) }
            } | Out-Null
            Try-Get {
                Get-EXORecipientPermission -Identity $m.ExternalDirectoryObjectId -ResultSize Unlimited |
                    Where-Object { $_.Trustee -ne 'NT AUTHORITY\SELF' } |
                    ForEach-Object { $perm.Add([pscustomobject]@{ Mailbox = $m.PrimarySmtpAddress; Type = $m.RecipientTypeDetails; Permission = 'SendAs'; Grantee = $_.Trustee; Rights = ($_.AccessRights -join ';') }) }
            } | Out-Null
            foreach ($g in @($m.GrantSendOnBehalfTo)) { if ($g) { $perm.Add([pscustomobject]@{ Mailbox = $m.PrimarySmtpAddress; Type = $m.RecipientTypeDetails; Permission = 'SendOnBehalf'; Grantee = "$g"; Rights = '' }) } }
        }
        Export-Csv2 '11-exchange-mailbox-permissions' $perm

        # org-level Exchange config (not domain-splittable)
        Export-Both '12-exchange-accepted-domains' (Try-Get { Get-AcceptedDomain })
        Export-Both '12-exchange-transport-rules' (Try-Get { Get-TransportRule -ResultSize Unlimited })
        Export-Both '12-exchange-inbound-connectors' (Try-Get { Get-InboundConnector })
        Export-Both '12-exchange-outbound-connectors' (Try-Get { Get-OutboundConnector })
        Export-Both '12-exchange-org-relationships' (Try-Get { Get-OrganizationRelationship })
        Export-Both '12-exchange-sharing-policies' (Try-Get { Get-SharingPolicy })
        Export-Both '12-exchange-retention-policies' (Try-Get { Get-RetentionPolicy })
        Export-Both '12-exchange-retention-tags' (Try-Get { Get-RetentionPolicyTag })
        Export-Both '12-exchange-owa-policies' (Try-Get { Get-OwaMailboxPolicy })
        Export-Both '12-exchange-mobile-policies' (Try-Get { Get-MobileDeviceMailboxPolicy })
        Export-Both '12-exchange-dkim' (Try-Get { Get-DkimSigningConfig })
        Export-Both '12-exchange-antispam-policies' (Try-Get { Get-HostedContentFilterPolicy })
        Export-Both '12-exchange-antimalware-policies' (Try-Get { Get-MalwareFilterPolicy })
        Export-Both '12-exchange-antiphish-policies' (Try-Get { Get-AntiPhishPolicy })
        Export-Both '12-exchange-safelinks-policies' (Try-Get { Get-SafeLinksPolicy })
        Export-Both '12-exchange-safeattachment-policies' (Try-Get { Get-SafeAttachmentPolicy })
        Export-Both '12-exchange-org-config' (Try-Get { Get-OrganizationConfig })
        Export-Both '12-exchange-hybrid-config' (Try-Get { Get-HybridConfiguration })

        $dl = Try-Get { Get-DistributionGroup -ResultSize Unlimited | Where-Object { Test-InScope $_.PrimarySmtpAddress } |
                Select-Object DisplayName, PrimarySmtpAddress, RecipientTypeDetails, GroupType, MemberJoinRestriction, RequireSenderAuthenticationEnabled, HiddenFromAddressListsEnabled, @{n = 'ManagedBy'; e = { $_.ManagedBy -join ';' } } }
        Export-Csv2 '13-exchange-distribution-groups' $dl
        $ddl = Try-Get { Get-DynamicDistributionGroup -ResultSize Unlimited | Where-Object { Test-InScope $_.PrimarySmtpAddress } |
                Select-Object DisplayName, PrimarySmtpAddress, RecipientFilter, RecipientContainer }
        Export-Csv2 '13-exchange-dynamic-dls' $ddl
        $ct = Try-Get { Get-MailContact -ResultSize Unlimited | Where-Object { Test-InScope $_.PrimarySmtpAddress } |
                Select-Object DisplayName, PrimarySmtpAddress, ExternalEmailAddress, HiddenFromAddressListsEnabled }
        Export-Csv2 '13-exchange-mail-contacts' $ct

        # findings
        $r = @($rows)
        Add-Finding 'Exchange' 'High' 'Mailboxes over 50 GB (primary)' @($r | Where-Object { $_.PrimaryGB -gt 50 }).Count 'May need large-mailbox handling or staged migration.'
        Add-Finding 'Exchange' 'Medium' 'Mailboxes with an online archive' @($r | Where-Object { $_.ArchiveEnabled }).Count 'Confirm archive migration support in your tooling; check archive sizes.'
        Add-Finding 'Exchange' 'High' 'Mailboxes on litigation/in-place hold' @($r | Where-Object { $_.LitigationHold -or $_.InPlaceHolds }).Count 'Holds do not migrate; re-apply in target and preserve compliance.'
        Add-Finding 'Exchange' 'High' 'Mailboxes with external forwarding configured' @($r | Where-Object { $_.ForwardingSmtp -or $_.ForwardingAddress }).Count 'Review for security and replicate intentionally.'
        Add-Finding 'Exchange' 'Medium' 'Shared / room / equipment mailboxes' @($r | Where-Object { $_.Type -ne 'UserMailbox' }).Count 'Recreate and re-grant permissions in target.'
        Add-Finding 'Exchange' 'Medium' 'Mailboxes with a custom retention policy (non-default)' @($r | Where-Object { $_.RetentionPolicy -and $_.RetentionPolicy -ne 'Default MRM Policy' }).Count 'Recreate custom retention tags/policies in target.'
        Add-Finding 'Exchange' 'Low' 'Mailboxes hidden from the address list' @($r | Where-Object { $_.HiddenFromGAL }).Count 'Re-apply hidden flag after migration.'
        Add-Finding 'Exchange' 'Info' 'Total primary mailbox data (GB)' ([math]::Round((@($r | Measure-Object PrimaryGB -Sum).Sum), 0)) 'Capacity planning for migration bandwidth/time.'
    }
}
