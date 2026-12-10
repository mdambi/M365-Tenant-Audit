# M365 Tenant Audit

Read-only PowerShell audit of a Microsoft 365 tenant for assessments and **tenant-to-tenant (T2T) migration planning**. Scope the whole tenant, or filter to one or more domains for **shared tenants**.

## What it audits

| Area | Collected |
|---|---|
| Licensing | SKU inventory, per-user licenses (direct vs group-based), disabled service plans, license errors, licensed groups |
| Users | Sync state, last sign-in, MFA registration, aliases, usage location |
| Exchange | Mailbox + archive size, holds, forwarding, retention, shared mailbox permissions, transport rules, connectors, DKIM, anti-spam/phish/malware, Safe Links, DLs |
| OneDrive | Per-user size and activity, users with no OneDrive |
| SharePoint | Per-site size and activity, tenant sharing settings (optional SPO module detail) |
| Teams | Owners, members, private/shared channels, per-user activity (optional Teams policies + assignments) |
| Groups | Type, dynamic rules, licensing, sync state |
| Policies | Conditional Access (names resolved + full JSON), named locations, auth methods, cross-tenant access, admin roles, app registrations, Intune policies/devices |

Output: CSV + JSON per dataset and `Audit-Summary.html` with severity-ranked findings (large mailboxes, holds, forwarding, ownerless teams, users without MFA, etc.).

## Repo layout

```
Invoke-M365TenantAudit.ps1     entry point
parts/
  00-Helpers.ps1               shared helpers
  10-Licensing-Users.ps1
  20-Exchange.ps1
  30-OneDrive.ps1
  40-SharePoint.ps1
  50-Groups.ps1
  60-Teams.ps1
  70-Policies.ps1
```
Always run the entry point; the parts are dot-sourced and rely on its connections.

## Requirements

- PowerShell 7+ recommended (5.1 works)
- `Install-Module Microsoft.Graph, ExchangeOnlineManagement -Scope CurrentUser`
- Optional: `MicrosoftTeams` (`-IncludeTeamsPolicies`), `Microsoft.Online.SharePoint.PowerShell` (`-IncludeSPODetail`, Windows PowerShell 5.1)
- An admin account able to consent to read-only Graph scopes (Global Reader + Reports Reader covers most; Exchange needs View-Only roles)

## Usage

```powershell
# Whole tenant
.\Invoke-M365TenantAudit.ps1 -OutputPath C:\Audits -DisableReportConcealment

# Shared tenant: scope to specific domains
.\Invoke-M365TenantAudit.ps1 -Domain contoso.co.ke,contoso.com -DisableReportConcealment -IncludeMailboxPermissions

# Only some sections
.\Invoke-M365TenantAudit.ps1 -Modules Licensing,Users,Policies
```

| Parameter | Purpose |
|---|---|
| `-Domain` | Scope users, mailboxes, OneDrive, groups, teams, DLs to these domains |
| `-Modules` | `Licensing, Users, Exchange, OneDrive, SharePoint, Teams, Groups, Policies` |
| `-InactiveDays` | Inactivity threshold for licensed users (default 90) |
| `-IncludeGuests` | Include guest accounts |
| `-IncludeMailboxPermissions` | Full Access / Send As for all mailboxes (default: non-user mailboxes) |
| `-IncludeSPODetail` | Per-site sharing and lock state via SPO module |
| `-IncludeTeamsPolicies` | Teams policies and per-user assignments |
| `-DisableReportConcealment` | Temporarily show real UPNs in usage reports, restored afterwards |
| `-TenantId` | Target tenant for partner/GDAP access |

## Limitations

- Policies, transport rules, connectors and apps are tenant-wide and **not** filtered by domain.
- With `-Domain`, SharePoint sites match by owner only (see `InScopeByOwner`).
- Not covered: Purview labels/DLP, PIM-eligible roles, Power Platform contents.
- Usage report data is up to 180 days and can lag by about 48 hours.

## Security

The script only reads, except the optional report-concealment toggle, which it restores. **Output contains tenant data (UPNs, sizes, policies). Do not commit or share it**; `.gitignore` excludes it.

## License

MIT

## Troubleshooting

| Symptom | Fix |
|---|---|
| `Get-MgOrganization : One or more errors occurred` | Re-run with `-DisableWAM`, or `-UseDeviceCode`. Then update modules (below). |
| Sign-in window never appears | It may be behind other windows (WAM). Use `-UseDeviceCode`. |
| Mixed Graph module versions | `Uninstall-Module Microsoft.Graph* -AllVersions -Force` in a fresh session, then `Install-Module Microsoft.Graph -Scope CurrentUser -Force` |
| "Scopes not granted" warning | A Global Admin must approve the consent prompt; affected sections are skipped and logged to `audit-errors.csv` |
| Report data doesn't match users | Run with `-DisableReportConcealment` |
