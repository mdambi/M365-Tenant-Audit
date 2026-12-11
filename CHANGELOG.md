# Changelog

## [0.2.0]
- New `New-M365AuditReport.ps1`: scored assessment report (dashboard, findings, roadmap, business case, T2T migration readiness and wave plan) built from the audit output
- `tools/New-SampleAuditData.ps1` to preview the report without a tenant
- Audit: sign-in fixes (`-DisableWAM`, `-UseDeviceCode`), usage-report REST fallback, null-handling fixes, Intune query fix

## [0.1.0] - 2026-12-10
- Initial release: whole-tenant audit with optional `-Domain` filter
- Sections: Licensing, Users, Exchange, OneDrive, SharePoint, Teams, Groups, Policies
- Outputs CSV + JSON per dataset and `Audit-Summary.html` with prioritised findings
