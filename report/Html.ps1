# Builds the self-contained HTML report. Reads script-level variables set by New-M365AuditReport.ps1.

$script:Css = @'
*{box-sizing:border-box}body{font-family:Segoe UI,Roboto,Arial,sans-serif;color:#1f2937;margin:0;background:#f3f4f6;line-height:1.45}
.wrap{max-width:1100px;margin:0 auto;padding:0 24px 48px}
.cover{background:linear-gradient(135deg,#0b3d91,#0078d4);color:#fff;padding:48px 24px 36px;margin-bottom:24px}
.cover .in{max-width:1100px;margin:0 auto}.cover .brand{letter-spacing:.2em;text-transform:uppercase;font-size:12px;opacity:.8}
.cover h1{margin:8px 0 4px;font-size:34px}.cover h2{margin:0 0 16px;font-weight:400;font-size:22px}.cover p{margin:2px 0;opacity:.9;font-size:14px}
nav{position:sticky;top:0;background:#fff;border-bottom:1px solid #e5e7eb;z-index:5}nav .in{max-width:1100px;margin:0 auto;padding:8px 24px;display:flex;gap:16px;flex-wrap:wrap;font-size:13px}
nav a{color:#0b3d91;text-decoration:none}nav a:hover{text-decoration:underline}
section{background:#fff;border-radius:10px;padding:24px;margin:20px 0;box-shadow:0 1px 3px rgba(0,0,0,.08)}
h3{margin:0 0 4px;font-size:22px;color:#0b3d91}h4{margin:22px 0 8px;font-size:15px;color:#111827}.sub{color:#6b7280;margin:0 0 16px;font-size:13px}
.grid{display:grid;gap:16px}.g2{grid-template-columns:1fr 1fr}.g3{grid-template-columns:repeat(3,1fr)}.g4{grid-template-columns:repeat(4,1fr)}
.score{display:flex;align-items:center;gap:24px;flex-wrap:wrap}.rating{font-size:20px;font-weight:700}
.tile{border:1px solid #e5e7eb;border-radius:8px;padding:12px 14px;background:#f9fafb}.tv{font-size:24px;font-weight:700;color:#0b3d91}.tl{font-size:12px;color:#374151;text-transform:uppercase;letter-spacing:.04em}.ts{font-size:12px;color:#6b7280}
.barrow{display:grid;grid-template-columns:200px 1fr 130px;gap:10px;align-items:center;margin:6px 0;font-size:13px}.bartrack{background:#e5e7eb;border-radius:6px;height:12px;overflow:hidden}.barfill{height:100%}.barval{text-align:right;color:#374151}
.pill{display:inline-block;padding:1px 9px;border-radius:999px;font-size:12px;font-weight:600}.ok{background:#dcfce7;color:#166534}.warn{background:#fef3c7;color:#92400e}.bad{background:#fee2e2;color:#991b1b}.info{background:#dbeafe;color:#1e40af}.na{background:#e5e7eb;color:#4b5563}
.tw{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:13px;margin:8px 0}th{background:#0b3d91;color:#fff;text-align:left;padding:6px 8px;white-space:nowrap}td{border-bottom:1px solid #e5e7eb;padding:6px 8px;vertical-align:top}tr:nth-child(even) td{background:#fafafa}
.muted{color:#6b7280}.callout{border-left:4px solid #0078d4;background:#eff6ff;padding:10px 14px;border-radius:4px;margin:12px 0;font-size:14px}.callout.warnbox{border-color:#d97706;background:#fffbeb}
ul.tight{margin:6px 0 6px 18px;padding:0}ul.tight li{margin:3px 0}
.phase{border:1px solid #e5e7eb;border-radius:8px;margin:12px 0;overflow:hidden}.phase .ph{padding:8px 14px;color:#fff;font-weight:600}.p1 .ph{background:#dc2626}.p2 .ph{background:#d97706}.p3 .ph{background:#2563eb}.p4 .ph{background:#475569}.phase .pb{padding:4px 12px}
.foot{color:#6b7280;font-size:12px;text-align:center;margin-top:24px}
@media(max-width:800px){.g2,.g3,.g4{grid-template-columns:1fr}.barrow{grid-template-columns:120px 1fr 90px}}
@media print{body{background:#fff}nav{display:none}section{box-shadow:none;border:1px solid #e5e7eb;page-break-inside:avoid}.cover{-webkit-print-color-adjust:exact;print-color-adjust:exact}.pill,.barfill,th,.ph{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
'@

function New-ReportHtml {
    $sb = New-Object System.Text.StringBuilder
    function W([string]$t) { [void]$sb.AppendLine($t) }

    $title = switch ($Scenario) { 'T2T-Migration' { 'Tenant Assessment & Migration Readiness' } 'Security' { 'Security & Governance Assessment' } default { 'Microsoft 365 Tenant Assessment' } }
    $scoreInt = [int]$Overall
    $col = Get-ScoreColor $Overall
    $fails = @($Results | Where-Object { $_.Status -eq 'Fail' })
    $warns = @($Results | Where-Object { $_.Status -eq 'Warn' })
    $passes = @($Results | Where-Object { $_.Status -eq 'Pass' })
    $infos = @($Results | Where-Object { $_.Status -eq 'Info' })
    $nas = @($Results | Where-Object { $_.Status -eq 'NA' })

    W "<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>$(Enc $title) - $(Enc $CustomerName)</title><style>$script:Css</style></head><body>"
    W "<header class='cover'><div class='in'><div class='brand'>Microsoft 365 | Assessment report</div><h1>$(Enc $title)</h1><h2>$(Enc $CustomerName)</h2>"
    W "<p>Tenant: $(Enc $TenantDomain) &nbsp;|&nbsp; Scope: $(Enc $ScopeText) &nbsp;|&nbsp; Data collected: $(Enc $AuditDate)</p><p>Report generated $($Today.ToString('d MMM yyyy'))$(if ($PreparedBy) { ' &nbsp;|&nbsp; Prepared by ' + (Enc $PreparedBy) })</p></div></header>"
    $navItems = @('summary:Executive summary', 'dashboard:Dashboard', 'findings:Findings', 'roadmap:Roadmap', 'business:Business case')
    if ($Scenario -eq 'T2T-Migration') { $navItems = @('summary:Executive summary', 'dashboard:Dashboard', 'findings:Findings', 'migration:Migration readiness', 'roadmap:Roadmap', 'business:Business case') }
    $navItems += 'appendix:Appendix'
    W "<nav><div class='in'>$(($navItems | ForEach-Object { $p = $_ -split ':', 2; "<a href='#$($p[0])'>$(Enc $p[1])</a>" }) -join '')</div></nav><div class='wrap'>"

    # ------------------------------------------------------------- Executive summary
    W "<section id='summary'><h3>Executive summary</h3><p class='sub'>Scope: $(Enc $ScopeText). Based on a read-only audit collected on $(Enc $AuditDate).</p>"
    W "<div class='score'><div>$(New-Donut $scoreInt $col)</div><div><div class='rating' style='color:$col'>$(Enc (Get-Rating $Overall))</div><div class='muted'>Overall posture score across $(@($PillarScores).Count) areas</div>"
    W "<p>$(Pill 'Fail') $($fails.Count) &nbsp; $(Pill 'Warn') $($warns.Count) &nbsp; $(Pill 'Pass') $($passes.Count) &nbsp; $(Pill 'Info') $($infos.Count) &nbsp; $(Pill 'NA') $($nas.Count)</p></div></div>"
    W "<h4>Key messages</h4><ul class='tight'>"
    W "<li>The tenant has <b>$(N $K.Users)</b> users in scope ($(N $K.Licensed) licensed), <b>$(N $K.Mailboxes)</b> mailboxes, <b>$(N $K.Teams)</b> teams and about <b>$(N ($K.TotalGB / 1024) 1) TB</b> of collaboration data.</li>"
    if ($fails.Count -gt 0) {
        $top = @($fails | Sort-Object { - (Get-Weight $_.Severity) }, Id | Select-Object -First 3)
        W "<li><b>$($fails.Count) high-priority gap(s)</b> need action, led by: $(($top | ForEach-Object { Enc $_.Title }) -join '; ').</li>"
    } else { W "<li>No failed checks - remaining items are improvements and migration planning inputs.</li>" }
    if ($Savings.AnnualTotal -gt 0) { W "<li>Indicative license savings of <b>$(Money $Savings.AnnualTotal) per year</b> were identified (disabled and inactive accounts, unused seats).</li>" }
    W "<li>Migration complexity is rated <b>$(Enc $Mig.Complexity)</b> ($(Enc $Mig.ComplexityWhy)).</li>"
    if ($Remediation.Hours -gt 0) { W "<li>Closing the open findings is estimated at <b>$(N $Remediation.Hours) engineering hours</b> (about $(Money $Remediation.Cost)) over three phases.</li>" }
    W "</ul></section>"

    # ------------------------------------------------------------- Dashboard
    W "<section id='dashboard'><h3>Dashboard</h3><p class='sub'>Posture and inventory at a glance.</p>"
    W "<div class='grid g4'>$(Tile 'Users' (N $K.Users) "$(N $K.Enabled) enabled")$(Tile 'Licensed users' (N $K.Licensed) "$(N $K.Synced) synced from AD")$(Tile 'Mailboxes' (N $K.Mailboxes) "$(N $K.MbxGB 0) GB primary")$(Tile 'Teams' (N $K.Teams) "$(N $K.Groups) groups")</div>"
    W "<div class='grid g4' style='margin-top:12px'>$(Tile 'OneDrive data' "$(N $K.ODGB 0) GB" "$(N $K.ODCount) accounts")$(Tile 'SharePoint data' "$(N $K.SiteGB 0) GB" "$(N $K.Sites) sites")$(Tile 'Conditional Access' (N $K.CA) 'policies enabled or report-only')$(Tile 'Global admins' (N $K.GA) 'recommended 2-5')</div>"
    W "<h4>Score by area</h4>"
    foreach ($p in $PillarScores) {
        if ($null -eq $p.Score) { W (New-Bar 0 100 $p.Pillar 'not scored' '#9ca3af') } else { W (New-Bar $p.Score 100 $p.Pillar "$($p.Score) / 100" (Get-ScoreColor $p.Score)) }
    }
    W "<div class='grid g2'><div><h4>Licenses consumed vs purchased</h4>"
    $skuRows = @($D.Skus | Where-Object { (Num $_.Purchased) -gt 0 -and (Num $_.Purchased) -lt 10000 } | Sort-Object { - (Num $_.Purchased) } | Select-Object -First 8)
    if ($skuRows.Count -eq 0) { W "<p class='muted'>No license data.</p>" }
    foreach ($s in $skuRows) {
        $nm = if ($s.FriendlyName) { $s.FriendlyName } else { $s.SkuPartNumber }
        W (New-Bar (Num $s.ConsumedTenantWide) (Num $s.Purchased) $nm "$(N (Num $s.ConsumedTenantWide)) / $(N (Num $s.Purchased))" '#0078d4')
    }
    W "</div><div><h4>Data volume (GB)</h4>"
    $vol = @(@('Mailboxes (primary)', $K.MbxGB), @('Mailbox archives', $K.ArchGB), @('OneDrive', $K.ODGB), @('SharePoint', $K.SiteGB))
    $mx = ($vol | ForEach-Object { $_[1] } | Measure-Object -Maximum).Maximum
    foreach ($v in $vol) { W (New-Bar $v[1] $mx $v[0] (N $v[1] 0) '#7c3aed') }
    W "<h4>User composition</h4>"
    W (New-Bar $K.Enabled $K.Users 'Enabled' (N $K.Enabled) '#16a34a')
    W (New-Bar ($K.Users - $K.Enabled) $K.Users 'Disabled' (N ($K.Users - $K.Enabled)) '#dc2626')
    W (New-Bar $K.Licensed $K.Users 'Licensed' (N $K.Licensed) '#0078d4')
    W (New-Bar $K.Synced $K.Users 'Synced from AD' (N $K.Synced) '#475569')
    W "</div></div></section>"

    # ------------------------------------------------------------- Findings
    W "<section id='findings'><h3>Findings and recommendations</h3><p class='sub'>Pass = meets recommended practice, Warn = improve, Fail = act now, Info = migration/planning input, No data = not collected.</p>"
    foreach ($pl in $Pillars) {
        $rows = @($Results | Where-Object { $_.Pillar -eq $pl })
        if ($rows.Count -eq 0) { continue }
        $ps = $PillarScores | Where-Object { $_.Pillar -eq $pl }
        $scoreTxt = if ($null -ne $ps.Score) { " - score $($ps.Score)/100" } else { '' }
        W "<h4>$(Enc $pl)$scoreTxt</h4>"
        $t = $rows | ForEach-Object {
            [pscustomobject]@{
                Id = $_.Id; StatusHtml = (Pill $_.Status); Check = $_.Title; Finding = $_.Detail
                Recommendation = $(if ($_.Status -in 'Pass', 'NA') { '' } else { $_.Recommendation })
                Effort = $_.Effort; Phase = $_.Phase
            }
        }
        W (Tbl $t)
    }
    W "</section>"

    # ------------------------------------------------------------- Migration readiness
    if ($Scenario -eq 'T2T-Migration') {
        W "<section id='migration'><h3>Migration readiness</h3><p class='sub'>Sizing, complexity flags and a suggested wave plan for a tenant-to-tenant move$(if ($TargetTenant) { ' to ' + (Enc $TargetTenant) }).</p>"
        W "<div class='grid g4'>$(Tile 'Complexity' $Mig.Complexity $Mig.ComplexityWhy)$(Tile 'Estimated effort' "$(N $Mig.Hours) h" "$(N $Mig.HoursLow) - $(N $Mig.HoursHigh) h range")$(Tile 'Estimated duration' "$($Mig.Weeks) weeks" 'prep to final wave')$(Tile 'Waves' "$($Mig.WaveCount)" "pilot + $($Mig.WaveCount - 1) waves of up to $WaveSize")</div>"
        W "<h4>Complexity flags</h4>"
        W (Tbl ($Mig.Flags | ForEach-Object { [pscustomobject]@{ Flag = $_.Flag; Count = $_.Count; 'Why it matters' = $_.Why } }))
        W "<h4>Largest mailboxes</h4>"
        W (Tbl (@($D.Mbx) | Sort-Object { - (Num $_.PrimaryGB) } | Select-Object -First 10 | ForEach-Object { [pscustomobject]@{ Mailbox = $_.PrimarySmtp; Type = $_.Type; 'Primary GB' = (N (Num $_.PrimaryGB) 1); 'Archive GB' = (N (Num $_.ArchiveGB) 1); Hold = $(if ((IsTrue $_.LitigationHold) -or $_.InPlaceHolds -ne '') { 'Yes' } else { '' }) } }))
        W "<h4>Largest OneDrive accounts</h4>"
        W (Tbl (@($D.OD) | Sort-Object { - (Num $_.UsedGB) } | Select-Object -First 10 | ForEach-Object { [pscustomobject]@{ Owner = $_.Owner; 'Used GB' = (N (Num $_.UsedGB) 1); Files = (N (Num $_.Files)); 'Last activity' = $_.LastActivity } }))
        W "<h4>Largest SharePoint sites</h4>"
        W (Tbl (@($D.Sites) | Where-Object { $_.Template -notmatch 'SPSPERS' } | Sort-Object { - (Num $_.UsedGB) } | Select-Object -First 10 | ForEach-Object { [pscustomobject]@{ Site = $_.SiteUrl; Owner = $_.Owner; 'Used GB' = (N (Num $_.UsedGB) 1); Files = (N (Num $_.Files)); 'Last activity' = $_.LastActivity } }))
        W "<h4>Suggested wave plan</h4><p class='sub'>Pilot = smallest-footprint users; complex users (large mailbox, hold or archive) are moved last, once the process is proven. Per-user assignment is in <b>migration-waves.csv</b>.</p>"
        W (Tbl $Mig.WaveSummary)
        W "<h4>Migration track</h4>"
        W (Tbl $Mig.Track)
        W "</section>"
    }

    # ------------------------------------------------------------- Roadmap
    W "<section id='roadmap'><h3>Remediation roadmap</h3><p class='sub'>Open findings grouped by phase. Phase 1 removes the most risk for the least effort. A trackable version is in <b>remediation-plan.csv</b>.</p>"
    $phaseDef = @(@(1, 'p1', 'Phase 1 - Quick wins (0-30 days)'), @(2, 'p2', 'Phase 2 - Stabilise and optimise (30-90 days)'), @(3, 'p3', 'Phase 3 - Strategic and migration prerequisites (90-180 days)'))
    foreach ($pd in $phaseDef) {
        $items = @($Roadmap | Where-Object { $_.Phase -eq $pd[0] })
        $hrs = 0; foreach ($i in $items) { $hrs += $i.Hours }
        W "<div class='phase $($pd[1])'><div class='ph'>$(Enc $pd[2]) - $($items.Count) item(s), ~$(N $hrs) h</div><div class='pb'>"
        if ($items.Count -eq 0) { W "<p class='muted'>Nothing open in this phase.</p>" }
        else { W (Tbl ($items | ForEach-Object { [pscustomobject]@{ Id = $_.Id; Area = $_.Pillar; StatusHtml = (Pill $_.Status); Action = $_.Title; SeverityHtml = (Pill $_.Severity); Effort = $_.Effort; Benefit = $_.Value } })) }
        W "</div></div>"
    }
    W "</section>"

    # ------------------------------------------------------------- Business case
    W "<section id='business'><h3>Business case</h3><p class='sub'>Indicative figures in $(Enc $Currency). Prices are list-price estimates unless a price file was supplied - replace with your agreement pricing for a firm number.</p>"
    W "<div class='grid g3'>$(Tile 'Annual license savings' (Money $Savings.AnnualTotal) 'identified, indicative')$(Tile 'Remediation investment' (Money $Remediation.Cost) "$(N $Remediation.Hours) h at $(Money $EngineerRate)/h")$(Tile 'Payback' $Payback 'on savings alone')</div>"
    W "<h4>Cost savings</h4>"
    W (Tbl ($Savings.Rows | ForEach-Object { [pscustomobject]@{ Opportunity = $_.Name; Accounts = $_.Accounts; 'Monthly' = (Money $_.Monthly); 'Annual' = (Money $_.Annual); Basis = $_.Basis } }))
    if ($Savings.Unpriced -gt 0) { W "<p class='muted'>$($Savings.Unpriced) license assignment(s) have no price in the price table and are excluded - supply -PriceFile to include them.</p>" }
    W "<h4>Risk reduction (not monetised)</h4><ul class='tight'>"
    $riskItems = @($fails + $warns | Where-Object { $_.Value -eq 'Risk' })
    if ($riskItems.Count -eq 0) { W "<li>No open security-risk findings.</li>" }
    foreach ($r in $riskItems) { W "<li><b>$(Enc $r.Title)</b> - $(Enc $r.Detail)</li>" }
    W "</ul>"
    if ($Scenario -eq 'T2T-Migration') {
        W "<h4>Migration investment (estimate)</h4>"
        W (Tbl ($Mig.EffortRows | ForEach-Object { [pscustomobject]@{ Workstream = $_.Name; Driver = $_.Driver; Hours = (N $_.Hours 0) } }))
        W "<div class='callout'>Estimated total: <b>$(N $Mig.Hours) hours</b> (range $(N $Mig.HoursLow) - $(N $Mig.HoursHigh) h) = <b>$(Money $Mig.Cost)</b> labour at $(Money $EngineerRate)/h, plus any migration-tool licensing and customer project effort.</div>"
    }
    W "<h4>Summary</h4>"
    $sum = @(
        [pscustomobject]@{ Item = 'Annual recurring savings (licenses)'; Amount = (Money $Savings.AnnualTotal) },
        [pscustomobject]@{ Item = 'One-off remediation effort'; Amount = (Money $Remediation.Cost) }
    )
    if ($Scenario -eq 'T2T-Migration') { $sum += [pscustomobject]@{ Item = 'One-off migration effort (labour)'; Amount = (Money $Mig.Cost) } }
    W (Tbl $sum)
    W "<div class='callout warnbox'>Assumptions and limits: savings assume flagged licenses are reclaimed; inactive-user savings depend on manager validation; effort uses the rates and hours-per-item in the appendix. Security risk reduction is shown qualitatively rather than as a dollar value.</div></section>"

    # ------------------------------------------------------------- Appendix
    W "<section id='appendix'><h3>Appendix</h3><h4>Method</h4><p>Each check is scored Pass = 1, Warn = 0.5, Fail = 0 and weighted by severity (High 3, Medium 2, Low 1). Info and No-data checks are excluded from scores. Area score = weighted average; overall score = average of the scored areas. Rating: 80+ Good, 60-79 Needs improvement, below 60 At risk.</p>"
    W "<h4>Assumptions</h4>"
    W (Tbl ($Assumptions | ForEach-Object { [pscustomobject]@{ Assumption = $_.Name; Value = $_.Value } }))
    W "<h4>Data coverage</h4>"
    W (Tbl ($Coverage | ForEach-Object { [pscustomobject]@{ Dataset = $_.Name; Rows = $_.Rows } }))
    $errs = @($D.Errors)
    W "<h4>Audit errors and gaps</h4>"
    if ($errs.Count -eq 0) { W "<p class='muted'>None reported.</p>" } else { W (Tbl ($errs | ForEach-Object { [pscustomobject]@{ Section = $_.Section; Error = $_.Error } })) }
    W "<p class='foot'>Generated by New-M365AuditReport.ps1 from the audit folder $(Enc $AuditPath). Estimates are indicative and should be validated before commitment.</p></section></div></body></html>"
    $sb.ToString()
}
