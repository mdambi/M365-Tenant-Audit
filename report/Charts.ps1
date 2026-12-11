# Formatting, SVG/CSS chart and table helpers. Dot-sourced by New-M365AuditReport.ps1.

function Enc($s) { [System.Net.WebUtility]::HtmlEncode("$s") }

function Num($x) {
    $d = 0.0
    if ([double]::TryParse("$x", [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return $d }
    if ([double]::TryParse("$x", [ref]$d)) { return $d }
    return 0.0
}
function SumP($rows, [string]$prop) { $t = 0.0; foreach ($r in @($rows)) { $t += (Num $r.$prop) }; $t }
function N($x, [int]$d = 0) { ([double]$x).ToString("N$d", [System.Globalization.CultureInfo]::InvariantCulture) }
function Money($x) { "$Currency " + (N $x 0) }
function Inv($x) { ([double]$x).ToString([System.Globalization.CultureInfo]::InvariantCulture) }

function Get-ScoreColor([double]$s) { if ($s -ge 80) { '#16a34a' } elseif ($s -ge 60) { '#d97706' } else { '#dc2626' } }
function Get-Rating([double]$s) { if ($s -ge 80) { 'Good' } elseif ($s -ge 60) { 'Needs improvement' } else { 'At risk' } }

function New-Donut([int]$Score, [string]$Color) {
    $c = 339.292
    $dash = Inv ([math]::Round($c * $Score / 100, 1))
    $cs = Inv $c
    "<svg viewBox='0 0 140 140' width='170' height='170' role='img' aria-label='Score $Score of 100'><circle cx='70' cy='70' r='54' fill='none' stroke='#e5e7eb' stroke-width='14'/><circle cx='70' cy='70' r='54' fill='none' stroke='$Color' stroke-width='14' stroke-linecap='round' stroke-dasharray='$dash $cs' transform='rotate(-90 70 70)'/><text x='70' y='70' text-anchor='middle' font-size='32' font-weight='700' fill='#111827'>$Score</text><text x='70' y='90' text-anchor='middle' font-size='11' fill='#6b7280'>out of 100</text></svg>"
}

function New-Bar([double]$Value, [double]$Max, [string]$Label, [string]$Right, [string]$Color = '#2563eb') {
    $pct = 0.0
    if ($Max -gt 0) { $pct = [math]::Min(100, [math]::Round(100 * $Value / $Max, 1)) }
    $w = Inv $pct
    "<div class='barrow'><div class='barlabel'>$(Enc $Label)</div><div class='bartrack'><div class='barfill' style='width:$w%;background:$Color'></div></div><div class='barval'>$(Enc $Right)</div></div>"
}

function Pill([string]$s) {
    $cls = switch ($s) { 'Pass' { 'ok' } 'Warn' { 'warn' } 'Fail' { 'bad' } 'Info' { 'info' } 'High' { 'bad' } 'Medium' { 'warn' } 'Low' { 'info' } default { 'na' } }
    $label = if ($s -eq 'NA') { 'No data' } else { $s }
    "<span class='pill $cls'>$(Enc $label)</span>"
}

function Tile([string]$Label, [string]$Value, [string]$Sub = '') {
    "<div class='tile'><div class='tv'>$(Enc $Value)</div><div class='tl'>$(Enc $Label)</div><div class='ts'>$(Enc $Sub)</div></div>"
}

# Renders objects as a table. Properties ending in 'Html' are emitted raw (pre-built, trusted markup); everything else is encoded.
function Tbl($rows) {
    $rows = @($rows | Where-Object { $null -ne $_ })
    if ($rows.Count -eq 0) { return "<p class='muted'>No data.</p>" }
    $props = @($rows[0].PSObject.Properties.Name)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("<div class='tw'><table><thead><tr>")
    foreach ($p in $props) { [void]$sb.Append("<th>$(Enc ($p -replace 'Html$',''))</th>") }
    [void]$sb.Append('</tr></thead><tbody>')
    foreach ($r in $rows) {
        [void]$sb.Append('<tr>')
        foreach ($p in $props) {
            $v = $r.$p
            if ($p -match 'Html$') { [void]$sb.Append("<td>$v</td>") } else { [void]$sb.Append("<td>$(Enc $v)</td>") }
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</tbody></table></div>')
    $sb.ToString()
}
