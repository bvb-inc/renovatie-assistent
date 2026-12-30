# Tests the current Post of a version chain (TASK-61; EXP-03, EXP-10, EXP-14, EXP-18) in scripts\assistent.ps1 of the
# expertise plugin at seam S2: a made-up work folder. A newer Offerte links its Posten to the Posten of the older one; the
# Archivaris then sets the older Offerte Vervangen. Its Post and every charge on it must stay in the totals and the report.
# Every value here is made up; no dossier data. Expected amounts are worked out by hand in the comments.
# Windows PowerShell 5.1 compatible; ASCII only.
# sqlite3.exe: the pinned official tool, found through ASSISTENT_SQLITE3 (default: the test data tools folder).
param(
    [string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1'),
    [string]$Lees = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\scripts\lees.ps1')
)
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) {
    "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3 to the pinned sqlite3.exe (see plugins\assistent-expertise\sqlite3.json)"
    exit 1
}
Add-Type -Namespace TestVervangen -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestVervangen.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('vervangen-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
[void][IO.Directory]::CreateDirectory($w)

function Invoke-Ps([string]$file, [string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$file`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode }
}
function Invoke-Werkmap([string]$verb, [string[]]$rest = @()) { return Invoke-Ps $Script (@($verb, '-Werkmap', $w) + $rest) }
function Show([hashtable]$r) { $o = $r.out; if ($o.Length -gt 1500) { $o = $o.Substring(0, 1500) + '...' }; return "code=$($r.code) out=$o err=$($r.err)" }
$n = 0
function Save-Lezing([string]$json) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' @('-Bestand', $path)
}
function Get-Json([hashtable]$r) { return ($r.out | ConvertFrom-Json) }
function Get-RowId([string]$project, [string]$fp) {
    $wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $project))
    $d = @($wv.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0]
    if ($d.vordering) { return [string]@($d.vordering.regels)[0].id }
    return [string]@($d.posten)[0].id
}
function New-Offerte([string]$project, [string]$fp, [long]$cents) {
    [void](Invoke-Werkmap 'document' @('-Project', $project, '-Vingerafdruk', $fp))
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": $cents, `"btw_bp`": 600 } ] }"
}
function New-Vordering([string]$project, [string]$fp, [int]$nummer) {
    [void](Invoke-Werkmap 'document' @('-Project', $project, '-Vingerafdruk', $fp))
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"vordering`": { `"project`": `"$project`", `"nummer`": $nummer, `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 6000, `"bedrag_cent`": 60000, `"btw_bp`": 600 } ] } }"
}
function Join-Post([string]$table, [string]$row, [string]$post) {
    $k = Invoke-Werkmap 'koppel' @('-Tabel', $table, '-Rij', $row, '-Post', $post, '-Door', 'Claude')
    if ($k.code -ne 0) { "setup koppel failed: $(Show $k)" }
}
function Get-Totalen([string]$project) { return Get-Json (Invoke-Werkmap 'totalen' @('-Project', $project)) }
function Get-Fouten([string]$project) { return @((Invoke-Werkmap 'fouten' @('-Project', $project)).out | ConvertFrom-Json | ForEach-Object { $_ }) }
function Get-Prijs([string]$project) { return @(Get-Fouten $project | Where-Object { ([string]$_.wat_er_staat).StartsWith('Nieuwe offerteversie wijzigt de prijs:', [StringComparison]::Ordinal) }) }
function Get-Afwijking([string]$project) { return @(Get-Fouten $project | Where-Object { ([string]$_.wat_er_staat).StartsWith('Aangerekend bedrag wijkt af van de Post:', [StringComparison]::Ordinal) }) }
function Read-Cells([string]$path) {
    $r = Invoke-Ps $Lees @($path, '-Json')
    $cells = @{}
    if ($r.code -ne 0) { return $cells }
    foreach ($c in ($r.out | ConvertFrom-Json)) { $cells["$($c.blad)!$($c.cel)"] = $c }
    return $cells
}
function Get-Rows($cells, [string]$blad, [string]$first) {
    $byRow = @{}
    foreach ($key in $cells.Keys) {
        if (-not $key.StartsWith("$blad!")) { continue }
        $c = $cells[$key]
        $null = $c.cel -match '^([A-Z]+)([0-9]+)$'
        $row = [int]$Matches[2]
        if (-not $byRow.ContainsKey($row)) { $byRow[$row] = @{} }
        $byRow[$row][$Matches[1]] = $c.waarde
    }
    $header = @($byRow.Keys | Where-Object { $byRow[$_]['A'] -eq $first } | Sort-Object)[0]
    $out = @()
    foreach ($row in @($byRow.Keys | Where-Object { $_ -gt $header } | Sort-Object)) {
        $named = @{ rij = $row }
        foreach ($col in $byRow[$header].Keys) { $named[$byRow[$header][$col]] = $byRow[$row][$col] }
        $out += $named
    }
    return , $out
}

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value

# ---- Project 1: Offerte A 1.000,00 (Sloopwerk); newer Offerte B links its Sloopwerk to A's; two Vorderingen charge
# A's Post, each 60% = 600,00. Together 120% = 1.200,00, so the rest is -200,00 (the over-charge must stay visible).
$p1 = 'TS61-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', $p1))
$A = 'a1' * 32; $B = 'a2' * 32; $V1 = 'b1' * 32; $V2 = 'b2' * 32
$s = @((New-Offerte $p1 $A 100000), (New-Offerte $p1 $B 100000), (New-Vordering $p1 $V1 1), (New-Vordering $p1 $V2 2))
Test-That 'setup: the Offertes and Vorderingen are stored' (@($s | Where-Object { $_.code -ne 0 }).Count -eq 0) (Show ($s | Where-Object { $_.code -ne 0 } | Select-Object -First 1))
$pA = Get-RowId $p1 $A; $pB = Get-RowId $p1 $B
Join-Post 'posten' $pB $pA
Join-Post 'vorderingsregels' (Get-RowId $p1 $V1) $pA
Join-Post 'vorderingsregels' (Get-RowId $p1 $V2) $pA
$t = Get-Totalen $p1
$row = @($t.posten)[0]
Test-That 'EXP-03 totalen before vervangen: the Post is charged 120% = 1.200,00, rest -200,00 (the probe)' (@($t.posten).Count -eq 1 -and $row.aangerekend_bp -eq 12000 -and $row.aangerekend_cent -eq 120000 -and $row.rest_cent -eq -20000) ($t.posten | ConvertTo-Json -Compress -Depth 5)
$r = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $A, '-Nieuw', $B)
Test-That 'setup: Offerte A is Vervangen by B' ($r.code -eq 0) (Show $r)
$t = Get-Totalen $p1
$rows = @($t.posten)
$row = $rows[0]
Test-That 'EXP-03 totalen after vervangen: the Post and both charges stay (TASK-61)' ($rows.Count -eq 1 -and $row.aangerekend_bp -eq 12000 -and $row.aangerekend_cent -eq 120000 -and $row.rest_cent -eq -20000 -and @($row.vorderingen).Count -eq 2) ($t.posten | ConvertTo-Json -Compress -Depth 5)
Test-That 'EXP-03 totalen after vervangen: the row keeps the id of the top Post (koppel needs it) and names the current Post of B' ($row.id -eq [long]$pA -and $row.huidig_id -eq [long]$pB -and $row.huidig_document -eq $B -and $row.huidige_prijs_cent -eq 100000) ($t.posten | ConvertTo-Json -Compress -Depth 5)
$doc = @($t.documenten | Where-Object { $_.vingerafdruk -eq $A })[0]
Test-That 'EXP-03 totalen after vervangen: the Vervangen Offerte A still has its own Document sums' ($doc.staat -eq 'vervangen' -and $doc.excl_cent -eq 100000) ($doc | ConvertTo-Json -Compress -Depth 4)

# The report: Posten sheet row of B charged 120%, and the Meer- en minprijzen sheet.
$xlsx = Join-Path $w 'rapport.xlsx'
$r = Invoke-Werkmap 'excel' @('-Project', $p1, '-Bestand', $xlsx)
Test-That 'setup: the report is written' ($r.code -eq 0 -and [IO.File]::Exists($xlsx)) (Show $r)
$cells = Read-Cells $xlsx
$prow = @((Get-Rows $cells 'Posten' 'Document') | Where-Object { $_['Tekst'] -eq 'Sloopwerk' -and $_['Aangerekend'] })
Test-That 'EXP-10 report: the Posten sheet shows the charge on the current Post after vervangen (1.200,00, rest -200,00)' ($prow.Count -eq 1 -and $prow[0]['Aangerekend'] -eq '1200.00' -and $prow[0]['Rest'] -eq '-200.00') "$($prow | ConvertTo-Json -Compress)"

# ---- Project 2: the new price counts. B is 1.500,00; one Vordering charges A's Post 60%. After vervangen the rest is 1.500,00 - 600,00.
$p2 = 'TS62-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Prijs', '-Code', $p2))
$A2 = 'c1' * 32; $B2 = 'c2' * 32; $W1 = 'd1' * 32
[void](New-Offerte $p2 $A2 100000); [void](New-Offerte $p2 $B2 150000); [void](New-Vordering $p2 $W1 1)
$qA = Get-RowId $p2 $A2; $qB = Get-RowId $p2 $B2
Join-Post 'posten' $qB $qA
Join-Post 'vorderingsregels' (Get-RowId $p2 $W1) $qA
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $A2, '-Nieuw', $B2))
$t = Get-Totalen $p2
$row = @($t.posten)[0]
Test-That 'EXP-18 totalen: after vervangen the agreed price holds (rest 1.000,00 - 600,00 = 400,00); the newer price is shown beside it' (@($t.posten).Count -eq 1 -and $row.prijs_cent -eq 100000 -and $row.huidige_prijs_cent -eq 150000 -and $row.aangerekend_cent -eq 60000 -and $row.rest_cent -eq 40000) ($t.posten | ConvertTo-Json -Compress -Depth 5)
$xlsx2 = Join-Path $w 'rapport2.xlsx'
[void](Invoke-Werkmap 'excel' @('-Project', $p2, '-Bestand', $xlsx2))
$pc = @(Get-Prijs $p2)
Test-That 'EXP-18 report: the new price is one open Vermoeden for the chain, with the amount of the change (500,00)' ($pc.Count -eq 1 -and $pc[0].zekerheid -eq 'vermoeden' -and -not $pc[0].afhandeling -and $pc[0].bedrag_cent -eq 50000 -and $pc[0].vraag -match 'van 1000,00 naar 1500,00') ($pc | ConvertTo-Json -Compress)
[void](Invoke-Werkmap 'excel' @('-Project', $p2, '-Bestand', (Join-Path $w 'rapport2b.xlsx')))
$pc2 = @(Get-Prijs $p2)
Test-That 'EXP-18 report: a second report raises the price Vermoeden no second time and keeps it open (dedupe)' ($pc2.Count -eq 1 -and $pc2[0].id -eq $pc[0].id -and -not $pc2[0].afhandeling) ($pc2 | ConvertTo-Json -Compress)
Test-That 'EXP-18 report: no false Fout on the past Vordering line (60% of 1.000,00 = 600,00 still fits its Post)' (@(Get-Afwijking $p2).Count -eq 0) (Get-Fouten $p2 | ConvertTo-Json -Compress)
$mm2 = @((Get-Rows (Read-Cells $xlsx2) 'Meer- en minprijzen' 'Document') | Where-Object { $_['Post'] -eq 'Sloopwerk' })
Test-That 'EXP-10 report: Meer- en minprijzen after vervangen shows Offerte 1.000,00 against Eindstand 1.500,00' ($mm2.Count -eq 1 -and $mm2[0]['Offerte'] -eq '1000.00' -and $mm2[0]['Eindstand'] -eq '1500.00' -and $mm2[0]['Type'] -eq 'Meer') "$($mm2 | ConvertTo-Json -Compress)"

# ---- Project 3 (EXP-18): the Offerte is Vervangen by one that links nothing. A charge is never hidden: the old Post stays
# listed, charged, in the totals and on the Posten sheet, with the reason.
$p3 = 'TS63-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Zonder koppeling', '-Code', $p3))
$A3 = 'e1' * 32; $B3 = 'e2' * 32; $X1 = 'f1' * 32
[void](New-Offerte $p3 $A3 100000); [void](New-Offerte $p3 $B3 100000); [void](New-Vordering $p3 $X1 1)
Join-Post 'vorderingsregels' (Get-RowId $p3 $X1) (Get-RowId $p3 $A3)
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $A3, '-Nieuw', $B3))
$t = Get-Totalen $p3
$rows = @($t.posten | Where-Object { $_.aangerekend_cent -gt 0 })
Test-That 'EXP-18 totalen: a Post of a Vervangen Offerte that nothing continues keeps its charge' ($rows.Count -eq 1 -and $rows[0].aangerekend_cent -eq 60000 -and $rows[0].document -eq $A3 -and $rows[0].rest_cent -eq 40000) ($t.posten | ConvertTo-Json -Compress -Depth 5)
$xlsx3 = Join-Path $w 'rapport3.xlsx'
[void](Invoke-Werkmap 'excel' @('-Project', $p3, '-Bestand', $xlsx3))
$p3rows = @((Get-Rows (Read-Cells $xlsx3) 'Posten' 'Document') | Where-Object { $_['Tekst'] -eq 'Sloopwerk' -and $_['Aangerekend'] -and $_['Aangerekend'] -ne '0.00' })
Test-That 'EXP-18 report: the Posten sheet still shows that charge, with the reason' ($p3rows.Count -eq 1 -and $p3rows[0]['Aangerekend'] -eq '600.00' -and ([string]$p3rows[0]['Waarom']) -match 'vervangen') "$($p3rows | ConvertTo-Json -Compress)"

# ---- Project 4 (EXP-14): never-charged after vervangen. Offerte A has Sloopwerk (charged by a Vordering) and Dakwerk; B links only
# Sloopwerk. Signed 13 months ago. Dakwerk of B is never charged; Sloopwerk of B counts as charged through A.
$p4 = 'TS64-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Nooit', '-Code', $p4))
$A4 = '11' * 32; $B4 = '12' * 32; $Y1 = '13' * 32
$signed = (Get-Date).AddMonths(-13).ToString('yyyy-MM-dd')
foreach ($fp in @($A4, $B4, $Y1)) { [void](Invoke-Werkmap 'document' @('-Project', $p4, '-Vingerafdruk', $fp)) }
[void](Save-Lezing "{ `"vingerafdruk`": `"$A4`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$B4`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2.1`", `"tekst`": `"Dakwerk`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$Y1`", `"vordering`": { `"project`": `"$p4`", `"nummer`": 1, `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 5000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }")
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $p4))
$bPosts = @(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $B4 })[0].posten)
Join-Post 'posten' ([string]@($bPosts | Where-Object { $_.nummer -eq '1.1' })[0].id) (Get-RowId $p4 $A4)
Join-Post 'vorderingsregels' (Get-RowId $p4 $Y1) (Get-RowId $p4 $A4)
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $A4, '-Nieuw', $B4))
$r = Invoke-Werkmap 'nooitaangerekend' @('-Vingerafdruk', $B4, '-Datum', $signed)
$names = @((Get-Json $r).posten | Where-Object { $_ } | ForEach-Object { $_.nummer }) -join ','
Test-That 'EXP-14 nooitaangerekend: after vervangen only the Post nothing charges is listed' ($names -eq '2.1') "$names; $(Show $r)"
$t = Get-Totalen $p4
$slo = @($t.posten | Where-Object { $_.tekst -eq 'Sloopwerk' })
Test-That 'EXP-03 totalen: the linked Post keeps its charge (50%) after vervangen' ($slo.Count -eq 1 -and $slo[0].aangerekend_bp -eq 5000 -and $slo[0].document -eq $A4 -and $slo[0].huidig_document -eq $B4) ($t.posten | ConvertTo-Json -Compress -Depth 5)

# ---- The line check after vervangen (EXP-18, EXP-03, EXP-10). A chain: Offerte A (1 line, Sloopwerk), newer Offerten (each a list of
# line prices; every line is linked to A's Post), and one Vordering with one line linked to A's Post. Every Vordering line is held
# against the agreed price (A's); a new price is a Vermoeden of its own, never a false Fout on the past line.
$script:fpN = 0x20
function New-Fp { $script:fpN++; return ('{0:x2}' -f $script:fpN) * 32 }
function Get-PostByNr([string]$project, [string]$fp, [string]$nr) {
    $wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $project))
    return [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].posten | Where-Object { $_.nummer -eq $nr })[0].id
}
function New-Chain([string]$code, [string]$soort, [long]$aPrice, [object[]]$versions, [string]$regel) {
    [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', $code, '-Code', $code))
    $c = @{ code = $code; a = (New-Fp); v = @(); vord = (New-Fp) }
    $mk = {
        param([string]$fp, [long[]]$prices)
        [void](Invoke-Werkmap 'document' @('-Project', $code, '-Vingerafdruk', $fp))
        $lines = @(); for ($i = 0; $i -lt $prices.Count; $i++) {
            $lines += "{ `"pagina`": 1, `"nummer`": `"1.$($i + 1)`", `"tekst`": `"$(if ($i -eq 0) { 'Sloopwerk' } else { "Sloopwerk deel $($i + 1)" })`", `"prijs_cent`": $($prices[$i]), `"btw_bp`": 600, `"soort`": `"$soort`" }"
        }
        $r = Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($lines -join ', ') ] }"
        if ($r.code -ne 0) { "setup failed: $(Show $r)" }
    }
    & $mk $c.a @($aPrice)
    foreach ($v in $versions) { $fp = New-Fp; $c.v += $fp; & $mk $fp ([long[]]$v) }
    [void](Invoke-Werkmap 'document' @('-Project', $code, '-Vingerafdruk', $c.vord))
    $r = Save-Lezing "{ `"vingerafdruk`": `"$($c.vord)`", `"vordering`": { `"project`": `"$code`", `"nummer`": 1, `"regels`": [ $regel ] } }"
    if ($r.code -ne 0) { "setup failed: $(Show $r)" }
    $pa = Get-PostByNr $code $c.a '1.1'
    Join-Post 'vorderingsregels' (Get-RowId $code $c.vord) $pa
    foreach ($fp in $c.v) {
        $wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $code))
        foreach ($post in @(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].posten)) { Join-Post 'posten' ([string]$post.id) $pa }
    }
    $c.post = $pa
    return $c
}
function Close-Chain($c) {
    $old = $c.a
    foreach ($fp in $c.v) { $r = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $old, '-Nieuw', $fp); if ($r.code -ne 0) { "setup vervangen failed: $(Show $r)" }; $old = $fp }
}
$script:xn = 0
function Invoke-Report([string]$code) { $script:xn++; $f = Join-Path $w "rep$($script:xn).xlsx"; [void](Invoke-Werkmap 'excel' @('-Project', $code, '-Bestand', $f)); return $f }
$regel60 = '{ "pagina": 1, "nummer": "1.1", "tekst": "Sloopwerk", "aandeel_bp": 6000, "bedrag_cent": 60000, "btw_bp": 600 }'

# (1) Dearer: the Vordering charges 1.200,00 against a 1.000,00 Post (no share) and the open Vermoeden exists. Then B at 1.200,00 is linked
# and A is Vervangen: the Vermoeden stays open (a newer price that fits is no answer), and the rest stays 1.000,00 - 1.200,00 = -200,00.
$c1 = New-Chain 'TS65-PRO' 'offerte' 100000 @(,@(120000)) '{ "pagina": 1, "nummer": "1.1", "tekst": "Sloopwerk", "bedrag_cent": 120000, "btw_bp": 600 }'
[void](Invoke-Report 'TS65-PRO')
$before = @(Get-Afwijking 'TS65-PRO')
Test-That 'setup: the overcharge is an open Vermoeden before vervangen' ($before.Count -eq 1 -and -not $before[0].afhandeling) (Get-Fouten 'TS65-PRO' | ConvertTo-Json -Compress)
Close-Chain $c1
[void](Invoke-Report 'TS65-PRO'); [void](Invoke-Report 'TS65-PRO')
$after = @(Get-Afwijking 'TS65-PRO')
Test-That 'EXP-18 line check: an open overcharge Vermoeden does not close by itself when a newer Offerte at the charged price replaces the Post' ($after.Count -eq 1 -and $after[0].id -eq $before[0].id -and -not $after[0].afhandeling) (Get-Fouten 'TS65-PRO' | ConvertTo-Json -Compress)
$t = Get-Totalen 'TS65-PRO'
Test-That 'EXP-18 totalen: the rest stays against the agreed price (-200,00), not the newer price (0,00)' (@($t.posten).Count -eq 1 -and @($t.posten)[0].rest_cent -eq -20000 -and @($t.posten)[0].huidige_prijs_cent -eq 120000) ($t.posten | ConvertTo-Json -Compress -Depth 5)
$pc = @(Get-Prijs 'TS65-PRO')
Test-That 'EXP-18 report: the new price 1.000,00 to 1.200,00 is one Vermoeden, raised once over three reports' ($pc.Count -eq 1 -and $pc[0].bedrag_cent -eq 20000 -and -not $pc[0].afhandeling) ($pc | ConvertTo-Json -Compress)

# (2) Cheaper: B at 800,00, the Vordering charged 60% of 1.000,00 = 600,00. No Fout on the past line; one price Vermoeden of 200,00.
$c2 = New-Chain 'TS66-PRO' 'offerte' 100000 @(,@(80000)) $regel60
Close-Chain $c2
[void](Invoke-Report 'TS66-PRO')
$pc = @(Get-Prijs 'TS66-PRO')
Test-That 'EXP-18 line check: a cheaper new version gives no false Fout on the past line' (@(Get-Afwijking 'TS66-PRO').Count -eq 0) (Get-Fouten 'TS66-PRO' | ConvertTo-Json -Compress)
Test-That 'EXP-18 report: a cheaper new version is a price Vermoeden for the difference (200,00)' ($pc.Count -eq 1 -and $pc[0].bedrag_cent -eq 20000 -and $pc[0].vraag -match 'naar 800,00') ($pc | ConvertTo-Json -Compress)

# (3) Three versions: A 1.000,00, B 1.000,00 (replaced by C), C 1.200,00. Only the current version (C) counts for the price comparison.
$c3 = New-Chain 'TS67-PRO' 'offerte' 100000 @(@(100000), @(120000)) $regel60
Close-Chain $c3
$f3 = Invoke-Report 'TS67-PRO'; [void](Invoke-Report 'TS67-PRO')
$pc = @(Get-Prijs 'TS67-PRO')
Test-That 'EXP-18 line check: three versions give no false Fout on the past line' (@(Get-Afwijking 'TS67-PRO').Count -eq 0) (Get-Fouten 'TS67-PRO' | ConvertTo-Json -Compress)
Test-That 'EXP-18 report: three versions give one price Vermoeden, 1.000,00 to 1.200,00 (the newest version)' ($pc.Count -eq 1 -and $pc[0].bedrag_cent -eq 20000 -and $pc[0].vraag -match 'naar 1200,00') ($pc | ConvertTo-Json -Compress)
$t = Get-Totalen 'TS67-PRO'
Test-That 'EXP-03 totalen: three versions keep one row with the charge' (@($t.posten).Count -eq 1 -and @($t.posten)[0].aangerekend_cent -eq 60000 -and @($t.posten)[0].rest_cent -eq 40000) ($t.posten | ConvertTo-Json -Compress -Depth 5)

# (4) Revised meerwerk: A (meerwerk) 800,00 charged 100%, the new version 900,00.
$c4 = New-Chain 'TS68-PRO' 'meerwerk' 80000 @(,@(90000)) '{ "pagina": 1, "nummer": "1.1", "tekst": "Sloopwerk", "aandeel_bp": 10000, "bedrag_cent": 80000, "btw_bp": 600 }'
Close-Chain $c4
[void](Invoke-Report 'TS68-PRO')
$pc = @(Get-Prijs 'TS68-PRO')
Test-That 'EXP-18 line check: a revised meerwerk gives no false Fout on the past line' (@(Get-Afwijking 'TS68-PRO').Count -eq 0) (Get-Fouten 'TS68-PRO' | ConvertTo-Json -Compress)
Test-That 'EXP-18 report: a revised meerwerk is a price Vermoeden of 100,00' ($pc.Count -eq 1 -and $pc[0].bedrag_cent -eq 10000) ($pc | ConvertTo-Json -Compress)

# (5) A split Post: B has 1.1 600,00 and 1.2 400,00, both linked to A (1.000,00). Same total: no price Vermoeden, no false Fout, the
# rest stays 400,00 and the Meer- en minprijzen Eindstand is the sum.
$c5 = New-Chain 'TS69-PRO' 'offerte' 100000 @(,@(60000, 40000)) $regel60
Close-Chain $c5
$f5 = Invoke-Report 'TS69-PRO'
$t = Get-Totalen 'TS69-PRO'; $row = @($t.posten)[0]
Test-That 'EXP-03 totalen: a split Post sums its current Posten (1.000,00), the row shows the charge and the rest' (@($t.posten).Count -eq 1 -and $row.prijs_cent -eq 100000 -and $row.huidige_prijs_cent -eq 100000 -and $row.aangerekend_cent -eq 60000 -and $row.rest_cent -eq 40000) ($t.posten | ConvertTo-Json -Compress -Depth 5)
Test-That 'EXP-18 line check: a split Post of the same total gives no Fout and no price Vermoeden' (@(Get-Afwijking 'TS69-PRO').Count -eq 0 -and @(Get-Prijs 'TS69-PRO').Count -eq 0) (Get-Fouten 'TS69-PRO' | ConvertTo-Json -Compress)
$mm = @((Get-Rows (Read-Cells $f5) 'Meer- en minprijzen' 'Document') | Where-Object { $_['Post'] -eq 'Sloopwerk' })
Test-That 'EXP-10 report: Meer- en minprijzen of a split Post shows the sum as Eindstand (no row for an unchanged total, and never 400,00)' (@($mm | Where-Object { $_['Eindstand'] -eq '400.00' }).Count -eq 0) "$($mm | ConvertTo-Json -Compress)"
# A split with another total: 600,00 + 500,00 = 1.100,00 is one price Vermoeden of 100,00 that says so.
$c6 = New-Chain 'TS70-PRO' 'offerte' 100000 @(,@(60000, 50000)) $regel60
Close-Chain $c6
[void](Invoke-Report 'TS70-PRO')
$pc = @(Get-Prijs 'TS70-PRO')
Test-That 'EXP-18 report: a split Post of another total is one price Vermoeden for the summed difference (100,00), no false Fout' ($pc.Count -eq 1 -and $pc[0].bedrag_cent -eq 10000 -and $pc[0].vraag -match 'naar 1100,00' -and $pc[0].vraag -match 'splitst' -and @(Get-Afwijking 'TS70-PRO').Count -eq 0) ($pc | ConvertTo-Json -Compress)

# ---- TASK-68 (EXP-10, EXP-18): a Post charged above 100% (or above its agreed price) over all Vorderingen is a Vermoeden with page and amount.
# The probe of Project 1 (two Vorderingen of 60% on one Post of 1.000,00, A Vervangen by B): every line fits its own share, so the line
# check says nothing, and only the sum over the Vorderingen shows the overcharge of 200,00. It sits on the page of the Vordering whose
# line brings the Post over 100% (Vordering 2).
function Get-Over([string]$project) { return @(Get-Fouten $project | Where-Object { ([string]$_.wat_er_staat).StartsWith('Post meer dan 100% aangerekend:', [StringComparison]::Ordinal) }) }
$ov = @(Get-Over $p1)
Test-That 'EXP-18 overcharge (probe): two Vorderingen of 60% on one Post, after vervangen, are one Vermoeden of 200,00 on the page of Vordering 2' ($ov.Count -eq 1 -and $ov[0].zekerheid -eq 'vermoeden' -and -not $ov[0].afhandeling -and $ov[0].bedrag_cent -eq 20000 -and $ov[0].pagina -eq 1 -and $ov[0].document -eq $V2 -and $ov[0].vraag -match '120' -and $ov[0].vraag -match '1000,00') ($ov | ConvertTo-Json -Compress)
Test-That 'EXP-18 overcharge (probe): the line check says nothing here (each line fits its share), so the Post is raised once' (@(Get-Afwijking $p1).Count -eq 0 -and @(Get-Prijs $p1).Count -eq 0) (Get-Fouten $p1 | ConvertTo-Json -Compress)
[void](Invoke-Werkmap 'excel' @('-Project', $p1, '-Bestand', (Join-Path $w 'rapport1b.xlsx')))
Test-That 'EXP-18 overcharge: a second report raises it no second time' (@(Get-Over $p1).Count -eq 1 -and @(Get-Over $p1)[0].id -eq $ov[0].id) (Get-Fouten $p1 | ConvertTo-Json -Compress)

# Not vervangen, and exactly 100% (60% + 40%) is no overcharge; two lines of 600,00 with no share against 1.000,00 are one (amount only).
$p7 = 'TS71-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Zeker', '-Code', $p7))
$A7 = (New-Fp); $X7 = (New-Fp); $Y7 = (New-Fp)
[void](New-Offerte $p7 $A7 100000)
foreach ($pair in @(@($X7, 1, 6000, 60000), @($Y7, 2, 4000, 40000))) {
    [void](Invoke-Werkmap 'document' @('-Project', $p7, '-Vingerafdruk', $pair[0]))
    [void](Save-Lezing "{ `"vingerafdruk`": `"$($pair[0])`", `"vordering`": { `"project`": `"$p7`", `"nummer`": $($pair[1]), `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": $($pair[2]), `"bedrag_cent`": $($pair[3]), `"btw_bp`": 600 } ] } }")
    Join-Post 'vorderingsregels' (Get-RowId $p7 $pair[0]) (Get-RowId $p7 $A7)
}
[void](Invoke-Report $p7)
Test-That 'EXP-10 overcharge: a Post charged exactly 100% (60% + 40%) raises nothing' (@(Get-Over $p7).Count -eq 0) (Get-Fouten $p7 | ConvertTo-Json -Compress)
# The second Vordering is read again at 50%: 110% now; read again at 40%: 100%, the Vermoeden that nobody answered closes (the row stays).
[void](Save-Lezing "{ `"vingerafdruk`": `"$Y7`", `"vordering`": { `"project`": `"$p7`", `"nummer`": 2, `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 5000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }")
Join-Post 'vorderingsregels' (Get-RowId $p7 $Y7) (Get-RowId $p7 $A7)
[void](Invoke-Report $p7)
$o7 = @(Get-Over $p7)
Test-That 'EXP-18 overcharge: 60% + 50% is 110% = a Vermoeden of 100,00 on Vordering 2' ($o7.Count -eq 1 -and $o7[0].bedrag_cent -eq 10000 -and $o7[0].document -eq $Y7 -and -not $o7[0].afhandeling) ($o7 | ConvertTo-Json -Compress)
[void](Save-Lezing "{ `"vingerafdruk`": `"$Y7`", `"vordering`": { `"project`": `"$p7`", `"nummer`": 2, `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 4000, `"bedrag_cent`": 40000, `"btw_bp`": 600 } ] } }")
Join-Post 'vorderingsregels' (Get-RowId $p7 $Y7) (Get-RowId $p7 $A7)
[void](Invoke-Report $p7)
$o7 = @(Get-Over $p7)
Test-That 'EXP-18 overcharge: the Vordering is read again and adds up to 100%: the unanswered Vermoeden is closed by the script, the row stays' ($o7.Count -eq 1 -and $o7[0].afhandeling -match '^gesloten door het script') ($o7 | ConvertTo-Json -Compress)

# Amount only (no share): 600,00 + 600,00 against 1.000,00. Each line fits the Post (line check silent), the sum does not.
$p8 = 'TS72-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Bedrag', '-Code', $p8))
$A8 = (New-Fp); $X8 = (New-Fp); $Y8 = (New-Fp)
[void](New-Offerte $p8 $A8 100000)
foreach ($pair in @(@($X8, 1), @($Y8, 2))) {
    [void](Invoke-Werkmap 'document' @('-Project', $p8, '-Vingerafdruk', $pair[0]))
    [void](Save-Lezing "{ `"vingerafdruk`": `"$($pair[0])`", `"vordering`": { `"project`": `"$p8`", `"nummer`": $($pair[1]), `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"bedrag_cent`": 60000, `"btw_bp`": 600 } ] } }")
    Join-Post 'vorderingsregels' (Get-RowId $p8 $pair[0]) (Get-RowId $p8 $A8)
}
[void](Invoke-Report $p8)
$o8 = @(Get-Over $p8)
Test-That 'EXP-18 overcharge: two lines of 600,00 with no share against 1.000,00 are one Vermoeden of 200,00' ($o8.Count -eq 1 -and $o8[0].bedrag_cent -eq 20000 -and @(Get-Afwijking $p8).Count -eq 0) (Get-Fouten $p8 | ConvertTo-Json -Compress)

# Dedupe: one line that alone charges 1.200,00 against 1.000,00 is raised by the line check (TS65-PRO above); the sum check adds no second row.
Test-That 'EXP-18 overcharge: one line that the line check already flags is not raised again by the sum check' (@(Get-Afwijking 'TS65-PRO').Count -eq 1 -and @(Get-Over 'TS65-PRO').Count -eq 0) (Get-Fouten 'TS65-PRO' | ConvertTo-Json -Compress)
# Dedupe: an open Fout of the Expert on the same page and amount that names the Post covers it.
$p9 = 'TS73-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Expert', '-Code', $p9))
$A9 = (New-Fp); $X9 = (New-Fp); $Y9 = (New-Fp)
[void](New-Offerte $p9 $A9 100000)
foreach ($pair in @(@($X9, 1), @($Y9, 2))) {
    [void](Invoke-Werkmap 'document' @('-Project', $p9, '-Vingerafdruk', $pair[0]))
    [void](Save-Lezing "{ `"vingerafdruk`": `"$($pair[0])`", `"vordering`": { `"project`": `"$p9`", `"nummer`": $($pair[1]), `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 6000, `"bedrag_cent`": 60000, `"btw_bp`": 600 } ] } }")
    Join-Post 'vorderingsregels' (Get-RowId $p9 $pair[0]) (Get-RowId $p9 $A9)
}
$fe = Invoke-Werkmap 'fout' @('-Vingerafdruk', $Y9, '-Pagina', '1', '-Bedrag', '20000', '-WatErStaat', 'Sloopwerk is te veel aangerekend', '-Waarom', 'samen 120%')
[void](Invoke-Report $p9)
$o9 = @(Get-Over $p9)
Test-That 'EXP-18 overcharge: an open Fout of the Expert on the same page and amount that names the Post covers it (stored closed, with the link)' ($fe.code -eq 0 -and $o9.Count -eq 1 -and $o9[0].afhandeling -match '^gesloten door het script: dezelfde bevinding als Fout') "$(Show $fe) $($o9 | ConvertTo-Json -Compress)"

# ---- TASK-68 (EXP-18): a price Vermoeden that is handled or answered reopens when a later version brings another price. The row of
# an earlier price stays as it is (history); the new price is a row of its own, open; an unanswered row of an older price is closed.
$c7 = New-Chain 'TS74-PRO' 'offerte' 100000 @(,@(150000)) $regel60
Close-Chain $c7
[void](Invoke-Report 'TS74-PRO')
$pr1 = @(Get-Prijs 'TS74-PRO')
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $pr1[0].id, '-Afhandeling', 'de gebruiker is akkoord met 1500,00', '-Door', 'gebruiker'))
[void](Invoke-Report 'TS74-PRO')
$pr1b = @(Get-Prijs 'TS74-PRO')
Test-That 'EXP-18 price Vermoeden: the same price again keeps its Afhandeling (one row, handled)' ($pr1b.Count -eq 1 -and $pr1b[0].afhandeling -match 'akkoord met 1500') ($pr1b | ConvertTo-Json -Compress)
$F7c = New-Fp
[void](New-Offerte 'TS74-PRO' $F7c 160000)
Join-Post 'posten' (Get-RowId 'TS74-PRO' $F7c) $c7.post
$lastV = @($c7.v)[-1]
$rv = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $lastV, '-Nieuw', $F7c)
[void](Invoke-Report 'TS74-PRO')
$pr2 = @(Get-Prijs 'TS74-PRO')
$open = @($pr2 | Where-Object { -not $_.afhandeling })
$kept = @($pr2 | Where-Object { $_.id -eq $pr1[0].id })
Test-That 'EXP-18 price Vermoeden: a handled price reopens when a later version brings another price (1600,00 is a new open row of 600,00, the handled row of 1500,00 stays)' ($rv.code -eq 0 -and $pr2.Count -eq 2 -and $open.Count -eq 1 -and $open[0].bedrag_cent -eq 60000 -and $open[0].vraag -match 'naar 1600,00' -and $kept.Count -eq 1 -and $kept[0].afhandeling -match 'akkoord met 1500') (($pr2 | ConvertTo-Json -Compress) + ' ' + (Show $rv))
# An unanswered row of an older price is closed when yet another price comes, and the chain does not go back to the handled one.
$F7d = New-Fp
[void](New-Offerte 'TS74-PRO' $F7d 170000)
Join-Post 'posten' (Get-RowId 'TS74-PRO' $F7d) $c7.post
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $F7c, '-Nieuw', $F7d))
[void](Invoke-Report 'TS74-PRO')
$pr3 = @(Get-Prijs 'TS74-PRO')
$open3 = @($pr3 | Where-Object { -not $_.afhandeling })
Test-That 'EXP-18 price Vermoeden: a third price leaves one open row (1700,00); the unanswered row of 1600,00 is closed by the script' ($pr3.Count -eq 3 -and $open3.Count -eq 1 -and $open3[0].vraag -match 'naar 1700,00' -and @($pr3 | Where-Object { $_.afhandeling -match '^gesloten door het script' }).Count -eq 1) ($pr3 | ConvertTo-Json -Compress)

# ---- TASK-68 fix round 1 (EXP-10, EXP-18): the sum check against copies, growth, line rows, corrections, meerwerk and split Posten.
function New-Proj([string]$code) { [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', $code, '-Code', $code)) }
function Add-Vord([string]$project, [string]$fp, [string]$nr, [int]$bp, [long]$cent, [string]$post, [string]$tekst = 'Sloopwerk') {
    [void](Invoke-Werkmap 'document' @('-Project', $project, '-Vingerafdruk', $fp))
    $r = Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"vordering`": { `"project`": `"$project`", `"nummer`": `"$nr`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"$tekst`", `"aandeel_bp`": $bp, `"bedrag_cent`": $cent, `"btw_bp`": 600 } ] } }"
    if ($r.code -ne 0) { "setup failed: $(Show $r)" }
    Join-Post 'vorderingsregels' (Get-RowId $project $fp) $post
}
function Get-Kopie([string]$project) { return @(Get-Fouten $project | Where-Object { ([string]$_.wat_er_staat).StartsWith('Kopieen van Vordering:', [StringComparison]::Ordinal) }) }
function Get-LineId([string]$project, [string]$fp, [string]$nr) {
    $wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $project))
    return [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].vordering.regels | Where-Object { $_.nummer -eq $nr })[0].id
}
# Koppel refuses a link to a Post that is itself linked, but a database from before that rule may hold one: set it by hand.
function Set-LinePost([string]$project, [string]$fp, [string]$nr, [string]$post) {
    [void](Invoke-Bulk "UPDATE vorderingsregels SET post_id = $post WHERE id = $(Get-LineId $project $fp $nr);")
}
function Invoke-Bulk([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $env:ASSISTENT_SQLITE3, "-batch -bail `"$(Join-Path $w 'assistent.db')`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.Write($sql); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    if ($p.ExitCode -ne 0) { throw "sqlite3: $err" }
    return $out.Trim()
}

# (1) Copies: Vordering 7, 7.1 and 7.2 are one Vordering (each 60% of the same Post). They are not added up (that would be 180%): the
# copy question is the alarm, and no overcharge row is raised.
$p10 = 'TS75-PRO'; New-Proj $p10
$A10 = New-Fp; [void](New-Offerte $p10 $A10 100000); $pa10 = Get-RowId $p10 $A10
$V10 = @{}
foreach ($nr in @('7', '7.1', '7.2')) { $V10[$nr] = New-Fp; Add-Vord $p10 $V10[$nr] $nr 6000 60000 $pa10 }
[void](Invoke-Report $p10)
Test-That 'EXP-18 copies: Vordering 7, 7.1 and 7.2 (60% each) are not added up: no overcharge row, one copy question' (@(Get-Over $p10).Count -eq 0 -and @(Get-Kopie $p10).Count -eq 1) (Get-Fouten $p10 | ConvertTo-Json -Compress)
# A Vordering 8 of 50% on top: each copy alone with 8 is 110%: one row of 100,00 (the copies give the same finding), not three.
$V10[8] = New-Fp; Add-Vord $p10 $V10[8] '8' 5000 50000 $pa10
[void](Invoke-Report $p10)
$o = @(Get-Over $p10)
Test-That 'EXP-18 copies: each copy alone with Vordering 8 is 110%: one overcharge row of 100,00 on Vordering 8, not one per copy' ($o.Count -eq 1 -and $o[0].bedrag_cent -eq 10000 -and $o[0].document -eq $V10[8]) ($o | ConvertTo-Json -Compress)

# (2) Growth after an answer: V1 + V2 = 120% (200,00), handled; V3 adds 50% (700,00): a new open row, the handled one stays.
$p11 = 'TS76-PRO'; New-Proj $p11
$A11 = New-Fp; [void](New-Offerte $p11 $A11 100000); $pa11 = Get-RowId $p11 $A11
$V11 = @((New-Fp), (New-Fp), (New-Fp))
Add-Vord $p11 $V11[0] '1' 6000 60000 $pa11; Add-Vord $p11 $V11[1] '2' 6000 60000 $pa11
[void](Invoke-Report $p11)
$o = @(Get-Over $p11)
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $o[0].id, '-Afhandeling', 'meerwerk is afgesproken', '-Door', 'gebruiker'))
Add-Vord $p11 $V11[2] '3' 5000 50000 $pa11
[void](Invoke-Report $p11)
$o2 = @(Get-Over $p11)
$open = @($o2 | Where-Object { -not $_.afhandeling })
Test-That 'EXP-18 growth: an overcharge that grows after an answer is raised again (700,00, open); the handled row of 200,00 stays' ($o2.Count -eq 2 -and $open.Count -eq 1 -and $open[0].bedrag_cent -eq 70000 -and @($o2 | Where-Object { $_.id -eq $o[0].id -and $_.afhandeling -match 'meerwerk is afgesproken' }).Count -eq 1) ($o2 | ConvertTo-Json -Compress)

# (3) A line row does not hide the sum: V1 60% = 600,00, V2 60% but 650,00 on a Post of 1.000,00. The line row says 50,00; the Post is
# 1.250,00 charged: a row of 250,00 of its own.
$p12 = 'TS77-PRO'; New-Proj $p12
$A12 = New-Fp; [void](New-Offerte $p12 $A12 100000); $pa12 = Get-RowId $p12 $A12
$V12 = @((New-Fp), (New-Fp))
Add-Vord $p12 $V12[0] '1' 6000 60000 $pa12; Add-Vord $p12 $V12[1] '2' 6000 65000 $pa12
[void](Invoke-Report $p12)
$o = @(Get-Over $p12); $l = @(Get-Afwijking $p12)
# TASK-95: the two lines of the one Post are held together: no line row of 50,00 beside the sum row, one overcharge of 250,00, raised once.
Test-That 'EXP-18 dedupe (TASK-95): the overcharge of the sum over the Vorderingen (250,00) is one row; neither line (650,00 and 600,00, each under the Post) has a row of its own' ($o.Count -eq 1 -and $o[0].bedrag_cent -eq 25000 -and $l.Count -eq 0) (Get-Fouten $p12 | ConvertTo-Json -Compress)

# (4) A correction line brings the total back to 100% (60 + 60 - 20): no row at all, not a row of 0,00.
$p13 = 'TS78-PRO'; New-Proj $p13
$A13 = New-Fp; [void](New-Offerte $p13 $A13 100000); $pa13 = Get-RowId $p13 $A13
$V13 = @((New-Fp), (New-Fp), (New-Fp))
Add-Vord $p13 $V13[0] '1' 6000 60000 $pa13; Add-Vord $p13 $V13[1] '2' 6000 60000 $pa13; Add-Vord $p13 $V13[2] '3' -2000 -20000 $pa13
[void](Invoke-Report $p13)
Test-That 'EXP-10 correction: 60% + 60% - 20% is 100%: no overcharge row (no row of 0,00)' (@(Get-Over $p13).Count -eq 0) (Get-Fouten $p13 | ConvertTo-Json -Compress)

# (5) A Post that is Niet meegeteld (an option) is left alone.
$p14 = 'TS79-PRO'; New-Proj $p14
$A14 = New-Fp
[void](Invoke-Werkmap 'document' @('-Project', $p14, '-Vingerafdruk', $A14))
[void](Save-Lezing "{ `"vingerafdruk`": `"$A14`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600, `"meegeteld`": false, `"waarom_niet`": `"optie`" } ] }")
$pa14 = Get-RowId $p14 $A14
Add-Vord $p14 (New-Fp) '1' 6000 60000 $pa14; Add-Vord $p14 (New-Fp) '2' 6000 60000 $pa14
[void](Invoke-Report $p14)
Test-That 'EXP-10 overcharge: a Niet meegeteld top Post is left alone' (@(Get-Over $p14).Count -eq 0) (Get-Fouten $p14 | ConvertTo-Json -Compress)

# (6) A linked meerwerk is held against its own price: 'Sloopwerk' 1.000,00 at 100% and its meerwerk 'Sloopwerk extra' 500,00 at 100% are no 200%.
$p15 = 'TS80-PRO'; New-Proj $p15
$A15 = New-Fp; $M15 = New-Fp; $V15 = New-Fp
[void](New-Offerte $p15 $A15 100000)
[void](Invoke-Werkmap 'document' @('-Project', $p15, '-Vingerafdruk', $M15))
[void](Save-Lezing "{ `"vingerafdruk`": `"$M15`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"2.1`", `"tekst`": `"Sloopwerk extra`", `"prijs_cent`": 50000, `"btw_bp`": 600, `"soort`": `"meerwerk`" } ] }")
[void](Invoke-Werkmap 'document' @('-Project', $p15, '-Vingerafdruk', $V15))
[void](Save-Lezing "{ `"vingerafdruk`": `"$V15`", `"vordering`": { `"project`": `"$p15`", `"nummer`": 1, `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 10000, `"bedrag_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"1.2`", `"tekst`": `"Sloopwerk extra`", `"aandeel_bp`": 10000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }")
Join-Post 'posten' (Get-RowId $p15 $M15) (Get-RowId $p15 $A15)
Join-Post 'vorderingsregels' (Get-LineId $p15 $V15 '1.1') (Get-RowId $p15 $A15)
Join-Post 'vorderingsregels' (Get-LineId $p15 $V15 '1.2') (Get-RowId $p15 $A15)
Set-LinePost $p15 $V15 '1.2' (Get-RowId $p15 $M15)
[void](Invoke-Report $p15)
Test-That 'EXP-10 overcharge: a linked meerwerk charged 100% beside its Post charged 100% is no 200%' (@(Get-Over $p15).Count -eq 0) (Get-Fouten $p15 | ConvertTo-Json -Compress)

# (7) A split Post: A 1.000,00 becomes B1 600,00 + B2 400,00 (both linked to A, A Vervangen). V1 charges B1 100%, V2 charges B2 100%: no 200%.
# Then V3 charges B1 again 50%: B1 is 150%, a row of 300,00.
$p16 = 'TS81-PRO'; New-Proj $p16
$A16 = New-Fp; $B16 = New-Fp
[void](New-Offerte $p16 $A16 100000)
[void](Invoke-Werkmap 'document' @('-Project', $p16, '-Vingerafdruk', $B16))
[void](Save-Lezing "{ `"vingerafdruk`": `"$B16`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 60000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"1.2`", `"tekst`": `"Sloopwerk deel 2`", `"prijs_cent`": 40000, `"btw_bp`": 600 } ] }")
$pa16 = Get-RowId $p16 $A16
$b1 = Get-PostByNr $p16 $B16 '1.1'; $b2 = Get-PostByNr $p16 $B16 '1.2'
Join-Post 'posten' $b1 $pa16; Join-Post 'posten' $b2 $pa16
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $A16, '-Nieuw', $B16))
$V16a = New-Fp; Add-Vord $p16 $V16a '1' 10000 60000 $pa16; Set-LinePost $p16 $V16a '1.1' $b1
$V16b = New-Fp; Add-Vord $p16 $V16b '2' 10000 40000 $pa16 'Sloopwerk deel 2'; Set-LinePost $p16 $V16b '1.1' $b2
[void](Invoke-Report $p16)
Test-That 'EXP-10 split Post: members charged 100% each (600,00 + 400,00 against 1.000,00) are no 200%' (@(Get-Over $p16).Count -eq 0) (Get-Fouten $p16 | ConvertTo-Json -Compress)
$V16c = New-Fp; Add-Vord $p16 $V16c '3' 5000 30000 $pa16; Set-LinePost $p16 $V16c '1.1' $b1
[void](Invoke-Report $p16)
$o = @(Get-Over $p16)
Test-That 'EXP-10 split Post: a third Vordering on the first member (150% of 600,00) is a row of 300,00' ($o.Count -eq 1 -and $o[0].bedrag_cent -eq 30000 -and $o[0].document -eq $V16c) ($o | ConvertTo-Json -Compress)

# (8) A row on a Vordering that is Vervangen is closed; the Vordering that replaces it holds the finding (one open row).
$p17 = 'TS82-PRO'; New-Proj $p17
$A17 = New-Fp; [void](New-Offerte $p17 $A17 100000); $pa17 = Get-RowId $p17 $A17
$W17 = @((New-Fp), (New-Fp), (New-Fp))
Add-Vord $p17 $W17[0] '1' 6000 60000 $pa17; Add-Vord $p17 $W17[1] '2' 6000 60000 $pa17
[void](Invoke-Report $p17)
$o = @(Get-Over $p17)
Add-Vord $p17 $W17[2] '3' 6000 60000 $pa17
$rv = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $W17[1], '-Nieuw', $W17[2])
[void](Invoke-Report $p17)
$o2 = @(Get-Over $p17)
$open = @($o2 | Where-Object { -not $_.afhandeling })
Test-That 'EXP-18 vervangen Vordering: the row on the Vordering that is Vervangen is closed, the new Vordering holds one open row' ($rv.code -eq 0 -and $o.Count -eq 1 -and $o2.Count -eq 2 -and $open.Count -eq 1 -and $open[0].document -eq $W17[2] -and @($o2 | Where-Object { $_.id -eq $o[0].id -and $_.afhandeling -match '^gesloten door het script' }).Count -eq 1) (($o2 | ConvertTo-Json -Compress) + ' ' + (Show $rv))

# (9) A price row of the old text form (no price in it) with an Afhandeling is the same row when its question names the price: it is renamed, no twin.
$c9 = New-Chain 'TS83-PRO' 'offerte' 100000 @(,@(150000)) $regel60
Close-Chain $c9
[void](Invoke-Report 'TS83-PRO')
$pr = @(Get-Prijs 'TS83-PRO')
[void](Invoke-Bulk "UPDATE fouten SET wat_er_staat = 'Nieuwe offerteversie wijzigt de prijs: 1.1 Sloopwerk', afhandeling = 'oud akkoord' WHERE id = $($pr[0].id);")
[void](Invoke-Report 'TS83-PRO')
$pr2 = @(Get-Prijs 'TS83-PRO')
Test-That 'EXP-18 price Vermoeden: an old-form row for the same price keeps its Afhandeling (renamed, no twin)' ($pr.Count -eq 1 -and $pr2.Count -eq 1 -and $pr2[0].id -eq $pr[0].id -and $pr2[0].wat_er_staat -match 'naar 1500,00' -and $pr2[0].afhandeling -eq 'oud akkoord') ($pr2 | ConvertTo-Json -Compress)

# (10) The price close step looks at each Document: two chains of one Project with the same Post name and the same new price; when the
# second chain gets another price, its old row is closed even though the first chain still has a row with that text.
$q1 = New-Chain 'TS84-PRO' 'offerte' 100000 @(,@(150000)) $regel60
$q2 = New-Chain 'TS84-PRO' 'offerte' 100000 @(,@(150000)) $regel60
Close-Chain $q1; Close-Chain $q2
[void](Invoke-Report 'TS84-PRO')
$before = @(Get-Prijs 'TS84-PRO')
$Q2c = New-Fp
[void](New-Offerte 'TS84-PRO' $Q2c 160000)
Join-Post 'posten' (Get-RowId 'TS84-PRO' $Q2c) $q2.post
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', @($q2.v)[-1], '-Nieuw', $Q2c))
[void](Invoke-Report 'TS84-PRO')
$after = @(Get-Prijs 'TS84-PRO')
$openNow = @($after | Where-Object { -not $_.afhandeling })
Test-That 'EXP-18 price Vermoeden: the close step is per Document (the old 1500,00 row of chain 2 closes though chain 1 still has one with that text)' ($before.Count -eq 2 -and $after.Count -eq 3 -and $openNow.Count -eq 2 -and @($after | Where-Object { $_.afhandeling -match '^gesloten door het script' }).Count -eq 1) (($before | ConvertTo-Json -Compress) + ' || ' + ($after | ConvertTo-Json -Compress))

# (11) A stated share that its amount does not back (t52: 50% stated, 46,98 charged; then 90%, 866,77, on a Post of 913,75): the amounts add up to the
# price, so the line rows carry it and the sum raises no row of its own.
$p18 = 'TS85-PRO'; New-Proj $p18
$A18 = New-Fp; [void](New-Offerte $p18 $A18 91375); $pa18 = Get-RowId $p18 $A18
Add-Vord $p18 (New-Fp) '1' 5000 4698 $pa18; Add-Vord $p18 (New-Fp) '2' 9000 86677 $pa18
[void](Invoke-Report $p18)
# TASK-95: and no line row either: the amounts 46,98 + 866,77 are the Post, so nothing is wrong (run t67-r4, Fout 63 and 64).
Test-That 'EXP-18 dedupe (TASK-95): lines whose stated share the amount does not back (amounts add up to the price) raise no sum row and no line row' (@(Get-Over $p18).Count -eq 0 -and @(Get-Afwijking $p18).Count -eq 0) (Get-Fouten $p18 | ConvertTo-Json -Compress)

# ---- TASK-94 (EXP-10, EXP-18): the open total rows of the script on a Document that is set Vervangen. The check never looks at a Vervangen
# Document again, so nothing closed them (run t67-r4, Fout 33, 34, 35). Marking a Document Vervangen closes them, but never a finding:
# the row stays found on the version that counts (a row of its own there, which the closing text names), and a row stays open when that
# version is not read yet. The Expert's rows, a Zeker row and a row somebody answered or handled stay open.
$p94 = 'TS94-PRO'; New-Proj $p94
function New-Gap94([string]$fp, [int]$printed) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Parket`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plint eik`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL VLOEREN`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": $printed } ] }"
}
function New-Doc94([string]$fp, [int]$printed, [string]$kopie = '') {
    $a = @('-Project', $p94, '-Vingerafdruk', $fp); if ($kopie) { $a += @('-Kopie', $kopie) }
    [void](Invoke-Werkmap 'document' $a)
    if ($printed -gt 0) {
        $script:n++
        $path = Join-Path $base "lezing-$($script:n).json"
        [IO.File]::WriteAllText($path, (New-Gap94 $fp $printed), (New-Object Text.UTF8Encoding $false))
        $r = Invoke-Werkmap 'opslaan' @('-Bestand', $path, '-TeltNietOp')
        if ($r.code -ne 0) { "setup opslaan failed: $(Show $r)" }
    }
}
function Get-Totaal94([string]$fp) { return @(Get-Fouten $p94 | Where-Object { $_.document -eq $fp -and ([string]$_.wat_er_staat).StartsWith('Groepstotaal klopt niet met zijn regels:', [StringComparison]::Ordinal) }) }
function Get-Doc94([string]$fp) { return @(Get-Fouten $p94 | Where-Object { $_.document -eq $fp }) }
$O1 = New-Fp; $N1 = New-Fp; $O2 = New-Fp; $N2 = New-Fp; $O3 = New-Fp; $N3 = New-Fp; $O4 = New-Fp; $O5 = New-Fp; $N5 = New-Fp; $O6 = New-Fp; $M6 = New-Fp; $X6 = New-Fp
# O1 and N1 print the same total that its lines do not add up to (200,00 against 150,00); O2 and N2: N2 prints 150,00 (fixed); O3 is
# replaced by N3 that is not read; O4 has the rows of the Expert; O5 has a row that the user handled; O6 -> M6 -> X6 is a chain.
foreach ($pair in @(@($O1, 20000), @($N1, 20000), @($O2, 20000), @($N2, 15000), @($O3, 20000), @($O4, 20000), @($O5, 20000), @($N5, 20000), @($O6, 20000), @($M6, 20000), @($X6, 20000))) { New-Doc94 $pair[0] $pair[1] }
New-Doc94 $N3 0
$fe = Invoke-Werkmap 'fout' @('-Vingerafdruk', $O4, '-Pagina', '1', '-WatErStaat', 'Parket prijs te hoog', '-Bedrag', '1234', '-Waarom', 'x')
$fv = Invoke-Werkmap 'fout' @('-Vingerafdruk', $O4, '-Pagina', '1', '-WatErStaat', 'Plint eik is dubbel gerekend', '-Bedrag', '777', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Dubbel?')
Test-That 'EXP-10 EXP-18 TASK-94 setup: the Expert stores a Zeker and a Vermoeden Fout on Document O4' ($fe.code -eq 0 -and $fv.code -eq 0) "$(Show $fe) $(Show $fv)"
[void](Invoke-Report $p94)
$row5 = @(Get-Totaal94 $O5)
$h = Invoke-Werkmap 'afhandeling' @('-Fout', [string]$row5[0].id, '-Afhandeling', 'de klant rekent het na', '-Door', 'gebruiker')
Test-That 'EXP-10 EXP-18 TASK-94 setup: every Document holds one open script row of 50,00; the row of O5 is handled by the user' ($h.code -eq 0 -and @(@($O1, $N1, $O2, $O3, $O4, $O6, $M6, $X6) | Where-Object { $r = @(Get-Totaal94 $_); $r.Count -eq 1 -and -not $r[0].afhandeling -and $r[0].bedrag_cent -eq 5000 }).Count -eq 8 -and @(Get-Totaal94 $N2).Count -eq 0) "$(Show $h) $((Get-Fouten $p94) | ConvertTo-Json -Compress)"
$vr = @(
    (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $O1, '-Nieuw', $N1)), (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $O2, '-Nieuw', $N2)),
    (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $O3, '-Nieuw', $N3)), (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $O4, '-Nieuw', $N1)),
    (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $O5, '-Nieuw', $N5)), (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $O6, '-Nieuw', $M6)),
    (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $M6, '-Nieuw', $X6)))
Test-That 'EXP-10 EXP-18 TASK-94 setup: the Documents are set Vervangen' (@($vr | Where-Object { $_.code -ne 0 }).Count -eq 0) (Show ($vr | Where-Object { $_.code -ne 0 } | Select-Object -First 1))
# AC1 (no report run in between): the open script row on the replaced Document is closed by the verb.
$c1 = @(Get-Totaal94 $O1); $rn1 = @(Get-Totaal94 $N1)
Test-That 'EXP-10 EXP-18 TASK-94 AC1 vervangen closes the open script row on the replaced Document, and names the same finding that stays open on the version that counts' (
    $c1.Count -eq 1 -and $c1[0].afhandeling -match "^gesloten door het script: .*Fout $($rn1[0].id)\b" -and $rn1.Count -eq 1 -and -not $rn1[0].afhandeling -and $rn1[0].bedrag_cent -eq 5000) (($c1 + $rn1) | ConvertTo-Json -Compress)
$c2 = @(Get-Totaal94 $O2)
Test-That 'EXP-10 EXP-18 TASK-94 AC1 a finding that the version that counts does not have (its total is right) is closed, with that reason' (
    $c2.Count -eq 1 -and $c2[0].afhandeling -match '^gesloten door het script: .*geen rij van deze soort' -and @(Get-Totaal94 $N2).Count -eq 0) ($c2 | ConvertTo-Json -Compress)
$c6 = @(Get-Totaal94 $O6); $rm6 = @(Get-Totaal94 $M6); $rx6 = @(Get-Totaal94 $X6)
Test-That 'EXP-10 EXP-18 TASK-94 AC1 a chain (O6 by M6 by X6): both replaced rows close, the one of M6 names the row on the version that counts (X6), which stays open' (
    $c6.Count -eq 1 -and $c6[0].afhandeling -match "^gesloten door het script: .*dezelfde bevinding staat als Fout $($rm6[0].id)," -and $rm6.Count -eq 1 -and $rm6[0].afhandeling -match "^gesloten door het script: .*Fout $($rx6[0].id)\b" -and -not $rx6[0].afhandeling) (($c6 + $rm6 + $rx6) | ConvertTo-Json -Compress)
# Never hide: the version that counts is not read, so nobody has checked the finding there; the row stays open.
$c3 = @(Get-Totaal94 $O3)
Test-That 'EXP-10 EXP-18 TASK-94 never hide: the row stays open when the version that counts is not read yet' ($c3.Count -eq 1 -and -not $c3[0].afhandeling) ($c3 | ConvertTo-Json -Compress)
# AC2: the rows of the Expert (Zeker and Vermoeden) stay open; the row of the user's Afhandeling keeps it.
$d4 = @(Get-Doc94 $O4); $e4 = @($d4 | Where-Object { $_.wat_er_staat -in @('Parket prijs te hoog', 'Plint eik is dubbel gerekend') })
Test-That 'EXP-10 EXP-18 TASK-94 AC2 the Fouten that the Expert stored by hand stay open (not closed) on the replaced Document' (
    $e4.Count -eq 2 -and @($e4 | Where-Object { $_.afhandeling }).Count -eq 0 -and @(Get-Totaal94 $O4)[0].afhandeling -match '^gesloten door het script') ($d4 | ConvertTo-Json -Compress)
$h5 = @(Get-Totaal94 $O5)
Test-That 'EXP-10 EXP-18 TASK-94 a row that the user handled keeps his Afhandeling' ($h5.Count -eq 1 -and $h5[0].afhandeling -match 'de klant rekent het na' -and $h5[0].afhandeling -notmatch '^gesloten door het script') ($h5 | ConvertTo-Json -Compress)
# Again with the report: nothing changes (no second row, no reopened row).
$before94 = (Get-Fouten $p94 | ConvertTo-Json -Compress -Depth 5)
[void](Invoke-Report $p94)
Test-That 'EXP-10 EXP-18 TASK-94 a report run after it leaves the closed rows closed and stores no new row for a Vervangen Document' ((Get-Fouten $p94 | ConvertTo-Json -Compress -Depth 5) -eq $before94) "before=$before94"
# The version that counts is read later: its own row is stored by the report, and the row on the replaced Document, left open until then, closes.
New-Doc94 $N3 20000
[void](Invoke-Report $p94)
$c3b = @(Get-Totaal94 $O3); $rn3 = @(Get-Totaal94 $N3)
Test-That 'EXP-10 EXP-18 TASK-94 the row left open on the replaced Document closes once the version that counts is read, and holds the same finding' ($rn3.Count -eq 1 -and -not $rn3[0].afhandeling -and $c3b.Count -eq 1 -and $c3b[0].afhandeling -match "^gesloten door het script: .*Fout $($rn3[0].id)\b") (($c3b + $rn3) | ConvertTo-Json -Compress)
# Undo (by hand in the database: no verb undoes vervangen): the Document counts again, and the closed row opens again by itself.
[void](Invoke-Bulk "UPDATE documenten SET staat = 'actief', vervangen_door_id = NULL, vervangen_op = NULL WHERE vingerafdruk = '$O1';")
[void](Invoke-Report $p94)
$u1 = @(Get-Totaal94 $O1)
Test-That 'EXP-10 EXP-18 TASK-94 undo: a Document that counts again gets its closed script row back (open)' ($u1.Count -eq 1 -and -not $u1[0].afhandeling -and $u1[0].id -eq $c1[0].id) ($u1 | ConvertTo-Json -Compress)

# Review fixes: the version that counts prints another total and still has its own gap: the old row must not say that version has no
# such finding; it names the row there (same kind: prefix, label, page) and says the printed total differs. The file name with a non-ASCII
# letter survives. The count in the verb output is for this Document only.
$O7 = New-Fp; $N7 = New-Fp
$eAcute = [string][char]0xE9
New-Doc94 $O7 20000
New-Doc94 $N7 21000 ("Offertes\2025-01-05 - Offerte {0}{0}n.pdf" -f $eAcute)
[void](Invoke-Report $p94)
$r7 = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $O7, '-Nieuw', $N7)
$c7 = @(Get-Totaal94 $O7); $rn7 = @(Get-Totaal94 $N7)
Test-That 'EXP-10 EXP-18 TASK-94 review: the new version prints another total and has its own gap: the old row names that row and does not claim the version has no such finding' (
    $r7.code -eq 0 -and $c7.Count -eq 1 -and $rn7.Count -eq 1 -and -not $rn7[0].afhandeling -and $c7[0].afhandeling -match "als Fout $($rn7[0].id), die voor die versie geldt" -and $c7[0].afhandeling -match 'ander gedrukt totaal' -and
    $c7[0].afhandeling -notmatch 'geen rij van deze soort|heeft deze bevinding niet') "$(Show $r7) $(($c7 + $rn7) | ConvertTo-Json -Compress)"
Test-That 'EXP-10 EXP-18 TASK-94 review: the file name of the version that counts keeps its non-ASCII letters in the closing text' ($c7[0].afhandeling -match "Offerte $eAcute$($eAcute)n\.pdf") ($c7 | ConvertTo-Json -Compress)
Test-That 'EXP-10 EXP-18 TASK-94 review: the verb output counts the rows closed on this Document (1), and says where it closed them' ($r7.out -match 'oude Document: 1 gesloten') (Show $r7)

[void][IO.Directory]::Delete($base, $true)
if ($fail -gt 0) { "$fail failed"; exit 1 }
'all passed'
