# Tests the calculator, the size counter and the never-charged list in scripts\assistent.ps1 of the expertise plugin at
# seam S2 (EXP-03, EXP-06, EXP-14, EXP-15, DLG-01, XLS-04, DB-01, DB-04): a made-up work folder. Every value here is
# made up; no dossier data. Expected amounts are worked out by hand in the comments, never by the script's own steps.
# Rounding rule under test: each amount is rounded to whole cents once, half away from zero; a share of a line is
# rounded per line; Korting and VAT are rounded once per rate, over the sum of the rounded lines of that rate.
# Windows PowerShell 5.1 compatible; ASCII only.
# sqlite3.exe: the pinned official tool, found through ASSISTENT_SQLITE3 (default: the test data tools folder).
param([string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1'))
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) {
    "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3 to the pinned sqlite3.exe (see plugins\assistent-expertise\sqlite3.json)"
    exit 1
}
# The long form of the temp folder: an 8.3 name (with ~) is no full path for the script, so it would refuse it.
Add-Type -Namespace TestRekenen -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestRekenen.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('rekenen-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
[void][IO.Directory]::CreateDirectory($w)

function Invoke-Assistent([string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Script`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode }
}
function Invoke-Werkmap([string]$verb, [string[]]$rest = @()) { return Invoke-Assistent (@($verb, '-Werkmap', $w) + $rest) }
function Show([hashtable]$r) { return "code=$($r.code) out=$($r.out) err=$($r.err)" }
# TASK-44: a result of more than 24000 characters is in a file whose path the screen names; read that file then.
function Get-Json([hashtable]$r) {
    if ($r.code -ne 0) { return $null }
    $text = $r.out
    $m = [regex]::Match($text, "volledige uitvoer staat in '([^']+)'")
    if ($m.Success) { $text = [IO.File]::ReadAllText($m.Groups[1].Value, [Text.Encoding]::UTF8) }
    try { return $text | ConvertFrom-Json } catch { return $null }
}

[void](Invoke-Werkmap 'aanmaken')

# ---- EXP-03: reken, the calculator for one amount
# 25,25 x 50% = 12,625: half a cent rounds away from zero, to 12,63; -25,25 x 50% to -12,63.
$r = Invoke-Werkmap 'reken' @('-Bedrag', '2525', '-Aandeel', '5000')
Test-That 'EXP-03 reken: a share in whole cents, half a cent away from zero' ((Get-Json $r).uitkomst_cent -eq 1263) (Show $r)
$r = Invoke-Werkmap 'reken' @('-Bedrag', '-2525', '-Aandeel', '5000')
Test-That 'EXP-03 reken: a negative share rounds away from zero too' ((Get-Json $r).uitkomst_cent -eq -1263) (Show $r)
# 100,00 + 250,50 - 30,25 = 320,25.
$r = Invoke-Werkmap 'reken' @('-Bedrag', '10000;25050; -3025')
Test-That 'EXP-03 reken: a sum of amounts in whole cents' ((Get-Json $r).uitkomst_cent -eq 32025) (Show $r)
$r = Invoke-Werkmap 'reken' @('-Bedrag', '10,5')
Test-That 'EXP-03 reken: an amount that is no whole number of cents is refused' ($r.code -eq 1 -and $r.out -match 'geen geheel getal') (Show $r)
$r = Invoke-Werkmap 'reken' @('-Bedrag', '12.50')
Test-That 'EXP-03 reken: a decimal amount is refused' ($r.code -eq 1 -and $r.out -match 'geen geheel getal') (Show $r)

# ---- EXP-15: the coordination fee share comes from the Project's row, never assumed
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', 'TS16-PRO'))
$r = Invoke-Werkmap 'reken' @('-Bedrag', '1000000', '-Project', 'TS16-PRO')
Test-That 'EXP-15 reken: without a stored coordinatiefee the calculator refuses and says to ask once' ($r.code -eq 1 -and $r.out -match 'coordinatiefee' -and $r.out -match 'eenmaal') (Show $r)
[void](Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS16-PRO', '-Aandeel', '275', '-Telt', 'alles behalve de studie'))
# 2,75% of 12.345,67 = 339,505925, so 339,51.
$r = Invoke-Werkmap 'reken' @('-Bedrag', '1234567', '-Project', 'TS16-PRO')
Test-That 'EXP-15 reken: the coordinatiefee share of the Project, in whole cents' ((Get-Json $r).uitkomst_cent -eq 33951 -and (Get-Json $r).aandeel_bp -eq 275) (Show $r)
$r = Invoke-Werkmap 'reken' @('-Bedrag', '1234567', '-Project', 'TS16-PRO', '-Aandeel', '300')
Test-That 'EXP-15 reken: a share and a Project fee together are refused (one share only)' ($r.code -eq 1) (Show $r)

# ---- EXP-03, EXP-06, XLS-04, DB-04: totalen, the sums of a Project from its stored lines
$n = 0
function Save-Lezing([string]$json, [string[]]$extra = @()) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' (@('-Bestand', $path) + $extra)
}
function Get-Totalen { return Get-Json (Invoke-Werkmap 'totalen' @('-Project', 'TS16-PRO')) }
function Get-Doc($t, [string]$fp) { return @($t.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0] }
function Get-Rate($doc, $bp) { return @($doc.btw | Where-Object { $_.btw_bp -eq $bp })[0] }
$fpO = 'a1' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS16-PRO', '-Vingerafdruk', $fpO))
# An Offerte. At 6% with 5% Korting: 1.000,00 + 333,33 + 0,10 + 0,10 - 50,00 (minwerk) = 1.283,53; Korting 5% of that
# sum = 64,1765, so 64,18 (per line it would be 50,00 + 16,67 + 0,01 + 0,01 - 2,50 = 64,19); after Korting 1.219,35;
# VAT 6% = 73,161, so 73,16. At 21%: meerwerk 120,00, VAT 25,20. A Niet meegeteld option of 999,99 counts nowhere.
# Bruto 1.403,53; Korting 64,18; excl. 1.339,35; VAT 98,36; incl. 1.437,71.
$offerte = @"
{ "vingerafdruk": "$fpO",
  "posten": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Sloopwerk", "prijs_cent": 100000, "btw_bp": 600, "korting_bp": 500 },
    { "pagina": 1, "nummer": "1.2", "tekst": "Muur", "prijs_cent": 33333, "btw_bp": 600, "korting_bp": 500 },
    { "pagina": 1, "nummer": "1.3", "tekst": "Schroef", "prijs_cent": 10, "btw_bp": 600, "korting_bp": 500 },
    { "pagina": 1, "nummer": "1.4", "tekst": "Plug", "prijs_cent": 10, "btw_bp": 600, "korting_bp": 500 },
    { "pagina": 2, "nummer": "2.1", "tekst": "Optie dakraam", "prijs_cent": 99999, "btw_bp": 600, "korting_bp": 500, "meegeteld": false, "waarom_niet": "optie, vervangen door 2.2" },
    { "pagina": 2, "nummer": "3.1", "tekst": "Extra stopcontact", "prijs_cent": 12000, "btw_bp": 2100, "soort": "meerwerk" },
    { "pagina": 2, "nummer": "3.2", "tekst": "Geen plint", "prijs_cent": 5000, "btw_bp": 600, "korting_bp": 500, "soort": "minwerk" } ] }
"@
$r = Save-Lezing $offerte
Test-That 'setup: the made-up Offerte is stored' ($r.code -eq 0) (Show $r)
$t = Get-Totalen
$d = Get-Doc $t $fpO
Test-That 'EXP-03 totalen: bruto of a Document, minwerk taken off' ($d.bruto_cent -eq 140353) "$($d | ConvertTo-Json -Compress -Depth 5)"
Test-That 'EXP-03 totalen: Korting once per rate over the sum, not per line' ($d.korting_cent -eq 6418)
Test-That 'EXP-03 totalen: excl. after Korting' ($d.excl_cent -eq 133935)
Test-That 'EXP-03 totalen: VAT per rate, after Korting' ((Get-Rate $d 600).btw_cent -eq 7316 -and (Get-Rate $d 2100).btw_cent -eq 2520 -and (Get-Rate $d 600).basis_cent -eq 121935)
Test-That 'EXP-03 totalen: VAT and incl. of the Document' ($d.btw_cent -eq 9836 -and $d.incl_cent -eq 143771)
Test-That 'EXP-03 totalen: meer- en minwerk apart' ($d.meerwerk_cent -eq 12000 -and $d.minwerk_cent -eq -5000)
$nm = @($d.niet_meegeteld)
Test-That 'EXP-06, XLS-04 totalen: a Niet meegeteld Post is in no total, listed with its reason' ($nm.Count -eq 1 -and $nm[0].bedrag_cent -eq 99999 -and $nm[0].waarom_niet -match 'optie')

# Vorderingen. Vordering 1: Sloopwerk 60% of 1.000,00 = 600,00; Muur 33,33% of 333,33 = 111,098889, printed 111,10;
# a Korting line -35,56; Stopcontact 100% = 120,00 at 21%. At 6%: 600,00 + 111,10 - 35,56 = 675,54, VAT 40,5324, so
# 40,53; at 21%: VAT 25,20. Excl. 795,54; VAT 65,73; incl. 861,27. Vordering 2: Sloopwerk 40% = 400,00.
# Vordering 9, Vervangen by Vordering 2: Muur 50% = 166,67; it counts for no Post.
$fpV1 = 'b1' * 32; $fpV2 = 'b2' * 32; $fpV9 = 'b9' * 32; $fpX = 'c1' * 32
foreach ($fp in @($fpV1, $fpV2, $fpV9, $fpX)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS16-PRO', '-Vingerafdruk', $fp)) }
function New-Vordering([string]$fp, [int]$nummer, [string]$regels) {
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"vordering`": { `"project`": `"TS16-PRO`", `"nummer`": $nummer, `"regels`": [ $regels ] } }"
}
$r1 = New-Vordering $fpV1 1 (@(
    '{ "nummer": "1.1", "tekst": "Sloopwerk", "aandeel_bp": 6000, "bedrag_cent": 60000, "btw_bp": 600 }',
    '{ "nummer": "1.2", "tekst": "Muur", "aandeel_bp": 3333, "bedrag_cent": 11110, "btw_bp": 600 }',
    '{ "tekst": "Korting", "bedrag_cent": -3556, "btw_bp": 600 }',
    '{ "nummer": "3.1", "tekst": "Extra stopcontact", "aandeel_bp": 10000, "bedrag_cent": 12000, "btw_bp": 2100 }') -join ', ')
$r2 = New-Vordering $fpV2 2 '{ "nummer": "1.1", "tekst": "Sloopwerk", "aandeel_bp": 4000, "bedrag_cent": 40000, "btw_bp": 600 }'
$r9 = New-Vordering $fpV9 9 '{ "nummer": "1.2", "tekst": "Muur", "aandeel_bp": 5000, "bedrag_cent": 16667, "btw_bp": 600 }'
# A Document with a line whose VAT rate is not known.
$rX = Save-Lezing "{ `"vingerafdruk`": `"$fpX`", `"posten`": [ { `"tekst`": `"Huur container`", `"prijs_cent`": 25000 } ] }"
Test-That 'setup: the made-up Vorderingen are stored' (($r1.code + $r2.code + $r9.code + $rX.code) -eq 0) "$(Show $r1) $(Show $r9) $(Show $rX)"
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpV9, '-Nieuw', $fpV2))
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS16-PRO'))
function Get-Id([string]$fp, [string]$nummer) {
    $doc = @($wv.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0]
    $rows = if ($doc.vordering) { @($doc.vordering.regels) } else { @($doc.posten) }
    return [string](@($rows | Where-Object { $_.nummer -eq $nummer })[0].id)
}
$post11 = Get-Id $fpO '1.1'; $post12 = Get-Id $fpO '1.2'; $post31 = Get-Id $fpO '3.1'
foreach ($pair in @(@($fpV1, '1.1', $post11), @($fpV1, '1.2', $post12), @($fpV1, '3.1', $post31), @($fpV2, '1.1', $post11), @($fpV9, '1.2', $post12))) {
    $k = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $pair[0] $pair[1]), '-Post', $pair[2], '-Door', 'Claude')
    if ($k.code -ne 0) { "setup koppel failed: $(Show $k)" }
}
$t = Get-Totalen
$v1 = @($t.vorderingen | Where-Object { $_.nummer -eq 1 })[0]
Test-That 'EXP-03 totalen: a Vordering in whole cents, VAT per rate' ($v1.excl_cent -eq 79554 -and $v1.btw_cent -eq 6573 -and $v1.incl_cent -eq 86127) "$($v1 | ConvertTo-Json -Compress -Depth 5)"
$muur = @($v1.regels | Where-Object { $_.nummer -eq '1.2' })[0]
Test-That 'EXP-03 totalen: the share of a line is the linked Post price x the share, rounded per line' ($muur.berekend_cent -eq 11110 -and $muur.verschil_cent -eq 0)
$p11 = @($t.posten | Where-Object { [string]$_.id -eq $post11 })[0]
$p12 = @($t.posten | Where-Object { [string]$_.id -eq $post12 })[0]
Test-That 'EXP-03 totalen: shares of a Post add up over the Vorderingen (60% + 40% = 100%)' ($p11.aangerekend_bp -eq 10000 -and $p11.aangerekend_cent -eq 100000 -and $p11.rest_cent -eq 0) "$($p11 | ConvertTo-Json -Compress -Depth 5)"
Test-That 'EXP-03 totalen: a Vervangen Vordering charges no Post' ($p12.aangerekend_bp -eq 3333 -and $p12.aangerekend_cent -eq 11110 -and $p12.rest_cent -eq 22223) "$($p12 | ConvertTo-Json -Compress -Depth 5)"
$x = Get-Doc $t $fpX
Test-That 'EXP-03 totalen: a line without a VAT rate leaves VAT and incl. empty (never guessed)' ($x.excl_cent -eq 25000 -and $null -eq $x.btw_cent -and $null -eq $x.incl_cent) "$($x | ConvertTo-Json -Compress -Depth 5)"

# DB-04: the user corrects the price of Muur to 300,00. At 6%: 1.000,00 + 300,00 + 0,20 - 50,00 = 1.250,20; Korting
# 62,51; after Korting 1.187,69; VAT 71,2614, so 71,26; with 21%: excl. 1.307,69, VAT 96,46, incl. 1.404,15.
# Vordering 1, Muur: 33,33% of 300,00 = 99,99, printed 111,10, so 11,11 too much. Post Muur: 300,00 - 111,10 = 188,90.
[void](Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', $post12, '-Veld', 'prijs_cent', '-Waarde', '30000', '-Reden', 'prijs volgens mail'))
$t = Get-Totalen
$d = Get-Doc $t $fpO
Test-That 'DB-04 totalen: the user''s Correctie wins in the Document totals' ($d.excl_cent -eq 130769 -and $d.btw_cent -eq 9646 -and $d.incl_cent -eq 140415) "$($d | ConvertTo-Json -Compress -Depth 5)"
$v1 = @($t.vorderingen | Where-Object { $_.nummer -eq 1 })[0]
$muur = @($v1.regels | Where-Object { $_.nummer -eq '1.2' })[0]
$p12 = @($t.posten | Where-Object { [string]$_.id -eq $post12 })[0]
Test-That 'DB-04 totalen: the Correctie wins in the share of a line and the rest of a Post' ($muur.berekend_cent -eq 9999 -and $muur.verschil_cent -eq 1111 -and $p12.rest_cent -eq 18890) "$($muur | ConvertTo-Json -Compress)"

# ---- EXP-14: nooitaangerekend, the Posten of a signed Offerte still at 0% in every Vordering 12 months on
$fpS = 'd1' * 32; $fpT = 'd2' * 32; $fpV3 = 'b3' * 32; $fpV8 = 'b8' * 32
foreach ($fp in @($fpS, $fpT, $fpV3, $fpV8)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS16-PRO', '-Vingerafdruk', $fp)) }
$rs = Save-Lezing @"
{ "vingerafdruk": "$fpS",
  "posten": [
    { "nummer": "4.1", "tekst": "Kroonrand zink", "prijs_cent": 50000, "btw_bp": 600 },
    { "nummer": "4.2", "tekst": "Goot", "prijs_cent": 30000, "btw_bp": 600 },
    { "nummer": "4.3", "tekst": "Dakraam", "prijs_cent": 80000, "btw_bp": 600 },
    { "nummer": "4.4", "tekst": "Optie zonnepaneel", "prijs_cent": 90000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optie" },
    { "nummer": "4.5", "tekst": "Geen schouw", "prijs_cent": 20000, "btw_bp": 600, "soort": "minwerk" },
    { "nummer": "4.6", "tekst": "Paneel", "prijs_cent": 10000, "btw_bp": 600 },
    { "nummer": "4.7", "tekst": "Sloopwerk (zie offerte 1)", "prijs_cent": 100000, "btw_bp": 600 } ] }
"@
$rt = Save-Lezing "{ `"vingerafdruk`": `"$fpT`", `"posten`": [ { `"nummer`": `"5.1`", `"tekst`": `"Trap`", `"prijs_cent`": 40000, `"btw_bp`": 600 } ] }"
# Vordering 3: Goot at 0%, Dakraam 50%. Vordering 8, Vervangen by Vordering 3: Paneel 100%.
$r3 = New-Vordering $fpV3 3 (@('{ "nummer": "4.2", "tekst": "Goot", "aandeel_bp": 0, "bedrag_cent": 0, "btw_bp": 600 }',
    '{ "nummer": "4.3", "tekst": "Dakraam", "aandeel_bp": 5000, "bedrag_cent": 40000, "btw_bp": 600 }') -join ', ')
$r8 = New-Vordering $fpV8 8 '{ "nummer": "4.6", "tekst": "Paneel", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 }'
Test-That 'setup: the signed Offertes and their Vorderingen are stored' (($rs.code + $rt.code + $r3.code + $r8.code) -eq 0) "$(Show $rs) $(Show $r3)"
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpV8, '-Nieuw', $fpV3))
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS16-PRO'))
foreach ($pair in @(@($fpV3, '4.2', (Get-Id $fpS '4.2')), @($fpV3, '4.3', (Get-Id $fpS '4.3')), @($fpV8, '4.6', (Get-Id $fpS '4.6')))) {
    $k = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $pair[0] $pair[1]), '-Post', $pair[2], '-Door', 'Claude')
    if ($k.code -ne 0) { "setup koppel failed: $(Show $k)" }
}
# 4.7 counts as Sloopwerk of the first Offerte, which Vorderingen 1 and 2 charged.
$k = Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-Id $fpS '4.7'), '-Post', $post11, '-Door', 'gebruiker')
if ($k.code -ne 0) { "setup koppel failed: $(Show $k)" }
$today = Get-Date
$signed = $today.AddMonths(-13).ToString('yyyy-MM-dd')
function Get-Nooit([string]$fp, [string]$datum) { return Invoke-Werkmap 'nooitaangerekend' @('-Vingerafdruk', $fp, '-Datum', $datum) }
$r = Get-Nooit $fpS $signed
$list = @((Get-Json $r).posten | Where-Object { $_ })
$names = @($list | ForEach-Object { $_.nummer }) -join ','
Test-That 'EXP-14 nooitaangerekend: a Post at 0% in every Vordering 12 months after the signature is listed' ($names -match '(^|,)4\.1(,|$)' -and $names -match '(^|,)4\.2(,|$)') "$names; $(Show $r)"
$kroon = @($list | Where-Object { $_.nummer -eq '4.1' })[0]
Test-That 'EXP-14 nooitaangerekend: listed as nooit aangerekend, a point to ask, with its amount' ($kroon.staat -eq 'nooit aangerekend' -and $kroon.prijs_cent -eq 50000 -and $r.out -notmatch '"Fout"|"fout"') (Show $r)
Test-That 'EXP-14 nooitaangerekend: a Post charged in a Vordering is not listed' ($names -notmatch '4\.3') $names
Test-That 'EXP-14 nooitaangerekend: a Post that counts as a charged Post of another Offerte is not listed' ($names -notmatch '4\.7') $names
Test-That 'EXP-14 nooitaangerekend: a Niet meegeteld Post and a minwerk Post are not listed' ($names -notmatch '4\.4|4\.5') $names
Test-That 'EXP-14 nooitaangerekend: a charge only in a Vervangen Vordering does not count' ($names -match '4\.6') $names
Test-That 'EXP-14 nooitaangerekend: exactly the never-charged Posten' ($names -eq '4.1,4.2,4.6') $names
# Signed on the 15th of last month (a day every month has): from the same day one year later, on any test day.
$recent = (Get-Date -Day 15).AddMonths(-1)
$expectedFrom = '{0:0000}-{1:00}-15' -f ($recent.Year + 1), $recent.Month
$r = Get-Nooit $fpT $recent.ToString('yyyy-MM-dd')
Test-That 'EXP-14 nooitaangerekend: signed less than 12 months ago lists nothing yet, and says from when' (@((Get-Json $r).posten | Where-Object { $_ }).Count -eq 0 -and (Get-Json $r).vanaf -eq $expectedFrom) "$expectedFrom; $(Show $r)"
$r = Get-Nooit $fpT $today.AddMonths(-12).ToString('yyyy-MM-dd')
Test-That 'EXP-14 nooitaangerekend: exactly 12 months after the signature it lists' (@((Get-Json $r).posten | Where-Object { $_ }).Count -eq 1) (Show $r)
$r = Get-Nooit $fpT '2025-13-01'
Test-That 'EXP-14 nooitaangerekend: a date that does not exist is refused' ($r.code -eq 1) (Show $r)
$r = Get-Nooit $fpT ''
Test-That 'EXP-14 nooitaangerekend: without the signature date it refuses' ($r.code -eq 1 -and $r.out -match 'Datum') (Show $r)
$r = Get-Nooit $fpV3 $signed
Test-That 'EXP-14 nooitaangerekend: a Vordering is no Offerte' ($r.code -eq 1) (Show $r)
# DB-04: the user says Goot was charged 20% in Vordering 3 after all; then it is no longer listed.
[void](Invoke-Werkmap 'correctie' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpV3 '4.2'), '-Veld', 'aandeel_bp', '-Waarde', '2000', '-Reden', 'volgens de gebruiker'))
$names = @((Get-Json (Get-Nooit $fpS $signed)).posten | Where-Object { $_ } | ForEach-Object { $_.nummer }) -join ','
Test-That 'DB-04 nooitaangerekend: a Correctie on a share wins' ($names -eq '4.1,4.6') $names

# ---- TASK-37, EXP-06, EXP-14: a Niet meegeteld Post is never listed; an Offerte charged as one lump line is not listed
# Post by Post; an Offerte that a lump line covers only in part, or a Post never charged in an Offerte charged in part, is.
# Summary offer fpSm: HVAC 1.234,00 (charged at 50% by Vordering 10), Dak 600,00 (charged by Vordering 11), Groot 90.000,00
# (charged by Vordering 12). Offerte fpH: Posten 20,00 + 30,00 + 50,00 + 1.134,00 (a alternative-offer 1.614,00 is Niet meegeteld) = 1.234,00: covered
# by the HVAC lump. Offerte fpP: the same kind of lump, but 1.614,00 is wrongly counted too; its printed Excl. btw total is 833,33,
# which the summary line Net 833,33 (charged) equals. Offerte fpJ: 300,00 + 600,00 = 900,00: no lump has that price, so both are listed,
# and its alternative-offer Niet meegeteld Post (1.614,00) is not. Offerte fpKk: 410,00 charged line by line + 370,00 never charged.
$fpSm = '71' * 32; $fpH = '72' * 32; $fpP = '73' * 32; $fpJ = '74' * 32; $fpKk = '75' * 32; $fpL1 = '76' * 32; $fpL2 = '77' * 32; $fpL3 = '78' * 32; $fpL4 = '79' * 32
# The file name of an Offerte is the second link of a lump: a word of the lump Post's text must be in it.
$fpN = '7a' * 32; $fpR = '7b' * 32; $fpP2 = '7c' * 32; $fpP3 = '7d' * 32; $fpL5 = '7e' * 32
$kopie = @{ $fpH = 'Offerte HVAC.pdf'; $fpP = 'Offerte Net A.pdf'; $fpJ = 'Offerte Dakwerken.pdf'; $fpKk = 'Offerte Vloeren.pdf'
    $fpN = 'Offerte Tuin.pdf'; $fpR = 'Offerte Renovatie.pdf'; $fpP2 = 'Offerte Net B.pdf'; $fpP3 = 'Offerte Net C.pdf' }
foreach ($fp in @($fpSm, $fpH, $fpP, $fpJ, $fpKk, $fpL1, $fpL2, $fpL3, $fpL4, $fpN, $fpR, $fpP2, $fpP3, $fpL5)) {
    $args2 = @('-Project', 'TS16-PRO', '-Vingerafdruk', $fp); if ($kopie.ContainsKey($fp)) { $args2 += @('-Kopie', "Offertes\$($kopie[$fp])") }
    [void](Invoke-Werkmap 'document' $args2)
}
$alt = '{ "nummer": "9.9", "tekst": "Sanitaire toestellen volgens alternatief offerte A", "prijs_cent": 161400, "btw_bp": 600, "meegeteld": false, "waarom_niet": "alternatief, niet gekozen" }'
$rSm = Save-Lezing "{ `"vingerafdruk`": `"$fpSm`", `"posten`": [ { `"nummer`": `"S1`", `"tekst`": `"HVAC`", `"prijs_cent`": 123400, `"btw_bp`": 600 }, { `"nummer`": `"S2`", `"tekst`": `"Dak`", `"prijs_cent`": 60000, `"btw_bp`": 600 }, { `"nummer`": `"S3`", `"tekst`": `"Groot`", `"prijs_cent`": 9000000, `"btw_bp`": 600 }, { `"nummer`": `"S4`", `"tekst`": `"Net`", `"prijs_cent`": 83333, `"btw_bp`": 600 }, { `"nummer`": `"S5`", `"tekst`": `"Renovatie`", `"prijs_cent`": 40000, `"btw_bp`": 2100 } ] }"
$rH = Save-Lezing "{ `"vingerafdruk`": `"$fpH`", `"posten`": [ { `"nummer`": `"H1`", `"tekst`": `"Leiding`", `"prijs_cent`": 2000, `"btw_bp`": 600 }, { `"nummer`": `"H2`", `"tekst`": `"Tapkraan`", `"prijs_cent`": 3000, `"btw_bp`": 600 }, { `"nummer`": `"H3`", `"tekst`": `"Ketel`", `"prijs_cent`": 5000, `"btw_bp`": 600 }, { `"nummer`": `"H4`", `"tekst`": `"Boiler`", `"prijs_cent`": 113400, `"btw_bp`": 600 }, $alt ] }"
$rP = Save-Lezing "{ `"vingerafdruk`": `"$fpP`", `"posten`": [ { `"nummer`": `"P1`", `"tekst`": `"Pomp`", `"prijs_cent`": 20000, `"btw_bp`": 600 }, { `"nummer`": `"P2`", `"tekst`": `"Put`", `"prijs_cent`": 33333, `"btw_bp`": 600 }, { `"nummer`": `"P3`", `"tekst`": `"Filter`", `"prijs_cent`": 30000, `"btw_bp`": 600 }, { `"nummer`": `"P4`", `"tekst`": `"Sanitaire toestellen volgens alternatief offerte A`", `"prijs_cent`": 161400, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 83333 } ] }" @('-TeltNietOp')
$rJ = Save-Lezing "{ `"vingerafdruk`": `"$fpJ`", `"posten`": [ { `"nummer`": `"J1`", `"tekst`": `"Dakrand`", `"prijs_cent`": 30000, `"btw_bp`": 600 }, { `"nummer`": `"J2`", `"tekst`": `"Pannen`", `"prijs_cent`": 60000, `"btw_bp`": 600 }, $alt ] }"
$rK = Save-Lezing "{ `"vingerafdruk`": `"$fpKk`", `"posten`": [ { `"nummer`": `"K1`", `"tekst`": `"Vloer`", `"prijs_cent`": 41000, `"btw_bp`": 600 }, { `"nummer`": `"K2`", `"tekst`": `"Plint`", `"prijs_cent`": 37000, `"btw_bp`": 600 } ] }"
# Offerte fpN has the price of the HVAC lump (1.234,00) but not its name. Offerte fpR has 6% Posten (600,00) and 21% Posten (400,00)
# and printed rows for the 21% block, a group and the whole (1.000,00): the Renovatie lump of 400,00 equals only the 21% block.
# Offertes fpP2 and fpP3 print their total as "Totaal exclusief btw" and "Totaal (excl. btw)" (833,33, the Net lump).
$rN = Save-Lezing "{ `"vingerafdruk`": `"$fpN`", `"posten`": [ { `"nummer`": `"N1`", `"tekst`": `"Terras`", `"prijs_cent`": 20000, `"btw_bp`": 600 }, { `"nummer`": `"N2`", `"tekst`": `"Tuinhuis`", `"prijs_cent`": 103400, `"btw_bp`": 600 } ] }"
$rR = Save-Lezing "{ `"vingerafdruk`": `"$fpR`", `"posten`": [ { `"nummer`": `"R1`", `"tekst`": `"Muren`", `"prijs_cent`": 60000, `"btw_bp`": 600 }, { `"nummer`": `"R2`", `"tekst`": `"Ramen`", `"prijs_cent`": 40000, `"btw_bp`": 2100 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Excl. btw 21,00% BTW`", `"gedrukt_cent`": 40000 }, { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"postgroep`": `"A`", `"gedrukt_cent`": 40000 }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 100000 } ] }" @('-TeltNietOp')
$rP2 = Save-Lezing "{ `"vingerafdruk`": `"$fpP2`", `"posten`": [ { `"nummer`": `"Q1`", `"tekst`": `"Pomp`", `"prijs_cent`": 200000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal exclusief btw`", `"gedrukt_cent`": 83333 } ] }" @('-TeltNietOp')
$rP3 = Save-Lezing "{ `"vingerafdruk`": `"$fpP3`", `"posten`": [ { `"nummer`": `"Q2`", `"tekst`": `"Pomp`", `"prijs_cent`": 200000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal (excl. btw)`", `"gedrukt_cent`": 83333 } ] }" @('-TeltNietOp')
$rV13 = New-Vordering $fpL5 13 '{ "nummer": "S5", "tekst": "Renovatie", "aandeel_bp": 10000, "bedrag_cent": 40000, "btw_bp": 2100 }'
$rV10 = New-Vordering $fpL1 10 '{ "nummer": "S1", "tekst": "Nieuwe installatie", "aandeel_bp": 5000, "bedrag_cent": 61700, "btw_bp": 600 }'
$rV11 = New-Vordering $fpL2 11 '{ "nummer": "S2", "tekst": "Dak", "aandeel_bp": 5000, "bedrag_cent": 30000, "btw_bp": 600 }'
$rV12 = New-Vordering $fpL3 12 (@('{ "nummer": "S3", "tekst": "Groot", "aandeel_bp": 100, "bedrag_cent": 90000, "btw_bp": 600 }',
    '{ "nummer": "S4", "tekst": "Net", "aandeel_bp": 5000, "bedrag_cent": 41667, "btw_bp": 600 }',
    '{ "nummer": "K1", "tekst": "Vloer", "aandeel_bp": 10000, "bedrag_cent": 41000, "btw_bp": 600 }') -join ', ')
Test-That 'setup: the lump Offertes and their Vorderingen are stored' (($rSm.code + $rH.code + $rP.code + $rJ.code + $rK.code + $rV10.code + $rV11.code + $rV12.code + $rN.code + $rR.code + $rP2.code + $rP3.code + $rV13.code) -eq 0) "$(Show $rSm) $(Show $rH) $(Show $rP) $(Show $rJ) $(Show $rK) $(Show $rV12) $(Show $rN) $(Show $rR) $(Show $rP2) $(Show $rP3) $(Show $rV13)"
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS16-PRO'))
foreach ($pair in @(@($fpL1, 'S1', (Get-Id $fpSm 'S1')), @($fpL2, 'S2', (Get-Id $fpSm 'S2')), @($fpL3, 'S3', (Get-Id $fpSm 'S3')), @($fpL3, 'S4', (Get-Id $fpSm 'S4')), @($fpL3, 'K1', (Get-Id $fpKk 'K1')), @($fpL5, 'S5', (Get-Id $fpSm 'S5')))) {
    $k = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $pair[0] $pair[1]), '-Post', $pair[2], '-Door', 'Claude')
    if ($k.code -ne 0) { "setup koppel failed: $(Show $k)" }
}
function Get-NooitNames([string]$fp) { return (@((Get-Json (Get-Nooit $fp $signed)).posten | Where-Object { $_ } | ForEach-Object { $_.nummer }) -join ',') }
$names = Get-NooitNames $fpH
Test-That 'EXP-14 nooitaangerekend: an Offerte that Vorderingen charge as one lump line is not listed Post by Post' ($names -eq '') $names
$lumpJson = Get-Json (Get-Nooit $fpH $signed)
Test-That 'EXP-14 nooitaangerekend: the lump says which Post covers the Offerte, and counts its Posten as charged' ($lumpJson.samengevat.tekst -eq 'HVAC' -and $lumpJson.geteld -eq 4 -and $lumpJson.aangerekend -eq 4) (Show (Get-Nooit $fpH $signed))
$names = Get-NooitNames $fpP
Test-That 'EXP-14 nooitaangerekend: the printed Excl. btw total of the Offerte counts as its total for the lump' ($names -eq '') $names
$names = Get-NooitNames $fpJ
Test-That 'EXP-14 nooitaangerekend: a lump line that charges only part of an Offerte, or is for another one, hides no Post' ($names -match '(^|,)J1(,|$)' -and $names -match '(^|,)J2(,|$)') $names
Test-That 'EXP-06 nooitaangerekend: a Niet meegeteld Post (alternative 1.614,00) is never listed' ($names -notmatch '9\.9' -and $names -eq 'J1,J2') $names
$names = Get-NooitNames $fpKk
Test-That 'EXP-14 nooitaangerekend: a Post never charged in an Offerte charged in part is still listed' ($names -eq 'K2') $names
$names = Get-NooitNames $fpN
Test-That 'EXP-14 nooitaangerekend: a lump of the same price but another name covers nothing (the name is the second link)' ($names -eq 'N1,N2') $names
$names = Get-NooitNames $fpR
Test-That 'EXP-14 nooitaangerekend: a rate row, a group row and the 21% block are no Offerte total: a lump equal to the 21% block hides nothing' ($names -eq 'R1,R2') $names
$names = Get-NooitNames $fpP2
Test-That 'EXP-14 nooitaangerekend: the total "Totaal exclusief btw" counts for a lump' ($names -eq '') $names
$names = Get-NooitNames $fpP3
Test-That 'EXP-14 nooitaangerekend: the total "Totaal (excl. btw)" counts for a lump' ($names -eq '') $names

# ---- DLG-01: tel, the number of Documenten and pages of a job, and chat or helper
$latin = [Text.Encoding]::GetEncoding(28591)
$job = Join-Path $base 'job'
[void][IO.Directory]::CreateDirectory($job)
# A plain PDF: Catalog, one Pages node, $pages Page objects; an outline with /Count 99 must not count.
function New-PlainPdf([string]$name, [int]$pages) {
    $s = "%PDF-1.4`n1 0 obj`n<< /Type /Catalog /Pages 2 0 R /Outlines 3 0 R >>`nendobj`n"
    $kids = @(1..$pages | ForEach-Object { "$($_ + 3) 0 R" }) -join ' '
    $s += "2 0 obj`n<< /Type /Pages /Kids [ $kids ] /Count $pages >>`nendobj`n3 0 obj`n<< /Type /Outlines /Count 99 >>`nendobj`n"
    foreach ($i in 1..$pages) { $s += "$($i + 3) 0 obj`n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] >>`nendobj`n" }
    $s += "trailer`n<< /Root 1 0 R >>`n%%EOF`n"
    $path = Join-Path $job $name
    [IO.File]::WriteAllBytes($path, $latin.GetBytes($s))
    return $path
}
# A PDF 1.5 whose Catalog, page tree (two levels: 10 + 15 pages) and Pages sit compressed in one object stream, so no
# page shows in the plain bytes.
function New-PackedPdf([string]$name) {
    # String keys: an [int] key on an ordered dictionary is a position, not a name.
    $objs = [ordered]@{ '1' = '<< /Type /Catalog /Pages 2 0 R >>'; '2' = '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 25 >>' }
    $objs['3'] = '<< /Type /Pages /Parent 2 0 R /Kids [' + (@(5..14 | ForEach-Object { "$_ 0 R" }) -join ' ') + '] /Count 10 >>'
    $objs['4'] = '<< /Type /Pages /Parent 2 0 R /Kids [' + (@(15..29 | ForEach-Object { "$_ 0 R" }) -join ' ') + '] /Count 15 >>'
    foreach ($i in 5..29) { $objs["$i"] = "<</Type/Page/Parent $(if ($i -le 14) { 3 } else { 4 }) 0 R>>" }
    $header = ''; $body = ''
    foreach ($k in $objs.Keys) { $header += "$k $($body.Length) "; $body += $objs[$k] + "`n" }
    $plain = $latin.GetBytes($header + $body)
    $ms = New-Object IO.MemoryStream
    $ms.WriteByte(0x78); $ms.WriteByte(0x9C)
    $z = New-Object IO.Compression.DeflateStream $ms, ([IO.Compression.CompressionMode]::Compress), $true
    $z.Write($plain, 0, $plain.Length); $z.Close()
    $packed = $ms.ToArray()
    $head = $latin.GetBytes("%PDF-1.5`n%" + [char]0xE2 + [char]0xE3 + "`n30 0 obj`n<< /Type /ObjStm /N $($objs.Count) /First $($header.Length) /Filter /FlateDecode /Length $($packed.Length) >>`nstream`r`n")
    $tail = $latin.GetBytes("`r`nendstream`nendobj`ntrailer`n<< /Root 1 0 R >>`n%%EOF`n")
    $path = Join-Path $job $name
    [IO.File]::WriteAllBytes($path, [byte[]]($head + $packed + $tail))
    return $path
}
function New-Bytes([string]$name, [string]$text) { $path = Join-Path $job $name; [IO.File]::WriteAllBytes($path, $latin.GetBytes($text)); return $path }
function Invoke-Tel([string[]]$paths) {
    $list = Join-Path $base ('tel-' + [guid]::NewGuid().ToString('N') + '.txt')
    [IO.File]::WriteAllText($list, ($paths -join "`r`n"), (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'tel' @('-Bestand', $list)
}
function Get-Pages($t, [string]$path) { return @($t.bestanden | Where-Object { $_.pad -eq $path })[0].paginas }

$plain3 = New-PlainPdf 'drie.pdf' 3
$packed = New-PackedPdf 'gepakt.pdf'
# An incremental update: page tree object 2 again, now with a third page.
$grown = New-PlainPdf 'gegroeid.pdf' 2
[IO.File]::AppendAllText($grown, "2 0 obj`n<< /Type /Pages /Kids [ 4 0 R 5 0 R 9 0 R ] /Count 3 >>`nendobj`n9 0 obj`n<< /Type /Page /Parent 2 0 R >>`nendobj`ntrailer`n<< /Root 1 0 R /Prev 0 >>`n%%EOF`n", $latin)
$t = Get-Json (Invoke-Tel @($plain3, $packed, $grown))
Test-That 'DLG-01 tel: pages of a plain PDF (an outline count is no page count)' ((Get-Pages $t $plain3) -eq 3) "$($t | ConvertTo-Json -Compress -Depth 4)"
Test-That 'DLG-01 tel: pages of a PDF whose page tree is compressed in an object stream' ((Get-Pages $t $packed) -eq 25)
Test-That 'DLG-01 tel: pages of a PDF after an incremental update (the last version counts)' ((Get-Pages $t $grown) -eq 3)
Test-That 'DLG-01 tel: the number of Documenten and pages of the job' ($t.documenten -eq 3 -and $t.paginas -eq 31)

# The line: more than 5 Documenten or more than 20 pages is a helper, else the chat. A photo is one page.
$six = @(1..3 | ForEach-Object { New-PlainPdf "zes-$_.pdf" 6 })
$photos = @(1..3 | ForEach-Object { New-Bytes "foto-$_.jpg" ([string][char]0xFF + [char]0xD8 + [char]0xFF + 'made-up') })
$t = Get-Json (Invoke-Tel ($six + $photos[0..1]))
Test-That 'DLG-01 tel: 5 Documenten and 20 pages stay in the chat' ($t.documenten -eq 5 -and $t.paginas -eq 20 -and $t.advies -eq 'chat') "$($t | ConvertTo-Json -Compress -Depth 4)"
$t = Get-Json (Invoke-Tel ($six + $photos))
Test-That 'DLG-01 tel: 6 Documenten go to a helper' ($t.documenten -eq 6 -and $t.paginas -eq 21 -and $t.advies -eq 'helper') "$($t | ConvertTo-Json -Compress -Depth 4)"
$big = New-PlainPdf 'groot.pdf' 21
$t = Get-Json (Invoke-Tel @($big))
Test-That 'DLG-01 tel: 21 pages in one Document go to a helper' ($t.documenten -eq 1 -and $t.paginas -eq 21 -and $t.advies -eq 'helper') "$($t | ConvertTo-Json -Compress -Depth 4)"
$broken = New-Bytes 'stuk.pdf' "%PDF-1.7`nnothing here`n"
$fake = New-Bytes 'geen.pdf' 'just text'
$t = Get-Json (Invoke-Tel @($plain3, $broken, $fake))
Test-That 'DLG-01 tel: a PDF whose pages cannot be counted is unknown, and the job goes to a helper' ($null -eq (Get-Pages $t $broken) -and $null -eq (Get-Pages $t $fake) -and $t.onbekend -eq 2 -and $t.advies -eq 'helper') "$($t | ConvertTo-Json -Compress -Depth 4)"
# An object stream whose data is no deflate data, and a PDF that another program holds locked: both unknown.
$badPack = New-Bytes 'kapot-gepakt.pdf' ("%PDF-1.5`n1 0 obj`n<< /Type /ObjStm /N 2 /First 8 /Filter /FlateDecode /Length 12 >>`nstream`r`n" + [char]0xFF + [char]0xFF + "no deflate here`r`nendstream`nendobj`n%%EOF`n")
$lockedPdf = New-PlainPdf 'op-slot.pdf' 2
$lockedPhoto = New-Bytes 'op-slot.jpg' 'made-up'
$lock1 = New-Object IO.FileStream $lockedPdf, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::None)
$lock2 = New-Object IO.FileStream $lockedPhoto, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::None)
try { $t = Get-Json (Invoke-Tel @($badPack, $lockedPdf, $lockedPhoto)) } finally { $lock1.Dispose(); $lock2.Dispose() }
Test-That 'DLG-01 tel: a broken object stream and a locked PDF are unknown; a locked photo is one page' ($null -eq (Get-Pages $t $badPack) -and $null -eq (Get-Pages $t $lockedPdf) -and
    (Get-Pages $t $lockedPhoto) -eq 1 -and $t.advies -eq 'helper') "$($t | ConvertTo-Json -Compress -Depth 4)"
$r = Invoke-Tel @($plain3, (Join-Path $job 'bestaat-niet.pdf'))
Test-That 'DLG-01 tel: a missing file is refused, naming it' ($r.code -eq 1 -and $r.out -match 'bestaat-niet\.pdf') (Show $r)
$r = Invoke-Tel @('\\server\share\x.pdf')
Test-That 'DLG-01 tel: a network path is refused' ($r.code -eq 1) (Show $r)
$before = [IO.File]::ReadAllBytes($packed)
[void](Invoke-Tel @($packed))
Test-That 'DLG-01 tel: the files stay unchanged' ([Convert]::ToBase64String($before) -eq [Convert]::ToBase64String([IO.File]::ReadAllBytes($packed)))
# A file with 50.000 times "1 0 obj " and no endobj: the object search gives up fast; pages unknown, so a helper.
$slow = New-Bytes 'traag.pdf' ("%PDF-1.4`n" + ('1 0 obj ' * 50000))
$clock = [Diagnostics.Stopwatch]::StartNew()
$t = Get-Json (Invoke-Tel @($slow))
$clock.Stop()
Test-That 'DLG-01 tel: a PDF that makes the object search slow is unknown within seconds' ($null -eq (Get-Pages $t $slow) -and $t.advies -eq 'helper' -and $clock.Elapsed.TotalSeconds -lt 30) "$([int]$clock.Elapsed.TotalSeconds) s; $($t | ConvertTo-Json -Compress -Depth 4)"
# Word, Excel and other files that are no PDF or photo: their pages are unknown, so a helper.
$word = New-Bytes 'brief.docx' 'PK made-up'
$sheet = New-Bytes 'lijst.xlsx' 'PK made-up'
$t = Get-Json (Invoke-Tel @($plain3, $word, $sheet))
Test-That 'DLG-01 tel: a Word or Excel file has unknown pages, and the job goes to a helper' ($null -eq (Get-Pages $t $word) -and $null -eq (Get-Pages $t $sheet) -and $t.onbekend -eq 2 -and $t.paginas -eq 3 -and $t.advies -eq 'helper') "$($t | ConvertTo-Json -Compress -Depth 4)"

# ---- review fix round 1
# EXP-03: a share below 0 is refused; above 100% it is computed, with a warning the user must hear.
$r = Invoke-Werkmap 'reken' @('-Bedrag', '10000', '-Aandeel', '-1')
Test-That 'EXP-03 reken: a share below 0 is refused' ($r.code -eq 1) (Show $r)
# 1.234,50 x 125% = 1.543,125, so 1.543,13.
$j = Get-Json (Invoke-Werkmap 'reken' @('-Bedrag', '123450', '-Aandeel', '12500'))
Test-That 'EXP-03 reken: a share above 100% is computed and carries a warning' ($j.uitkomst_cent -eq 154313 -and $j.let_op -eq 'meer dan 100%') "$($j | ConvertTo-Json -Compress)"
$j = Get-Json (Invoke-Werkmap 'reken' @('-Bedrag', '123450', '-Aandeel', '10000'))
Test-That 'EXP-03 reken: exactly 100% carries no warning' ($j.uitkomst_cent -eq 123450 -and $null -eq $j.let_op) "$($j | ConvertTo-Json -Compress)"
# EXP-03: price x quantity. 3.150,00 x 0,37 = 1.165,50; 10,01 x 0,5 = 5,005, so 5,01; -10,01 x 0,5 = -5,01;
# 12,34 x 1,125 = 13,8825, so 13,88.
function Get-Aantal([string]$bedrag, [string]$aantal) { return Invoke-Werkmap 'reken' @('-Bedrag', $bedrag, '-Aantal', $aantal) }
$got = @((Get-Json (Get-Aantal '315000' '0.37')).uitkomst_cent, (Get-Json (Get-Aantal '1001' '0.5')).uitkomst_cent,
    (Get-Json (Get-Aantal '-1001' '0.5')).uitkomst_cent, (Get-Json (Get-Aantal '1234' '1.125')).uitkomst_cent) -join ' '
Test-That 'EXP-03 reken: price x quantity in whole cents, rounded once, half away from zero' ($got -eq '116550 501 -501 1388') $got
$bad = @(@('315000', '0,37'), @('315000', '0.3705'), @('315000', '0'), @('315000', '-1'), @('315000', '1e2'), @('315000', '.5'))
$refused = @($bad | Where-Object { (Get-Aantal $_[0] $_[1]).code -eq 1 }).Count
Test-That 'EXP-03 reken: a quantity with a comma, more than 3 decimals, 0 or less, or no plain number is refused' ($refused -eq $bad.Count) "$refused of $($bad.Count) refused"
$r = Invoke-Werkmap 'reken' @('-Bedrag', '315000', '-Aantal', '0.37', '-Aandeel', '5000')
Test-That 'EXP-03 reken: -Aantal and -Aandeel together are refused' ($r.code -eq 1) (Show $r)

# DB-10, EXP-03, EXP-14: a Vordering line counts as Post B of a trade Offerte; then B is linked on to Post A of the
# summary Offerte. That would leave the charge on B, two levels below A: koppel refuses it.
$fpA = 'e1' * 32; $fpB = 'e2' * 32; $fpV4 = 'b4' * 32
foreach ($fp in @($fpA, $fpB, $fpV4)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS16-PRO', '-Vingerafdruk', $fp)) }
$ra = Save-Lezing "{ `"vingerafdruk`": `"$fpA`", `"posten`": [ { `"nummer`": `"6.1`", `"tekst`": `"Gevel`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }"
$rb = Save-Lezing "{ `"vingerafdruk`": `"$fpB`", `"posten`": [ { `"nummer`": `"6.1`", `"tekst`": `"Gevel`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }"
$r4 = New-Vordering $fpV4 4 '{ "nummer": "6.1", "tekst": "Gevel", "aandeel_bp": 5000, "bedrag_cent": 50000, "btw_bp": 600 }'
Test-That 'setup: the chain probe is stored' (($ra.code + $rb.code + $r4.code) -eq 0) "$(Show $ra) $(Show $r4)"
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS16-PRO'))
$postA = Get-Id $fpA '6.1'; $postB = Get-Id $fpB '6.1'
$k = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpV4 '6.1'), '-Post', $postB, '-Door', 'Claude')
Test-That 'setup: the Vordering line counts as Post B' ($k.code -eq 0) (Show $k)
$k = Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', $postB, '-Post', $postA, '-Door', 'Claude')
Test-That 'DB-10 koppel: a Post that Vordering lines count as is not linked on to another Post' ($k.code -eq 1 -and $k.out -match 'koppel eerst') (Show $k)
# A database from before this check may hold such a chain (written here straight into the file): the charge still
# lands on the top Post A, and neither Offerte lists Gevel as never charged.
$chain = & $env:ASSISTENT_SQLITE3 (Join-Path $w 'assistent.db') "UPDATE posten SET post_id = $postA, gekoppeld_door = 'Claude' WHERE id = $postB; SELECT changes();"
Test-That 'setup: an old chain is in the database' ("$chain".Trim() -eq '1') "$chain"
$t = Get-Totalen
$pa = @($t.posten | Where-Object { [string]$_.id -eq $postA })[0]
Test-That 'EXP-03 totalen: a charge on a Post that counts as another lands on the top Post' ($pa.aangerekend_bp -eq 5000 -and $pa.aangerekend_cent -eq 50000) "$($pa | ConvertTo-Json -Compress -Depth 5)"
$na = @((Get-Json (Get-Nooit $fpA $signed)).posten | Where-Object { $_ }).Count
$nb = @((Get-Json (Get-Nooit $fpB $signed)).posten | Where-Object { $_ }).Count
Test-That 'EXP-14 nooitaangerekend: a charge through an old chain counts for both Offertes (by the chain, not by a lump)' ($na -eq 0 -and $nb -eq 0 -and -not (Get-Json (Get-Nooit $fpA $signed)).samengevat -and -not (Get-Json (Get-Nooit $fpB $signed)).samengevat) "A $na, B $nb"

# EXP-03: the Posten of a Vervangen Offerte leave the per-Post sums; only the current Offerte's Posten count.
$fpQ1 = 'f1' * 32; $fpQ2 = 'f2' * 32
foreach ($fp in @($fpQ1, $fpQ2)) {
    [void](Invoke-Werkmap 'document' @('-Project', 'TS16-PRO', '-Vingerafdruk', $fp))
    [void](Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"nummer`": `"7.1`", `"tekst`": `"Dakgoot`", `"prijs_cent`": 20000, `"btw_bp`": 600 } ] }")
}
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpQ1, '-Nieuw', $fpQ2))
$t = Get-Totalen
$docsOf = @($t.posten | Where-Object { $_.tekst -eq 'Dakgoot' } | ForEach-Object { $_.document })
Test-That 'EXP-03 totalen: a Post of a Vervangen Offerte is left out of the per-Post sums' ($docsOf.Count -eq 1 -and $docsOf[0] -eq $fpQ2) ($docsOf -join ', ')

# ---- EXP-06, DB-04: a Vorderingsregel that its Vordering prints but leaves out of its own total is Niet meegeteld
# Offerte: Post 8.1 Kraan 500,00. Vordering 5: Tegels 100,00 (counted) and Kraan 100% = 500,00, Niet meegeteld.
# Counted: excl. 100,00; VAT 6% 6,00; incl. 106,00. The Kraan line charges no Post: Kraan stays 0% and 500,00 open.
$fpK = 'f3' * 32; $fpV5 = 'b5' * 32
foreach ($fp in @($fpK, $fpV5)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS16-PRO', '-Vingerafdruk', $fp)) }
$rk = Save-Lezing "{ `"vingerafdruk`": `"$fpK`", `"posten`": [ { `"nummer`": `"8.1`", `"tekst`": `"Kraan`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }"
$r5 = New-Vordering $fpV5 5 (@('{ "nummer": "8.0", "tekst": "Tegels", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 }',
    '{ "nummer": "8.1", "tekst": "Kraan", "aandeel_bp": 10000, "bedrag_cent": 50000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "niet in het totaal van de Vordering" }') -join ', ')
Test-That 'setup: a Vordering with a Niet meegeteld line is stored' (($rk.code + $r5.code) -eq 0) "$(Show $rk) $(Show $r5)"
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS16-PRO'))
$kraanRegel = @(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpV5 })[0].vordering.regels | Where-Object { $_.nummer -eq '8.1' })[0]
Test-That 'EXP-06 waarden: a Vorderingsregel shows Niet meegeteld with its reason' ($kraanRegel.meegeteld -eq $false -and $kraanRegel.waarom_niet -eq 'niet in het totaal van de Vordering') "$($kraanRegel | ConvertTo-Json -Compress -Depth 4)"
$k = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpV5 '8.1'), '-Post', (Get-Id $fpK '8.1'), '-Door', 'Claude')
if ($k.code -ne 0) { "setup koppel failed: $(Show $k)" }
$t = Get-Totalen
$v5 = @($t.vorderingen | Where-Object { $_.nummer -eq 5 })[0]
Test-That 'EXP-06 totalen: a Niet meegeteld Vorderingsregel is in no total of its Vordering' ($v5.excl_cent -eq 10000 -and $v5.btw_cent -eq 600 -and $v5.incl_cent -eq 10600) "$($v5 | ConvertTo-Json -Compress -Depth 5)"
$kraanClaim = @($v5.regels | Where-Object { $_.nummer -eq '8.1' })[0]
Test-That 'EXP-06 totalen: a Niet meegeteld Vorderingsregel gets no computed share and no difference' ($kraanClaim.meegeteld -eq $false -and $null -eq $kraanClaim.berekend_cent -and $null -eq $kraanClaim.verschil_cent -and $kraanClaim.bedrag_cent -eq 50000) "$($kraanClaim | ConvertTo-Json -Compress)"
$d5 = Get-Doc $t $fpV5
$nm5 = @($d5.niet_meegeteld)
Test-That 'EXP-06 totalen: the Document lists the Niet meegeteld Vorderingsregel with its reason' ($d5.excl_cent -eq 10000 -and $nm5.Count -eq 1 -and $nm5[0].bedrag_cent -eq 50000 -and $nm5[0].waarom_niet -eq 'niet in het totaal van de Vordering') "$($d5 | ConvertTo-Json -Compress -Depth 5)"
$kraan = @($t.posten | Where-Object { $_.tekst -eq 'Kraan' })[0]
Test-That 'EXP-06 totalen: a Niet meegeteld Vorderingsregel charges no Post' ($kraan.aangerekend_bp -eq 0 -and $kraan.aangerekend_cent -eq 0 -and $kraan.rest_cent -eq 50000) "$($kraan | ConvertTo-Json -Compress -Depth 5)"
$names = @((Get-Json (Get-Nooit $fpK $signed)).posten | Where-Object { $_ } | ForEach-Object { $_.nummer }) -join ','
Test-That 'EXP-14 nooitaangerekend: a Post charged only by a Niet meegeteld line is never charged' ($names -eq '8.1') $names

[void][IO.Directory]::Delete($base, $true)
if ($fail -gt 0) { "$fail failed"; exit 1 }
'all passed'
