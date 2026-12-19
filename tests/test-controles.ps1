# Tests the checks and the user's decisions in scripts\assistent.ps1 of the expertise plugin at seam S2 (LZR-03,
# DB-04, DB-05, DB-06, DB-09, DB-10, XLS-05): the database in a made-up work folder. Every value here is made up; no
# dossier data. Expected amounts are worked out by hand in the comments. Windows PowerShell 5.1 compatible; ASCII only.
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
$e = [char]0x00E9
# The long form of the temp folder: an 8.3 name (with ~) is no full path for the script, so it would refuse it.
Add-Type -Namespace TestControles -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestControles.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('controles-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base "werkmap caf$e"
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
$n = 0
function Save-Lezing([string]$json, [string[]]$extra = @()) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' (@('-Bestand', $path) + $extra)
}
# A JSON list as a PowerShell list (Windows PowerShell 5.1 hands a JSON array on as one object).
function ConvertFrom-JsonList([string]$json) { $o = $json | ConvertFrom-Json; return @($o | ForEach-Object { $_ }) }
function Get-Leesstaat([string]$fp) { return [string]((Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fp)).out | ConvertFrom-Json).leesstaat }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', 'TS15-PRO'))
$fpA = 'a1' * 32; $fpB = 'b2' * 32; $fpS = 'c3' * 32; $fpV = 'd4' * 32
foreach ($fp in @($fpA, $fpB, $fpS, $fpV)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS15-PRO', '-Vingerafdruk', $fp)) }

# ---- LZR-03: the lines are added up against the printed totals before storing
# Page 1: 100,00 + 40,00 = 140,00, but the printed subtotal says 150,00: a gap of 10,00 on page 1.
$gap = @"
{ "vingerafdruk": "$fpA",
  "posten": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Afbraak", "prijs_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "1.2", "tekst": "Stopcontact", "prijs_cent": 4000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Subtotaal", "gedrukt_cent": 15000 } ] }
"@
$r = Save-Lezing $gap
Test-That 'LZR-03 lines that do not add up are refused, with the gap per page' ($r.code -eq 1 -and $r.out -match 'telt niet op' -and $r.out -match 'pagina 1' -and $r.out -match 'verschil 1000\b') (Show $r)
Test-That 'LZR-03 a refused lezing stores nothing' ((Get-Leesstaat $fpA) -eq 'niet gelezen') (Get-Leesstaat $fpA)
$r = Save-Lezing $gap @('-TeltNietOp')
Test-That 'LZR-03 the second try stores the lines with the mark telt niet op' ($r.code -eq 0 -and (Get-Leesstaat $fpA) -eq 'telt niet op' -and $r.out -match 'verschil 1000\b') (Show $r)
# Page 1: 100,00 + 50,00 = 150,00 (a page subtotal). Page 2: 200,00 with 10% Korting = 180,00; the whole Document
# excl. VAT 150,00 + 180,00 = 330,00; VAT 6% of 330,00 = 19,80; incl. VAT 349,80. A Niet meegeteld option (999,99)
# and a minwerk line (-30,00 on page 3, so 300,00 excl., 18,00 VAT, 318,00 incl.) as last page.
$telt = @"
{ "vingerafdruk": "$fpA",
  "posten": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Afbraak", "prijs_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "1.2", "tekst": "Stopcontact", "prijs_cent": 5000, "btw_bp": 600 },
    { "pagina": 2, "nummer": "2.1", "tekst": "Tegels caf$e", "prijs_cent": 20000, "btw_bp": 600, "korting_bp": 1000 },
    { "pagina": 2, "nummer": "2.2", "tekst": "Optie dakraam", "prijs_cent": 99999, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optie" },
    { "pagina": 3, "nummer": "3.1", "tekst": "Geen plint", "prijs_cent": 3000, "btw_bp": 600, "soort": "minwerk" } ],
  "totalen": [ { "pagina": 1, "label": "Subtotaal", "gedrukt_cent": 15000 },
    { "pagina": 2, "label": "Totaal excl. btw", "gedrukt_cent": 33000 },
    { "pagina": 2, "label": "Btw 6%", "gedrukt_cent": 1980 },
    { "pagina": 2, "label": "Totaal incl. btw", "gedrukt_cent": 34980 },
    { "pagina": 3, "label": "Te betalen", "gedrukt_cent": 31800 } ] }
"@
$r = Save-Lezing $telt
Test-That 'LZR-03 lines that add up (page, running total, Korting, VAT, minwerk, Niet meegeteld) are stored as gelezen' ($r.code -eq 0 -and (Get-Leesstaat $fpA) -eq 'gelezen') (Show $r)

# ---- DB-04: a Correctie keeps the Document's value and the user's value; the user's value wins
function Get-Waarden { $r = Invoke-Werkmap 'waarden' @('-Project', 'TS15-PRO'); if ($r.code -ne 0) { return $null }; return $r.out | ConvertFrom-Json }
function Get-Post([string]$fp, [string]$nummer) {
    $d = @((Get-Waarden).documenten | Where-Object { $_.vingerafdruk -eq $fp })
    if ($d.Count -ne 1) { return $null }
    return @($d[0].posten | Where-Object { $_.nummer -eq $nummer })[0]
}
$today = (Get-Date).ToString('yyyy-MM-dd')
$stop = Get-Post $fpA '1.2'
Test-That 'DB-04 waarden gives each line with its row id' ($null -ne $stop -and $stop.id -gt 0 -and $stop.prijs_cent -eq 5000) ($stop | ConvertTo-Json -Compress)
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', [string]$stop.id, '-Veld', 'prijs_cent', '-Waarde', '4500', '-Reden', "afgesproken op de werf caf$e")
$after = Get-Post $fpA '1.2'
$c = @($after.correcties)
Test-That 'DB-04 a Correctie is stored' ($r.code -eq 0) (Show $r)
Test-That 'DB-04 the Correctie keeps row, field, the Document value, the user value, date and reason' ($c.Count -eq 1 -and $c[0].veld -eq 'prijs_cent' -and $c[0].documentwaarde -eq 5000 -and $c[0].eigen_waarde -eq 4500 -and $c[0].datum -eq $today -and $c[0].reden -ceq "afgesproken op de werf caf$e" -and $c[0].bron -eq 'gebruiker') ($after | ConvertTo-Json -Compress -Depth 5)
Test-That 'DB-04 the user value wins in waarden' ($after.prijs_cent -eq 4500 -and $after.id -eq $stop.id) ($after | ConvertTo-Json -Compress -Depth 5)
$read = (Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fpA)).out | ConvertFrom-Json
Test-That 'DB-04 the read data of the Document stays as printed' (@($read.posten | Where-Object { $_.nummer -eq '1.2' })[0].prijs_cent -eq 5000) ($read | ConvertTo-Json -Compress -Depth 5)
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', [string]$stop.id, '-Veld', 'tekst', '-Waarde', '1', '-Reden', 'x')
Test-That 'DB-04 a field that is no amount, share or rate is refused' ($r.code -eq 1 -and $r.out -match 'Niet gedaan') (Show $r)
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', '99999', '-Veld', 'prijs_cent', '-Waarde', '1', '-Reden', 'x')
Test-That 'DB-04 a row that does not exist is refused' ($r.code -eq 1 -and $r.out -match 'Niet gedaan') (Show $r)

# ---- DB-09: a re-read never removes a decision
# The same lines in another order, one with another Voorwaarden: every line is found again by number + text + amount.
$order = $telt.Replace(
    '{ "pagina": 1, "nummer": "1.1", "tekst": "Afbraak", "prijs_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "1.2", "tekst": "Stopcontact", "prijs_cent": 5000, "btw_bp": 600 },',
    '{ "pagina": 1, "nummer": "1.2", "tekst": "Stopcontact", "prijs_cent": 5000, "btw_bp": 600, "voorwaarden": "excl. kabel" },
    { "pagina": 1, "nummer": "1.1", "tekst": "Afbraak", "prijs_cent": 10000, "btw_bp": 600 },')
$r = Save-Lezing $order
$again = Get-Post $fpA '1.2'
Test-That 'DB-09 a re-read keeps the row of an unchanged line, so its Correctie stays' ($r.code -eq 0 -and $again.id -eq $stop.id -and $again.prijs_cent -eq 4500 -and @($again.correcties).Count -eq 1 -and $again.voorwaarden -eq 'excl. kabel') ((Show $r) + ($again | ConvertTo-Json -Compress -Depth 5))
$read = (Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fpA)).out | ConvertFrom-Json
Test-That 'DB-09 the read data keeps the order of the new lezing' ((@($read.posten | ForEach-Object { $_.nummer }) -join ',') -eq '1.2,1.1,2.1,2.2,3.1') ($read | ConvertTo-Json -Compress -Depth 5)

# Link answers: a line of the Samenvattende offerte and a Vorderingsregel both count as Post 1.1 of the trade Offerte.
$samen = @"
{ "vingerafdruk": "$fpS",
  "posten": [ { "pagina": 1, "nummer": "S.1", "tekst": "Afbraak", "prijs_cent": 10000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Totaal", "gedrukt_cent": 10000 } ] }
"@
$vord = @"
{ "vingerafdruk": "$fpV",
  "vordering": { "project": "TS15-PRO", "nummer": 1, "datum": "2026-03-01",
    "regels": [ { "pagina": 1, "nummer": "1.1", "tekst": "Afbraak", "aandeel_bp": 5000, "bedrag_cent": 5000, "btw_bp": 600 } ] },
  "totalen": [ { "pagina": 1, "label": "Te betalen", "gedrukt_cent": 5300 } ] }
"@
[void](Save-Lezing $samen); [void](Save-Lezing $vord)
function Get-Regel { $d = @((Get-Waarden).documenten | Where-Object { $_.vingerafdruk -eq $fpV }); return @($d[0].vordering.regels)[0] }
$afbraak = Get-Post $fpA '1.1'; $s1 = Get-Post $fpS 'S.1'; $regel = Get-Regel
$r1 = Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string]$s1.id, '-Post', [string]$afbraak.id, '-Door', 'gebruiker')
$r2 = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$regel.id, '-Post', [string]$afbraak.id, '-Door', 'gebruiker')
Test-That 'DB-10 a line and a Vorderingsregel are linked to one Post' ($r1.code -eq 0 -and $r2.code -eq 0 -and (Get-Post $fpS 'S.1').post_id -eq $afbraak.id -and (Get-Regel).post_id -eq $afbraak.id -and (Get-Regel).gekoppeld_door -eq 'gebruiker') ((Show $r1) + (Show $r2))
foreach ($l in @($order, $samen, $vord)) { [void](Save-Lezing $l) }
Test-That 'DB-09 link answers survive a re-read of both sides' ((Get-Post $fpS 'S.1').post_id -eq $afbraak.id -and (Get-Post $fpA '1.1').id -eq $afbraak.id -and (Get-Regel).post_id -eq $afbraak.id -and (Get-Regel).id -eq $regel.id -and (Get-Regel).gekoppeld_door -eq 'gebruiker') ((Get-Regel) | ConvertTo-Json -Compress -Depth 5)
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'vorderingsregels', '-Rij', [string]$regel.id, '-Veld', 'aandeel_bp', '-Waarde', '4000', '-Reden', 'pas 40% klaar')
Test-That 'DB-04 a Correctie on a Vorderingsregel wins in waarden' ($r.code -eq 0 -and (Get-Regel).aandeel_bp -eq 4000 -and @((Get-Regel).correcties)[0].documentwaarde -eq 5000) ((Show $r) + ((Get-Regel) | ConvertTo-Json -Compress -Depth 5))
[void](Save-Lezing $vord)
Test-That 'DB-09 a re-read of the Vordering keeps the Correctie on its line' ((Get-Regel).aandeel_bp -eq 4000 -and (Get-Regel).id -eq $regel.id) ((Get-Regel) | ConvertTo-Json -Compress -Depth 5)
$r = Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string]$afbraak.id, '-Post', [string]$s1.id, '-Door', 'gebruiker')
Test-That 'DB-10 a Post that other lines count as cannot be linked on' ($r.code -eq 1 -and $r.out -match 'Niet gedaan') (Show $r)

# A re-read in which 1.1 and 1.2 read with another text: no line matches, so their decisions become questions.
$changed = $order.Replace('"tekst": "Afbraak"', '"tekst": "Afbraak keuken"').Replace('"tekst": "Stopcontact"', '"tekst": "Stopcontact dubbel"')
$oldIds = @((Get-Waarden).documenten | ForEach-Object { $_.posten } | ForEach-Object { $_.id })
$r = Save-Lezing $changed
Test-That 'DB-09 the store answer counts the questions' ($r.code -eq 0 -and $r.out -match '\b3 vraag') (Show $r)
$q = Invoke-Werkmap 'vragen' @('-Project', 'TS15-PRO')
$list = ConvertFrom-JsonList $q.out
$cq = @($list | Where-Object { $_.soort -eq 'correctie' })
$kq = @($list | Where-Object { $_.soort -eq 'koppeling' })
Test-That 'DB-09 vragen lists one question per decision without its line' ($q.code -eq 0 -and $list.Count -eq 3 -and $cq.Count -eq 1 -and $kq.Count -eq 2) (Show $q)
Test-That 'DB-09 the Correctie question names the line, both values and the reason' ($cq.Count -eq 1 -and $cq[0].correctie_id -eq $c[0].id -and $cq[0].gegevens.regel.tekst -eq 'Stopcontact' -and $cq[0].gegevens.eigen_waarde -eq 4500 -and $cq[0].gegevens.documentwaarde -eq 5000 -and $cq[0].gegevens.reden -ceq "afgesproken op de werf caf$e" -and $cq[0].vraag) ($cq | ConvertTo-Json -Compress -Depth 6)
Test-That 'DB-09 each link question names the line and the Post it counted as' ((@($kq | Where-Object { $_.gegevens.post.tekst -eq 'Afbraak' -and $_.gegevens.gekoppeld_door -eq 'gebruiker' })).Count -eq 2 -and (@($kq | ForEach-Object { $_.gegevens.regel.tekst }) -join ',') -eq 'Afbraak,Afbraak') ($kq | ConvertTo-Json -Compress -Depth 6)
$new12 = Get-Post $fpA '1.2'
$newIds = @((Get-Post $fpA '1.1').id, $new12.id)
Test-That 'DB-09 a new line never gets the row id of an earlier line, so no decision lands on it' (@($newIds | Where-Object { $oldIds -contains $_ }).Count -eq 0 -and $new12.prijs_cent -eq 5000 -and @($new12.correcties).Count -eq 0) ("old=$oldIds new=$newIds " + ($new12 | ConvertTo-Json -Compress -Depth 5))
Test-That 'DB-09 the links are not left on a wrong row' ($null -eq (Get-Post $fpS 'S.1').post_id -and $null -eq (Get-Regel).post_id) ''
$r = Invoke-Werkmap 'beantwoord' @('-Vraag', [string]$cq[0].id, '-Antwoord', 'hoort bij de nieuwe regel 1.2', '-Rij', [string]$new12.id)
$back = Get-Post $fpA '1.2'
Test-That 'DB-09 the answer links the Correctie to the line the user names' ($r.code -eq 0 -and $back.prijs_cent -eq 4500 -and @($back.correcties)[0].id -eq $c[0].id) ((Show $r) + ($back | ConvertTo-Json -Compress -Depth 5))
$list = ConvertFrom-JsonList (Invoke-Werkmap 'vragen' @('-Project', 'TS15-PRO')).out
Test-That 'DB-09 an answered question is no longer listed' ($list.Count -eq 2 -and -not ($list | Where-Object { $_.soort -eq 'correctie' })) ($list | ConvertTo-Json -Compress -Depth 6)

# ---- DB-09: a Fout found again updates the old Fout, so its Afhandeling stays
function Get-Fouten { return ConvertFrom-JsonList (Invoke-Werkmap 'fouten' @('-Project', 'TS15-PRO')).out }
function Add-Fout([string]$staat, [string]$waarom) {
    return Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpA, '-Pagina', '2', '-WatErStaat', $staat, '-Juist', '180,00', '-Bedrag', '2000', '-Waarom', $waarom)
}
$r = Add-Fout 'Tegels 200,00 met 10% korting' 'korting niet afgetrokken'
$f1 = @(Get-Fouten)
Test-That 'DB-09 a Fout is stored' ($r.code -eq 0 -and $f1.Count -eq 1 -and $f1[0].wat_er_staat -eq 'Tegels 200,00 met 10% korting' -and $null -eq $f1[0].afhandeling) ((Show $r) + ($f1 | ConvertTo-Json -Compress))
$r = Invoke-Werkmap 'afhandeling' @('-Fout', [string]$f1[0].id, '-Afhandeling', "besproken, ok caf$e")
Test-That 'DB-09 the user Afhandeling is stored' ($r.code -eq 0 -and @(Get-Fouten)[0].afhandeling -ceq "besproken, ok caf$e") (Show $r)
[void](Save-Lezing $changed)
$r = Add-Fout 'Tegels 200,00 met 10% korting' 'korting niet afgetrokken (opnieuw gevonden)'
$f2 = @(Get-Fouten)
Test-That 'DB-09 a Fout found again after a re-read keeps its row and Afhandeling' ($r.code -eq 0 -and $f2.Count -eq 1 -and $f2[0].id -eq $f1[0].id -and $f2[0].afhandeling -ceq "besproken, ok caf$e" -and $f2[0].waarom -eq 'korting niet afgetrokken (opnieuw gevonden)') ((Show $r) + ($f2 | ConvertTo-Json -Compress))

# ---- DB-06: a Correctie on a value with an open Fout settles that Fout; it makes no new Fout
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpA, '-Pagina', '3', '-WatErStaat', 'Geen plint -30,00', '-Juist', '-25,00', '-Bedrag', '500', '-Waarom', 'minwerk te hoog')
$open = @(Get-Fouten | Where-Object { $_.pagina -eq 3 })[0]
$plint = Get-Post $fpA '3.1'
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', [string]$plint.id, '-Veld', 'prijs_cent', '-Waarde', '2500', '-Reden', 'zo afgesproken', '-Fout', [string]$open.id)
$fs = @(Get-Fouten)
$settled = @($fs | Where-Object { $_.id -eq $open.id })[0]
$pc = @((Get-Post $fpA '3.1').correcties)[0]
Test-That 'DB-06 the open Fout gets the Afhandeling gecorrigeerd and the link to the Correctie' ($r.code -eq 0 -and $settled.afhandeling -eq 'gecorrigeerd' -and $settled.correctie_id -eq $pc.id -and $pc.fout_id -eq $open.id) ((Show $r) + ($fs | ConvertTo-Json -Compress))
Test-That 'DB-06 no new Fout is made' ($fs.Count -eq 2) ($fs | ConvertTo-Json -Compress)
Test-That 'DB-06 a Correctie without a Fout stands alone' ($null -eq @((Get-Post $fpA '1.2').correcties)[0].fout_id -and @($fs | Where-Object { $_.correctie_id -eq $c[0].id }).Count -eq 0) ''
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', [string](Get-Post $fpA '2.1').id, '-Veld', 'korting_bp', '-Waarde', '1000', '-Reden', 'bevestigd', '-Fout', [string]$f1[0].id)
Test-That 'DB-06 a Fout with an Afhandeling keeps it' ($r.code -eq 0 -and @(Get-Fouten | Where-Object { $_.id -eq $f1[0].id })[0].afhandeling -ceq "besproken, ok caf$e") (Show $r)
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', [string]$s1.id, '-Veld', 'prijs_cent', '-Waarde', '1', '-Reden', 'x', '-Fout', [string]$open.id)
Test-That 'DB-06 a Fout of another Document is refused' ($r.code -eq 1 -and @((Get-Post $fpS 'S.1').correcties).Count -eq 0) (Show $r)

# ---- DB-05: a replacing Document confirms a Correctie or gives one question
# The newer version: 1.2 now says 45,00 (the user's value), 3.1 says -28,00 (the user said -25,00).
# Counted: 100,00 + 45,00 + 180,00 (200,00 less 10%) - 28,00 = 297,00; VAT per line 6,00 + 2,70 + 10,80 - 1,68 = 17,82;
# incl. VAT 314,82.
$nieuw = @"
{ "vingerafdruk": "$fpB",
  "posten": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Afbraak keuken", "prijs_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "1.2", "tekst": "Stopcontact dubbel", "prijs_cent": 4500, "btw_bp": 600 },
    { "pagina": 2, "nummer": "2.1", "tekst": "Tegels caf$e", "prijs_cent": 20000, "btw_bp": 600, "korting_bp": 1000 },
    { "pagina": 3, "nummer": "3.1", "tekst": "Geen plint", "prijs_cent": 2800, "btw_bp": 600, "soort": "minwerk" } ],
  "totalen": [ { "pagina": 3, "label": "Te betalen", "gedrukt_cent": 31482 } ] }
"@
$r = Save-Lezing $nieuw
Test-That 'DB-05 the newer version is stored' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpA, '-Nieuw', $fpB)
$oldDoc = @((Get-Waarden).documenten | Where-Object { $_.vingerafdruk -eq $fpA })[0]
Test-That 'DB-05 the old Document is Vervangen by the new one' ($r.code -eq 0 -and $oldDoc.staat -eq 'vervangen' -and $oldDoc.vervangen_door -eq $fpB) ((Show $r) + ($oldDoc | ConvertTo-Json -Compress -Depth 2))
$c12 = @((Get-Post $fpA '1.2').correcties)[0]
Test-That 'DB-05 the same value closes the Correctie as bevestigd by the new Document' ($c12.staat -eq 'bevestigd' -and $c12.bevestigd_door -eq $fpB) ($c12 | ConvertTo-Json -Compress)
$other = @(ConvertFrom-JsonList (Invoke-Werkmap 'vragen' @('-Project', 'TS15-PRO')).out | Where-Object { $_.soort -eq 'andere waarde' })
Test-That 'DB-05 another value gives one question with both values and their sources' ($other.Count -eq 1 -and $other[0].correctie_id -eq $pc.id -and $other[0].gegevens.eigen_waarde -eq 2500 -and $other[0].gegevens.datum -eq $today -and $other[0].gegevens.nieuwe_waarde -eq 2800 -and $other[0].document -eq $fpB -and $other[0].vraag) ($other | ConvertTo-Json -Compress -Depth 6)
Test-That 'DB-05 until the answer, the user value still wins' (@((Get-Post $fpA '3.1').correcties)[0].staat -eq 'open' -and (Get-Post $fpA '3.1').prijs_cent -eq 2500) ''
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpA, '-Nieuw', $fpB)); [void](Save-Lezing $nieuw)
$other = @(ConvertFrom-JsonList (Invoke-Werkmap 'vragen' @('-Project', 'TS15-PRO')).out | Where-Object { $_.soort -eq 'andere waarde' })
Test-That 'DB-05 the question is asked once, also after a second run' ($other.Count -eq 1) ($other | ConvertTo-Json -Compress -Depth 6)
$r = Invoke-Werkmap 'beantwoord' @('-Vraag', [string]$other[0].id, '-Antwoord', 'mijn waarde blijft', '-Keuze', 'eigen')
$p31 = Get-Post $fpB '3.1'
Test-That 'DB-05 the answer eigen keeps the user value, now on the line of the new Document' ($r.code -eq 0 -and $p31.prijs_cent -eq 2500 -and @($p31.correcties)[0].id -eq $pc.id -and @($p31.correcties)[0].documentwaarde -eq 2800) ((Show $r) + ($p31 | ConvertTo-Json -Compress -Depth 5))

# ---- DB-10: look-alike lines that do not count as one Post are listed
# Old and new version (same texts), and S.1 'Afbraak' 100,00 that repeats 1.1 'Afbraak keuken' 100,00 of both.
function Get-Gelijkend { return ConvertFrom-JsonList (Invoke-Werkmap 'gelijkend' @('-Project', 'TS15-PRO')).out }
function Get-PairName($pair) { return (@($pair.regels | ForEach-Object { "$($_.document.Substring(0, 2)):$($_.nummer)" } | Sort-Object) -join '+') }
$pairs = @(Get-Gelijkend)
$names = @($pairs | ForEach-Object { Get-PairName $_ } | Sort-Object) -join ' '
Test-That 'DB-10 gelijkend lists each pair of look-alike lines from two Documents' ($names -eq 'a1:1.1+b2:1.1 a1:1.1+c3:S.1 a1:1.2+b2:1.2 a1:2.1+b2:2.1 a1:3.1+b2:3.1 b2:1.1+c3:S.1') $names
foreach ($nr in @('1.1', '1.2', '2.1', '3.1')) {
    [void](Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string](Get-Post $fpA $nr).id, '-Post', [string](Get-Post $fpB $nr).id, '-Door', 'Claude'))
}
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string](Get-Post $fpS 'S.1').id, '-Post', [string](Get-Post $fpB '1.1').id, '-Door', 'Claude'))
$pairs = @(Get-Gelijkend)
Test-That 'DB-10 lines that count as one Post are no longer listed' ($pairs.Count -eq 0) (($pairs | ForEach-Object { Get-PairName $_ }) -join ' ')

# ---- XLS-05: the check before Excel fails when lines do not add up or a Post counts twice
$r = Invoke-Werkmap 'controle' @('-Project', 'TS15-PRO')
Test-That 'XLS-05 the check passes when every Document adds up and each Post counts once' ($r.code -eq 0 -and $r.out -match 'Geen problemen') (Show $r)
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string](Get-Post $fpA '1.2').id, '-Post', [string](Get-Post $fpB '1.1').id, '-Door', 'Claude'))
$r = Invoke-Werkmap 'controle' @('-Project', 'TS15-PRO')
Test-That 'XLS-05 the check fails when two lines of one Document count as the same Post' ($r.code -eq 1 -and $r.out -match 'twee keer' -and $r.out -match 'Afbraak keuken') (Show $r)
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string](Get-Post $fpA '1.2').id, '-Post', [string](Get-Post $fpB '1.2').id, '-Door', 'Claude'))
$fpG = 'e5' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS15-PRO', '-Vingerafdruk', $fpG))
# 80,00 + 30,00 = 110,00, but the page says 120,00: a gap of 10,00.
$schilder = @"
{ "vingerafdruk": "$fpG",
  "posten": [ { "pagina": 1, "nummer": "7.1", "tekst": "Schilderwerk", "prijs_cent": 8000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "7.2", "tekst": "Behang", "prijs_cent": 3000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Totaal", "gedrukt_cent": 12000 } ] }
"@
[void](Save-Lezing $schilder @('-TeltNietOp'))
$r = Invoke-Werkmap 'controle' @('-Project', 'TS15-PRO')
Test-That 'XLS-05 the check fails when the stored lines of a Document do not add up' ($r.code -eq 1 -and $r.out -match 'telt niet op' -and $r.out -match 'verschil 1000\b' -and $r.out -notmatch 'twee keer') (Show $r)
[void](Save-Lezing $schilder.Replace('"prijs_cent": 3000', '"prijs_cent": 4000'))
$r = Invoke-Werkmap 'controle' @('-Project', 'TS15-PRO')
Test-That 'XLS-05 after a good re-read the check passes again' ($r.code -eq 0 -and $r.out -match 'Geen problemen') (Show $r)
$r = Invoke-Werkmap 'controle' @('-Project', 'GEEN-PRO')
Test-That 'XLS-05 the check of an unknown Project is refused' ($r.code -eq 1 -and $r.out -match 'GEEN-PRO') (Show $r)

if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
