# Tests TASK-100 (EXP-10, EXP-12, EXP-16, EXP-18): a case that depends on the deal of the user (a line billed below its Post, a Post that no
# Vordering charged, a priced Post that a newer version of an Offerte leaves out of its total by the exact drop) is a Fout of the level vraag:
# an open question with its amount, stored by Save-Fout like every Fout of the script (copy fold, proof guard, closing), listed by vragen
# (biggest first), on Overzicht and Fouten. The user's ja (beantwoord -Fout) makes it Zeker, his nee closes it. Every value is made up; no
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
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -Namespace TestTwijfel -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestTwijfel.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('twijfel-test-' + [guid]::NewGuid().ToString('N'))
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
function Show([hashtable]$r) { $o = $r.out; if ($o.Length -gt 1500) { $o = $o.Substring(0, 1500) + '...' }; return "code=$($r.code) out=$o err=$($r.err)" }
$n = 0
function Save-Lezing([string]$json) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' @('-Bestand', $path, '-TeltNietOp')
}
function Read-List([string]$out) {
    $spill = [regex]::Match($out, "volledige uitvoer staat in '([^']+)'")
    if ($spill.Success) { $out = [IO.File]::ReadAllText($spill.Groups[1].Value, [Text.Encoding]::UTF8) }
    return @(@($out | ConvertFrom-Json) | ForEach-Object { $_ })
}
function Get-Fouten([string]$code) { return @(Read-List (Invoke-Werkmap 'fouten' @('-Project', $code)).out | Where-Object { $_.wat_er_staat -notlike 'Herlezing:*' }) }
function Get-Vragen([string]$code) { return @(Read-List (Invoke-Werkmap 'vragen' @('-Project', $code)).out) }
function Invoke-Excel([string]$code) { return Invoke-Werkmap 'excel' @('-Project', $code, '-Bestand', (Join-Path $w 'Rapport.xlsx')) }
function Read-Overzicht {
    $zip = [IO.Compression.ZipFile]::OpenRead((Join-Path $w 'Rapport.xlsx'))
    try {
        $e = $zip.GetEntry('xl/worksheets/sheet1.xml'); $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
        try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    } finally { $zip.Dispose() }
}
function New-Doc([string]$pc, [string]$fp, [string]$kopie, [string]$datum = '') {
    $a = @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', $kopie); if ($datum) { $a += @('-Datum', $datum) }
    [void](Invoke-Werkmap 'document' $a)
}
function Get-Row([string]$code, [string]$like) { return @(Get-Fouten $code | Where-Object { $_.wat_er_staat -like $like }) }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value

# ---- AC1: a line billed below its Post is a Fout of the level vraag with its amount, not a Vermoeden
# Offerte Basis: Minder werk 500,00, Klein werk 100,00, Derde werk 200,00, Meer werk 500,00. Vordering 1 charges each at 100%:
#   Minder werk 300,00 (200,00 below), Klein werk 90,00 (10,00 below), Derde werk 150,00 (50,00 below) -> three questions, amounts 20000, 1000, 5000
#   Meer werk 700,00 (200,00 above) -> stays a Vermoeden (an overcharge is no question about the deal)
$pc = 'TS100-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Twijfelvragen', '-Code', $pc))
# TASK-110.13: these line-check fixtures charge Posten by NAME. An Offerte 12 months past its signature that a Vordering charges that way gets
# the skip question "Overgeslagen: aanrekening op naam" (right in itself: see test-overslag), an extra question these asserts do not count. So the
# Offertes of the line checks are signed recently: the name question is only asked after 12 months, and the line check is the same.
$recent = (Get-Date).AddMonths(-1).ToString('yyyy-MM-dd')
$fpO = 'a1' * 32; New-Doc $pc $fpO 'Offertes\offerte-basis.pdf' $recent
$fpV = 'b2' * 32; New-Doc $pc $fpV 'Vorderingen\vordering-1.pdf' '2026-03-01'
$ro = Save-Lezing @"
{ "vingerafdruk": "$fpO",
  "posten": [
    { "pagina": 1, "tekst": "Minder werk", "prijs_cent": 50000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Klein werk", "prijs_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Derde werk", "prijs_cent": 20000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Meer werk", "prijs_cent": 50000, "btw_bp": 600 } ] }
"@
$rv = Save-Lezing @"
{ "vingerafdruk": "$fpV", "vordering": { "project": "$pc", "nummer": 1, "datum": "2026-03-01", "regels": [
    { "pagina": 1, "tekst": "Minder werk", "aandeel_bp": 10000, "bedrag_cent": 30000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Klein werk", "aandeel_bp": 10000, "bedrag_cent": 9000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Derde werk", "aandeel_bp": 10000, "bedrag_cent": 15000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Meer werk", "aandeel_bp": 10000, "bedrag_cent": 70000, "btw_bp": 600 } ] } }
"@
Test-That 'setup: the Offerte and its Vordering are stored' (($ro.code + $rv.code) -eq 0) "$(Show $ro) $(Show $rv)"
$r = Invoke-Excel $pc
Test-That 'setup: excel runs' ($r.code -eq 0) (Show $r)
$afw = @(Get-Row $pc 'Aangerekend bedrag wijkt af van de Post:*')
$low = @($afw | Where-Object { $_.wat_er_staat -match 'Minder werk|Klein werk|Derde werk' })
Test-That 'TASK-100 AC1 the three lines billed below their Post are Fouten of the level vraag with the amount of the difference, none a Vermoeden' (
    $low.Count -eq 3 -and @($low | Where-Object { $_.zekerheid -ne 'vraag' }).Count -eq 0 -and (@($low | ForEach-Object { [long]$_.bedrag_cent } | Sort-Object) -join ',') -eq '1000,5000,20000') ($low | ConvertTo-Json -Compress)
$vr = @(Get-Vragen $pc)
$ms = ($vr | ForEach-Object { "$($_.soort) $($_.fout_id): $($_.bedrag_cent) $($_.vraag)" }) -join ' | '
Test-That 'TASK-100 AC1 vragen lists them (soort fout) with their amount, the biggest first' (
    $vr.Count -eq 3 -and @($vr | ForEach-Object { [long]$_.bedrag_cent }) -join ',' -eq '20000,5000,1000' -and $vr[0].soort -eq 'fout' -and $vr[0].vraag -match 'Minder werk' -and $vr[0].vraag -match 'minder dan') $ms
Test-That 'TASK-100 AC1 the question names the line, its amount and the price of the Post, and how to answer with its own Fout number' (
    $vr[0].vraag -match '300,00' -and $vr[0].vraag -match '500,00' -and $vr[0].vraag -match "beantwoord -Fout $($vr[0].fout_id) " -and $vr[0].vraag -match 'ja' -and $vr[0].vraag -match 'nee') $vr[0].vraag
$meer = @($afw | Where-Object { $_.wat_er_staat -match 'Meer werk' })
Test-That 'TASK-100 AC1 a line billed above its Post stays a Vermoeden (an overcharge is not a question about the deal)' (
    $meer.Count -eq 1 -and $meer[0].zekerheid -eq 'vermoeden' -and $meer[0].bedrag_cent -eq 20000) ($meer | ConvertTo-Json -Compress)
Test-That 'TASK-100 AC1 excel says how many questions it stored' ($r.out -match '3 vragen aan de gebruiker') $r.out
$ov = Read-Overzicht
Test-That 'TASK-100 AC1 the Excel Overzicht lists each open question with its text and the number of its Fout, and counts them apart' (
    $ov -match 'Open vraag: Vordering 1[^<]*Minder werk[^<]*beantwoord -Fout \d+ ' -and $ov -match 'Open vraag: Vordering 1[^<]*Klein werk' -and $ov -match 'Open vraag: Vordering 1[^<]*Derde werk' -and
    $ov -match 'Vragen: 3, waarvan 3 open' -and $ov -notmatch 'Vragen aan de gebruiker') ''
$ids = ($low | ForEach-Object { $_.id } | Sort-Object) -join ','
$r = Invoke-Excel $pc
$low2 = @(Get-Row $pc 'Aangerekend bedrag wijkt af van de Post:*' | Where-Object { $_.wat_er_staat -match 'Minder werk|Klein werk|Derde werk' })
Test-That 'TASK-100 AC1 run again stores no second row (same Fouten) and still says 3 open questions' ((($low2 | ForEach-Object { $_.id } | Sort-Object) -join ',') -eq $ids -and $r.out -match '3 vragen aan de gebruiker') $ids

# ---- AC4: ja makes it Zeker, nee closes it with his answer, another answer is refused
$fMin = @($vr | Where-Object { $_.vraag -match 'Minder werk' })[0].fout_id
$fKlein = @($vr | Where-Object { $_.vraag -match 'Klein werk' })[0].fout_id
$fDerde = @($vr | Where-Object { $_.vraag -match 'Derde werk' })[0].fout_id
$ra = Invoke-Werkmap 'beantwoord' @('-Fout', $fDerde, '-Antwoord', 'weet ik niet')
Test-That 'TASK-100 AC4 an answer that is neither ja nor nee is refused and the question stays open' (
    $ra.code -ne 0 -and @(Get-Vragen $pc | Where-Object { $_.fout_id -eq $fDerde }).Count -eq 1) (Show $ra)
$rja = Invoke-Werkmap 'beantwoord' @('-Fout', $fMin, '-Antwoord', 'ja, dat is een fout')
$row = @(Get-Fouten $pc | Where-Object { [string]$_.id -eq [string]$fMin })[0]
Test-That 'TASK-100 AC4 ja turns the question into a Zeker Fout (same row, amount, page, Document), with the question and the answer kept' (
    $rja.code -eq 0 -and $row.zekerheid -eq 'zeker' -and $row.bedrag_cent -eq 20000 -and $row.pagina -eq 1 -and $row.document -eq $fpV -and $row.antwoord -match '^ja' -and $row.vraag -match 'Minder werk' -and -not $row.afhandeling) ($row | ConvertTo-Json -Compress)
Test-That 'TASK-100 AC4 the answered question leaves the block' (@(Get-Vragen $pc | Where-Object { $_.fout_id -eq $fMin }).Count -eq 0) ''
$rnee = Invoke-Werkmap 'beantwoord' @('-Fout', $fKlein, '-Antwoord', 'nee, zo is het afgesproken')
$rowK = @(Get-Fouten $pc | Where-Object { [string]$_.id -eq [string]$fKlein })[0]
Test-That 'TASK-100 AC4 nee closes the question with his answer as the Afhandeling and makes no Zeker Fout' (
    $rnee.code -eq 0 -and $rowK.afhandeling -eq 'Antwoord van de gebruiker: nee, zo is het afgesproken' -and $rowK.zekerheid -ne 'zeker' -and @(Get-Vragen $pc | Where-Object { $_.fout_id -eq $fKlein }).Count -eq 0) ($rowK | ConvertTo-Json -Compress)
$r = Invoke-Excel $pc
$all = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post:*' -and $_.wat_er_staat -match 'Minder werk|Klein werk|Derde werk' })
$rowK2 = @($all | Where-Object { [string]$_.id -eq [string]$fKlein })[0]
$vr3 = @(Get-Vragen $pc)
Test-That 'TASK-100 AC4 run again: answered questions are never asked again (no new row, the nee stays, the Zeker stays one row), only Derde werk is open' (
    $all.Count -eq 3 -and @($all | Where-Object { $_.zekerheid -eq 'zeker' }).Count -eq 1 -and $rowK2.afhandeling -match '^Antwoord van de gebruiker: nee' -and $vr3.Count -eq 1 -and $vr3[0].fout_id -eq $fDerde) ($all | ConvertTo-Json -Compress)
$rtwice = Invoke-Werkmap 'beantwoord' @('-Fout', $fMin, '-Antwoord', 'nee')
Test-That 'TASK-100 AC4 an answered question cannot be answered again, and a Zeker Fout is never changed by it' (
    $rtwice.code -ne 0 -and @(Get-Fouten $pc | Where-Object { [string]$_.id -eq [string]$fMin })[0].zekerheid -eq 'zeker') (Show $rtwice)
$ov = Read-Overzicht
Test-That 'TASK-100 AC4 the Excel still shows the answered and the closed question (Fouten sheet) and counts the open ones only' ($ov -match 'Vragen: 2, waarvan 1 open' -and $ov -match 'Open vraag: Vordering 1[^<]*Derde werk' -and $ov -notmatch 'Open vraag: Vordering 1[^<]*Klein werk') ''

# ---- the line is right again: the open question closes by itself; wrong again, the same row opens again
$pc2 = 'TS100-CLS'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Sluiten', '-Code', $pc2))
$fpO3 = 'e1' * 32; New-Doc $pc2 $fpO3 'Offertes\offerte-sluit.pdf' $recent
$fpV4 = 'e2' * 32; New-Doc $pc2 $fpV4 'Vorderingen\vordering-5.pdf' '2026-05-01'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpO3`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Sluit werk`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }")
function Set-V5([int]$cent) {
    [void](Save-Lezing "{ `"vingerafdruk`": `"$fpV4`", `"vordering`": { `"project`": `"$pc2`", `"nummer`": 5, `"datum`": `"2026-05-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Sluit werk`", `"aandeel_bp`": 10000, `"bedrag_cent`": $cent, `"btw_bp`": 600 } ] } }")
}
Set-V5 30000
[void](Invoke-Excel $pc2)
$s1 = @(Get-Vragen $pc2)
Set-V5 50000
[void](Invoke-Excel $pc2)
$s2 = @(Get-Vragen $pc2)
$closedRow = @(Get-Row $pc2 'Aangerekend bedrag wijkt af van de Post:*')
Set-V5 30000
[void](Invoke-Excel $pc2)
$s3 = @(Get-Vragen $pc2)
Test-That 'TASK-100 a question whose line is right again closes by itself with the reason of the script; the row stays' (
    $s1.Count -eq 1 -and [long]$s1[0].bedrag_cent -eq 20000 -and $s2.Count -eq 0 -and $closedRow.Count -eq 1 -and $closedRow[0].afhandeling -match '^gesloten door het script') "$($s1.Count) $($s2.Count) $($closedRow | ConvertTo-Json -Compress)"
Test-That 'TASK-100 the same wrong line again opens the same row again (one row, same number)' ($s3.Count -eq 1 -and $s3[0].fout_id -eq $s1[0].fout_id -and @(Get-Row $pc2 'Aangerekend bedrag wijkt af van de Post:*').Count -eq 1) "$($s3.Count)"

# ---- must-fix 1: two current copies of one Vordering that bill the same line below its Post give ONE question; ja gives ONE Zeker (no double money)
# Offerte Kopie: Kopie werk 500,00. Vordering 7 and 7.1 (copies, neither Vervangen) both bill it at 300,00.
$pk = 'TS100-KOP'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Kopieen', '-Code', $pk))
$fpKO = 'a3' * 32; New-Doc $pk $fpKO 'Offertes\offerte-kopie.pdf' $recent
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpKO`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Kopie werk`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }")
$cnt = 0
foreach ($nr in @('7', '7.1')) {
    $cnt++
    $fpc = ('a{0}' -f ($cnt + 3)) * 32; New-Doc $pk $fpc "Vorderingen\vordering-$nr.pdf" '2026-05-01'
    [void](Save-Lezing "{ `"vingerafdruk`": `"$fpc`", `"vordering`": { `"project`": `"$pk`", `"nummer`": `"$nr`", `"datum`": `"2026-05-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Kopie werk`", `"aandeel_bp`": 10000, `"bedrag_cent`": 30000, `"btw_bp`": 600 } ] } }")
}
[void](Invoke-Excel $pk)
$kop = @(Get-Row $pk 'Aangerekend bedrag wijkt af van de Post:*')
$kv = @(Get-Vragen $pk | Where-Object { $_.vraag -match 'Kopie werk' })
Test-That 'TASK-100 must-fix 1 two current copies of one Vordering billing the same line below its Post give ONE question that names the other copy' (
    $kop.Count -eq 1 -and $kop[0].zekerheid -eq 'vraag' -and $kop[0].waarom -match 'Ook in Vordering' -and $kv.Count -eq 1 -and [long]$kv[0].bedrag_cent -eq 20000) (($kop | ConvertTo-Json -Compress) + " vragen=$($kv.Count)")
$rk = Invoke-Werkmap 'beantwoord' @('-Fout', $kop[0].id, '-Antwoord', 'ja')
$kopZ = @(Get-Row $pk 'Aangerekend bedrag wijkt af van de Post:*')
Test-That 'TASK-100 must-fix 1 ja gives ONE Zeker Fout of 200,00 (no double money) and nothing else is open' (
    $rk.code -eq 0 -and $kopZ.Count -eq 1 -and $kopZ[0].zekerheid -eq 'zeker' -and @(Get-Vragen $pk).Count -eq 0) (($kopZ | ConvertTo-Json -Compress))
[void](Invoke-Excel $pk)
Test-That 'TASK-100 must-fix 1 run again after the ja: still one Zeker row, nothing asked again' (@(Get-Row $pk 'Aangerekend bedrag wijkt af van de Post:*').Count -eq 1 -and @(Get-Vragen $pk).Count -eq 0) ''

# ---- must-fix 2: a Fout that the Expert proved Zeker (bevestig -Waarom) gets no new question, and nee never leaves a Zeker beside it
$pz = 'TS100-ZEK'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Bewezen', '-Code', $pz))
$fpZO = 'a6' * 32; New-Doc $pz $fpZO 'Offertes\offerte-bewezen.pdf' $recent
$fpZV = 'a7' * 32; New-Doc $pz $fpZV 'Vorderingen\vordering-3.pdf' '2026-05-01'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpZO`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Bewijs werk`", `"prijs_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Nee werk`", `"prijs_cent`": 40000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpZV`", `"vordering`": { `"project`": `"$pz`", `"nummer`": 3, `"datum`": `"2026-05-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Bewijs werk`", `"aandeel_bp`": 10000, `"bedrag_cent`": 30000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Nee werk`", `"aandeel_bp`": 10000, `"bedrag_cent`": 30000, `"btw_bp`": 600 } ] } }")
[void](Invoke-Excel $pz)
$bw = @(Get-Row $pz '*Bewijs werk*')[0]
$rb = Invoke-Werkmap 'bevestig' @('-Fout', $bw.id, '-Waarom', 'het document toont 300,00 tegen 500,00', '-Vingerafdruk', $fpZV, '-Pagina', '1')
[void](Invoke-Excel $pz)
$bw2 = @(Get-Row $pz '*Bewijs werk*')
Test-That 'TASK-100 must-fix 2 a question that the Expert proved Zeker (bevestig -Waarom) stays that one row, Zeker, and is never asked again' (
    $rb.code -eq 0 -and $bw2.Count -eq 1 -and $bw2[0].zekerheid -eq 'zeker' -and $null -eq $bw2[0].vraag -and @(Get-Vragen $pz | Where-Object { $_.vraag -match 'Bewijs werk' }).Count -eq 0) (($bw2 | ConvertTo-Json -Compress) + (Show $rb))
$nw = @(Get-Row $pz '*Nee werk*')[0]
[void](Invoke-Werkmap 'beantwoord' @('-Fout', $nw.id, '-Antwoord', 'nee'))
[void](Invoke-Excel $pz)
$nw2 = @(Get-Row $pz '*Nee werk*')
Test-That 'TASK-100 must-fix 2 nee never leaves a Zeker beside it: one row, closed by the user, no Zeker for that line, not asked again' (
    $nw2.Count -eq 1 -and $nw2[0].zekerheid -eq 'vraag' -and $nw2[0].afhandeling -match '^Antwoord van de gebruiker: nee' -and @(Get-Fouten $pz | Where-Object { $_.zekerheid -eq 'zeker' -and $_.wat_er_staat -match 'Nee werk' }).Count -eq 0 -and @(Get-Vragen $pz).Count -eq 0) ($nw2 | ConvertTo-Json -Compress)

# ---- AC2: a priced Post that a newer version leaves out of its total by the exact drop is a question
# Project TS100-VER. Offerte Oud (2025-03-07): Plint a 500,00, Plint b 390,00, Basis 1.000,00, printed Totaal excl. btw 1.890,00.
# Offerte Nieuw (2025-04-09): Basis 1.000,00 counted; Plaatsen plint a (50,00 lm x 10,00 = 500,00) and Aankoop plint b (50,00 lm x 7,80 = 390,00)
# not counted ("geen bedrag in de totaalkolom"); printed total 1.000,00. The total falls by 890,00 = 500,00 + 390,00: a deliberate version
# change -> ONE question with amount 89000 naming both lines. Offerte Los has an uncounted priced Post and no older version: stays a Vermoeden.
$pv = 'TS100-VER'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Versieval', '-Code', $pv))
$fpOud = 'c1' * 32; New-Doc $pv $fpOud 'Offertes\offerte-afwerking-2.0.pdf' '2025-03-07'
$fpNieuw = 'c2' * 32; New-Doc $pv $fpNieuw 'Offertes\offerte-afwerking.pdf' '2025-04-09'
$fpLos = 'c3' * 32; New-Doc $pv $fpLos 'Offertes\offerte-los.pdf' '2025-04-09'
$nm = '"btw_bp": 600, "meegeteld": false, "waarom_niet": "geen bedrag in de totaalkolom"'
$a = Save-Lezing @"
{ "vingerafdruk": "$fpOud",
  "posten": [ { "pagina": 1, "tekst": "Plint a", "prijs_cent": 50000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Plint b", "prijs_cent": 39000, "btw_bp": 600 },
              { "pagina": 1, "tekst": "Basis", "prijs_cent": 100000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Excl. btw", "gedrukt_cent": 189000 } ] }
"@
$b = Save-Lezing @"
{ "vingerafdruk": "$fpNieuw",
  "posten": [ { "pagina": 2, "tekst": "Basis nieuw", "prijs_cent": 100000, "btw_bp": 600 },
              { "pagina": 2, "tekst": "Plaatsen plint a", "hoeveelheid": "50,00 lm", "eenheidsprijs_cent": 1000, $nm },
              { "pagina": 2, "tekst": "Aankoop plint b", "hoeveelheid": "50,00 lm", "eenheidsprijs_cent": 780, $nm } ],
  "totalen": [ { "pagina": 2, "label": "Excl. btw", "gedrukt_cent": 100000 } ] }
"@
$c = Save-Lezing @"
{ "vingerafdruk": "$fpLos",
  "posten": [ { "pagina": 1, "tekst": "Basis los", "prijs_cent": 100000, "btw_bp": 600 },
              { "pagina": 1, "tekst": "Losse extra", "hoeveelheid": "1 st", "eenheidsprijs_cent": 25000, $nm } ],
  "totalen": [ { "pagina": 1, "label": "Excl. btw", "gedrukt_cent": 100000 } ] }
"@
Test-That 'setup: the three Offertes are stored' (($a.code + $b.code + $c.code) -eq 0) "$(Show $a) $(Show $b) $(Show $c)"
$r = Invoke-Excel $pv
Test-That 'setup: excel runs on the version project' ($r.code -eq 0) (Show $r)
$fv = @(Get-Row $pv 'Post met prijs telt niet mee:*')
$vv = @($fv | Where-Object { $_.zekerheid -eq 'vraag' })
Test-That 'TASK-100 AC2 the two lines that the older version counts and the newer leaves out by the exact drop are ONE question, amount 890,00, naming both' (
    $vv.Count -eq 1 -and [long]$vv[0].bedrag_cent -eq 89000 -and $vv[0].vraag -match 'Plaatsen plint a' -and $vv[0].vraag -match 'Aankoop plint b' -and
    $vv[0].vraag -match '500,00' -and $vv[0].vraag -match '390,00' -and $vv[0].vraag -match 'offerte-afwerking-2\.0\.pdf' -and $vv[0].document -eq $fpNieuw) (($vv | ConvertTo-Json -Compress))
Test-That 'TASK-100 AC2 no Vermoeden is stored for those lines' (@($fv | Where-Object { $_.wat_er_staat -match 'plint' -and $_.zekerheid -eq 'vermoeden' }).Count -eq 0) ($fv | ConvertTo-Json -Compress)
Test-That 'TASK-100 AC2 an uncounted priced Post with no older version behind it stays a Vermoeden (nothing is hidden)' (
    @($fv | Where-Object { $_.wat_er_staat -match 'Losse extra' -and $_.zekerheid -eq 'vermoeden' -and $_.bedrag_cent -eq 25000 }).Count -eq 1) ($fv | ConvertTo-Json -Compress)
$rj = Invoke-Werkmap 'beantwoord' @('-Fout', $vv[0].id, '-Antwoord', 'ja')
$fz = @(Get-Row $pv 'Post met prijs telt niet mee:*' | Where-Object { [string]$_.id -eq [string]$vv[0].id })
Test-That 'TASK-100 AC4 ja on the version question makes a Zeker Fout of 890,00 on the newer Offerte, page 2' (
    $rj.code -eq 0 -and $fz.Count -eq 1 -and $fz[0].zekerheid -eq 'zeker' -and $fz[0].bedrag_cent -eq 89000 -and $fz[0].document -eq $fpNieuw -and $fz[0].pagina -eq 2) (($fz | ConvertTo-Json -Compress) + (Show $rj))

# ---- a drop that is not exact (5 cent off) is no proof of a version change: the line stays a Vermoeden
$pw = 'TS100-NEX'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Bijna', '-Code', $pw))
$fpOud2 = 'd1' * 32; New-Doc $pw $fpOud2 'Offertes\offerte-oud.pdf' '2025-03-07'
$fpNieuw2 = 'd2' * 32; New-Doc $pw $fpNieuw2 'Offertes\offerte-nieuw.pdf' '2025-04-09'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpOud2",
  "posten": [ { "pagina": 1, "tekst": "Plint a", "prijs_cent": 50000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Basis", "prijs_cent": 100000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Excl. btw", "gedrukt_cent": 150000 } ] }
"@)
[void](Save-Lezing @"
{ "vingerafdruk": "$fpNieuw2",
  "posten": [ { "pagina": 2, "tekst": "Basis nieuw", "prijs_cent": 100000, "btw_bp": 600 },
              { "pagina": 2, "tekst": "Plaatsen plint a", "hoeveelheid": "50,00 lm", "eenheidsprijs_cent": 1000, $nm } ],
  "totalen": [ { "pagina": 2, "label": "Excl. btw", "gedrukt_cent": 100005 } ] }
"@)
[void](Invoke-Excel $pw)
$fn = @(Get-Row $pw 'Post met prijs telt niet mee:*')
Test-That 'TASK-100 AC2 a drop that is not exact stays a Vermoeden of the line (no question)' (
    $fn.Count -eq 1 -and $fn[0].zekerheid -eq 'vermoeden' -and $fn[0].bedrag_cent -eq 50000 -and @(Get-Vragen $pw).Count -eq 0) (($fn | ConvertTo-Json -Compress))

# ---- must-fix 8: a Post that a Vordering still bills is never folded into the version question (the question would hide the billing)
$pb = 'TS100-BIL'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Aangerekend', '-Code', $pb))
$fpOud3 = 'a8' * 32; New-Doc $pb $fpOud3 'Offertes\offerte-oud.pdf' '2025-03-07'
$fpNieuw3 = 'a9' * 32; New-Doc $pb $fpNieuw3 'Offertes\offerte-nieuw.pdf' '2025-04-09'
$fpVB = 'aa' * 32; New-Doc $pb $fpVB 'Vorderingen\vordering-1.pdf' '2026-01-10'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpOud3",
  "posten": [ { "pagina": 1, "tekst": "Plint a", "prijs_cent": 50000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Basis", "prijs_cent": 100000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Excl. btw", "gedrukt_cent": 150000 } ] }
"@)
[void](Save-Lezing @"
{ "vingerafdruk": "$fpNieuw3",
  "posten": [ { "pagina": 2, "tekst": "Basis nieuw", "prijs_cent": 100000, "btw_bp": 600 },
              { "pagina": 2, "tekst": "Plaatsen plint a", "hoeveelheid": "50,00 lm", "eenheidsprijs_cent": 1000, $nm } ],
  "totalen": [ { "pagina": 2, "label": "Excl. btw", "gedrukt_cent": 100000 } ] }
"@)
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpVB`", `"vordering`": { `"project`": `"$pb`", `"nummer`": 1, `"datum`": `"2026-01-10`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Plaatsen plint a`", `"aandeel_bp`": 10000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }")
[void](Invoke-Excel $pb)
$fb = @(Get-Row $pb 'Post met prijs telt niet mee:*')
Test-That 'TASK-100 must-fix 8 a Post that a Vordering bills stays its own Vermoeden naming the Vordering, never folded into the version question' (
    $fb.Count -eq 1 -and $fb[0].zekerheid -eq 'vermoeden' -and $fb[0].vraag -match 'Vordering 1' -and @(Get-Vragen $pb | Where-Object { $_.vraag -match 'oudere versie' -or $_.vraag -match 'nieuwe versie' }).Count -eq 0) ($fb | ConvertTo-Json -Compress)

# ---- AC1: a Post that no Vordering charged 12 months after the signature is a question with its amount too (never charged = billed below the Offerte)
# Offerte Nooit (signed 2024-01-10): Een, Twee, Drie, Vier (charged by name, so the check runs), Kroonlijst 2.846,06 (no group), and two Posten of
# group Dak that nothing charges: Dak a 100,00 + Dak b 50,00 = 150,00. Vordering 9 charges the four by name.
#   Kroonlijst -> a question with amount 284606; group Dak -> ONE question with amount 15000 naming both; no Vermoeden for either.
$pn = 'TS100-NOO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Nooit', '-Code', $pn))
$fpN = 'f1' * 32; New-Doc $pn $fpN 'Offertes\offerte-nooit.pdf' '2024-01-10'
$fpNV = 'f2' * 32; New-Doc $pn $fpNV 'Vorderingen\vordering-9.pdf' '2026-03-01'
$post = { param($t, $c, $g) $gg = if ($g) { ", `"postgroep`": `"$g`"" } else { '' }; "{ `"pagina`": 1, `"tekst`": `"$t`", `"prijs_cent`": $c, `"btw_bp`": 600$gg }" }
$rn = Save-Lezing ("{ `"vingerafdruk`": `"$fpN`", `"posten`": [ " + ((& $post 'Een' 10000 ''), (& $post 'Twee' 10000 ''), (& $post 'Drie' 10000 ''), (& $post 'Vier' 10000 ''),
    (& $post 'Kroonlijst' 284606 ''), (& $post 'Dak a' 10000 'Dak'), (& $post 'Dak b' 5000 'Dak') -join ', ') + " ] }")
$rnv = Save-Lezing ("{ `"vingerafdruk`": `"$fpNV`", `"vordering`": { `"project`": `"$pn`", `"nummer`": 9, `"datum`": `"2026-03-01`", `"regels`": [ " +
    ((@('Een', 'Twee', 'Drie', 'Vier') | ForEach-Object { "{ `"pagina`": 1, `"tekst`": `"$_`", `"aandeel_bp`": 10000, `"bedrag_cent`": 10000, `"btw_bp`": 600 }" }) -join ', ') + " ] } }")
Test-That 'setup: the never-charged Offerte and its Vordering are stored' (($rn.code + $rnv.code) -eq 0) "$(Show $rn) $(Show $rnv)"
$r = Invoke-Excel $pn
# TASK-110.13: the four Posten are charged by name only, so the Offerte (12 months past its signature) also gets the skip question
# "Overgeslagen: aanrekening op naam" (one, no amount). That is right here and is asserted below; the other asserts are about the never-charged questions.
$allq = @(Get-Vragen $pn)
$nameq = @($allq | Where-Object { $_.vraag -match 'op naam aangerekend' })
$nq = @($allq | Where-Object { $_.vraag -notmatch 'op naam aangerekend' })
Test-That 'TASK-110.13 the Posten charged by name only are one extra question (Overgeslagen: aanrekening op naam), with no amount' ($nameq.Count -eq 1 -and $null -eq $nameq[0].bedrag_cent -and $nameq[0].vraag -match 'Een' -and $nameq[0].vraag -match 'Vier') (($allq | ConvertTo-Json -Compress))
$nf = @(Get-Row $pn 'Nooit aangerekend:*')
Test-That 'TASK-100 AC1 a never-charged Post and a group of them are open questions (level vraag) with their amount, the biggest first' (
    $nq.Count -eq 2 -and [long]$nq[0].bedrag_cent -eq 284606 -and $nq[0].vraag -match 'Kroonlijst' -and [long]$nq[1].bedrag_cent -eq 15000 -and $nq[1].vraag -match 'Dak a' -and $nq[1].vraag -match 'Dak b' -and
    $nf.Count -eq 2 -and @($nf | Where-Object { $_.zekerheid -ne 'vraag' }).Count -eq 0) (($nq | ConvertTo-Json -Compress))
Test-That 'TASK-100 AC1 the report says they are questions' ($r.out -match 'als vraag aan de gebruiker') $r.out
[void](Invoke-Werkmap 'beantwoord' @('-Fout', $nq[0].fout_id, '-Antwoord', 'ja'))
[void](Invoke-Werkmap 'beantwoord' @('-Fout', $nq[1].fout_id, '-Antwoord', 'nee, vervallen'))
$r = Invoke-Excel $pn
$nf2 = @(Get-Row $pn 'Nooit aangerekend:*')
Test-That 'TASK-100 AC4 ja on the never-charged question makes a Zeker Fout of 2.846,06; nee closes the group; nothing is asked again and no row is added' (
    $nf2.Count -eq 2 -and @($nf2 | Where-Object { $_.zekerheid -eq 'zeker' -and $_.bedrag_cent -eq 284606 }).Count -eq 1 -and @($nf2 | Where-Object { $_.afhandeling -match '^Antwoord van de gebruiker: nee' }).Count -eq 1 -and @(Get-Vragen $pn | Where-Object { $_.vraag -notmatch 'op naam aangerekend' }).Count -eq 0) (($nf2 | ConvertTo-Json -Compress))

$db = Join-Path $w 'assistent.db'
function Invoke-Db([string]$sql) { return (@(& $env:ASSISTENT_SQLITE3 $db $sql) -join "`n").Trim() }
# ---- round 2, point 1: a row that the Expert proved Zeker (bevestig -Waarom) is joined by the finding on the other copy: no second question, no second Zeker
# Offerte: Bewijs kopie 500,00 (billed 300,00 = level vraag) and Boven kopie 500,00 (billed 700,00 = level vermoeden). Vordering 7 and 7.1 bill both.
$pq = 'TS100-KZ'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Kopie bewezen', '-Code', $pq))
$fpQO = 'ab' * 32; New-Doc $pq $fpQO 'Offertes\offerte-kz.pdf' $recent
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpQO`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Bewijs kopie`", `"prijs_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Boven kopie`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }")
$qfps = @{}
foreach ($nr in @('7', '7.1')) {
    $fpq = $(if ($nr -eq '7') { 'ac' } else { 'ad' }) * 32; $qfps[$nr] = $fpq; New-Doc $pq $fpq "Vorderingen\vordering-$nr.pdf" '2026-05-01'
}
function Save-KZ([string]$nr) {
    [void](Save-Lezing "{ `"vingerafdruk`": `"$($qfps[$nr])`", `"vordering`": { `"project`": `"$pq`", `"nummer`": `"$nr`", `"datum`": `"2026-05-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Bewijs kopie`", `"aandeel_bp`": 10000, `"bedrag_cent`": 30000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Boven kopie`", `"aandeel_bp`": 10000, `"bedrag_cent`": 70000, `"btw_bp`": 600 } ] } }")
}
Save-KZ '7'
[void](Invoke-Excel $pq)
$bq = @(Get-Row $pq '*Bewijs kopie*'); $oq = @(Get-Row $pq '*Boven kopie*')
$rbq = Invoke-Werkmap 'bevestig' @('-Fout', $bq[0].id, '-Waarom', 'het document toont 300,00 tegen 500,00', '-Vingerafdruk', $qfps['7'], '-Pagina', '1')
$rbo = Invoke-Werkmap 'bevestig' @('-Fout', $oq[0].id, '-Waarom', 'het document toont 700,00 tegen 500,00', '-Vingerafdruk', $qfps['7'], '-Pagina', '1')
Save-KZ '7.1'
[void](Invoke-Excel $pq)
$bq2 = @(Get-Row $pq '*Bewijs kopie*'); $oq2 = @(Get-Row $pq '*Boven kopie*')
Test-That 'TASK-100 round 2 setup: both rows (level vraag and level vermoeden) are proved Zeker by the Expert on copy 7' ($bq.Count -eq 1 -and $oq.Count -eq 1 -and $rbq.code -eq 0 -and $rbo.code -eq 0) "$(Show $rbq) $(Show $rbo)"
Test-That 'TASK-100 round 2 the copy 7.1 bills the same lines: the finding joins the proved Zeker row (level vraag): still one row, Zeker, no new question' (
    $bq2.Count -eq 1 -and $bq2[0].zekerheid -eq 'zeker' -and @(Get-Vragen $pq).Count -eq 0 -and $bq2[0].waarom -match 'Ook in Vordering') ($bq2 | ConvertTo-Json -Compress)
Test-That 'TASK-100 round 2 the same for the level vermoeden (TASK-58 gap): the overcharge on copy 7.1 joins the proved Zeker row, one row' ($oq2.Count -eq 1 -and $oq2[0].zekerheid -eq 'zeker' -and $oq2[0].waarom -match 'Ook in Vordering') ($oq2 | ConvertTo-Json -Compress)

# ---- round 2, point 2: bevestig -Antwoord never makes a question a Zeker (a nee would become a Zeker); beantwoord -Fout is the way
$fq2 = @(Get-Row $pc2 'Aangerekend bedrag wijkt af van de Post:*')[0]
$rbv = Invoke-Werkmap 'bevestig' @('-Fout', $fq2.id, '-Antwoord', 'nee, vervallen')
$fq3 = @(Get-Row $pc2 'Aangerekend bedrag wijkt af van de Post:*')[0]
Test-That 'TASK-100 round 2 bevestig -Antwoord on a question is refused, points to beantwoord -Fout, and the question stays open and not Zeker' (
    $rbv.code -ne 0 -and $rbv.out -match "beantwoord -Fout $($fq2.id) " -and $fq3.zekerheid -eq 'vraag' -and -not $fq3.antwoord -and -not $fq3.afhandeling) (Show $rbv)

# ---- round 2, nits: the number is filled in; equal amounts sort by number; the plinten rows that the version question takes in close naming it; a newer layout is refused
Test-That 'TASK-100 round 2 the question in fouten and on the sheet names its own number, never the placeholder' (@(Get-Fouten $pc | Where-Object { $_.vraag -match '<dit nummer>' }).Count -eq 0 -and @(Get-Fouten $pc | Where-Object { $_.zekerheid -eq 'vraag' -and $_.vraag -match "beantwoord -Fout $($_.id) " }).Count -ge 1) ''
$pt = 'TS100-TIE'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Gelijk', '-Code', $pt))
$fpTO = 'ae' * 32; New-Doc $pt $fpTO 'Offertes\offerte-tie.pdf' $recent
$fpTV = 'af' * 32; New-Doc $pt $fpTV 'Vorderingen\vordering-1.pdf' '2026-05-01'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpTO`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Gelijk een`", `"prijs_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Gelijk twee`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpTV`", `"vordering`": { `"project`": `"$pt`", `"nummer`": 1, `"datum`": `"2026-05-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Gelijk een`", `"aandeel_bp`": 10000, `"bedrag_cent`": 40000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Gelijk twee`", `"aandeel_bp`": 10000, `"bedrag_cent`": 40000, `"btw_bp`": 600 } ] } }")
[void](Invoke-Excel $pt)
$tie = @(Get-Vragen $pt)
Test-That 'TASK-100 round 2 two questions of the same amount keep a fixed order (by number)' ($tie.Count -eq 2 -and [long]$tie[0].fout_id -lt [long]$tie[1].fout_id) (($tie | ConvertTo-Json -Compress))
$pp = 'TS100-PLI'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Plinten eerst', '-Code', $pp))
$fpPN = 'ba' * 32; New-Doc $pp $fpPN 'Offertes\offerte-nieuw.pdf' '2025-04-09'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpPN`", `"posten`": [ { `"pagina`": 2, `"tekst`": `"Basis nieuw`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 2, `"tekst`": `"Plaatsen plint a`", `"hoeveelheid`": `"50,00 lm`", `"eenheidsprijs_cent`": 1000, $nm } ], `"totalen`": [ { `"pagina`": 2, `"label`": `"Excl. btw`", `"gedrukt_cent`": 100000 } ] }")
[void](Invoke-Excel $pp)
$before = @(Get-Row $pp 'Post met prijs telt niet mee: Plaatsen plint a*')
$fpPO = 'bb' * 32; New-Doc $pp $fpPO 'Offertes\offerte-oud.pdf' '2025-03-07'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpPO`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Plint a`", `"prijs_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Basis`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 150000 } ] }")
[void](Invoke-Excel $pp)
$after = @(Get-Row $pp 'Post met prijs telt niet mee: Plaatsen plint a*')
$qv = @(Get-Row $pp 'Post met prijs telt niet mee: de nieuwe versie*')
Test-That 'TASK-100 round 2 the row of a single plint that the version question takes in closes naming that question' (
    $before.Count -eq 1 -and $before[0].zekerheid -eq 'vermoeden' -and $qv.Count -eq 1 -and $after.Count -eq 1 -and $after[0].afhandeling -match "^gesloten door het script: opgenomen in vraag $($qv[0].id) ") (($after | ConvertTo-Json -Compress))
[void](Invoke-Db "PRAGMA user_version = 99;")
$rn = Invoke-Werkmap 'fouten' @('-Project', $pp)
[void](Invoke-Db "PRAGMA user_version = 8;")
Test-That 'TASK-100 round 2 a database of a newer layout is refused with a plain message and nothing is changed' ($rn.code -ne 0 -and $rn.out -match 'nieuwere indeling' -and (Invoke-Db 'SELECT user_version FROM pragma_user_version;') -eq '8') (Show $rn)

# ---- DB-11: the migration to layout 8 (fouten takes the level vraag). A database of layout 7 (the CHECK of zekerheid has two levels) with rows,
# a mark nagekeken and the triggers: the next verb copies fouten into a table with the third level; every row, its number and every column stay,
# the index and the triggers come back, the mark stays, the foreign keys hold, and a second verb changes nothing.
$db = Join-Path $w 'assistent.db'
function Invoke-Db([string]$sql) { return (@(& $env:ASSISTENT_SQLITE3 $db $sql) -join "`n").Trim() }
$allFouten = "SELECT group_concat(id || '|' || document_id || '|' || coalesce(pagina, '') || '|' || coalesce(wat_er_staat, '') || '|' || coalesce(juiste_waarde, '') || '|' || coalesce(bedrag_cent, '') || '|' || coalesce(waarom, '') || '|' || coalesce(afhandeling, '') || '|' || zekerheid || '|' || coalesce(vraag, '') || '|' || coalesce(antwoord, ''), char(10)) FROM (SELECT * FROM fouten ORDER BY id);"
$old = "PRAGMA foreign_keys = OFF; BEGIN; DROP TRIGGER nagekeken_fouten_gewijzigd; DROP TRIGGER nagekeken_fouten_weg; " +
    "CREATE TABLE fouten_oud (id INTEGER PRIMARY KEY, document_id INTEGER NOT NULL REFERENCES documenten (id), pagina INTEGER, wat_er_staat TEXT, juiste_waarde TEXT, bedrag_cent INTEGER, waarom TEXT, afhandeling TEXT, " +
    "zekerheid TEXT NOT NULL DEFAULT 'zeker' CHECK (zekerheid IN ('zeker', 'vermoeden')), vraag TEXT, antwoord TEXT) STRICT; " +
    "INSERT INTO fouten_oud SELECT id, document_id, pagina, wat_er_staat, juiste_waarde, bedrag_cent, waarom, afhandeling, CASE WHEN zekerheid = 'vraag' THEN 'vermoeden' ELSE zekerheid END, vraag, antwoord FROM fouten; " +
    "DROP TABLE fouten; ALTER TABLE fouten_oud RENAME TO fouten; CREATE INDEX fouten_document ON fouten (document_id); " +
    "UPDATE documenten SET nagekeken = '2026-01-01' WHERE id = 1; PRAGMA user_version = 7; COMMIT;"
[void](Invoke-Db $old)
$setup = Invoke-Db "SELECT (SELECT user_version FROM pragma_user_version) || '|' || (SELECT count(*) FROM fouten) || '|' || (SELECT count(*) FROM sqlite_schema WHERE name LIKE 'nagekeken_fouten%') || '|' || (SELECT sql LIKE '%''vraag''%' FROM sqlite_schema WHERE name = 'fouten');"
$rowsBefore = Invoke-Db $allFouten
$r = Invoke-Werkmap 'vragen' @('-Project', $pc)
$after = Invoke-Db "SELECT (SELECT user_version FROM pragma_user_version) || '|' || (SELECT count(*) FROM fouten) || '|' || (SELECT count(*) FROM sqlite_schema WHERE name LIKE 'nagekeken_fouten%') || '|' || (SELECT sql LIKE '%''vraag''%' FROM sqlite_schema WHERE name = 'fouten') || '|' || (SELECT count(*) FROM sqlite_schema WHERE name = 'fouten_document') || '|' || (SELECT count(*) FROM pragma_foreign_key_check) || '|' || (SELECT nagekeken FROM documenten WHERE id = 1);"
Test-That 'DB-11 TASK-100 setup: a database of layout 7 with fouten rows, the old CHECK and a mark (the triggers of fouten are gone, as a copy of the table leaves them)' ($setup -match '^7\|\d\d+\|0\|0$') $setup
Test-That 'DB-11 TASK-100 the next verb upgrades it to layout 8: the third level in the CHECK, the index and the triggers back, the mark kept, the foreign keys whole' (
    $r.code -eq 0 -and $after -match '^8\|\d+\|2\|1\|1\|0\|2026-01-01$' -and $after.Split('|')[1] -eq $setup.Split('|')[1]) "$after / $(Show $r)"
Test-That 'DB-11 TASK-100 every row of fouten is still there with the same number and the same values' ((Invoke-Db $allFouten) -ceq $rowsBefore) ''
$ins = Invoke-Db "INSERT INTO fouten (document_id, wat_er_staat, zekerheid, vraag) VALUES (1, 'migratie', 'vraag', 'x'); SELECT zekerheid FROM fouten WHERE wat_er_staat = 'migratie'; DELETE FROM fouten WHERE wat_er_staat = 'migratie';"
Test-That 'DB-11 TASK-100 the table takes the level vraag now' ($ins -eq 'vraag') $ins
[void](Invoke-Werkmap 'vragen' @('-Project', $pc))
Test-That 'DB-11 TASK-100 a second verb changes nothing (idempotent)' ((Invoke-Db $allFouten) -ceq $rowsBefore -and (Invoke-Db 'SELECT user_version FROM pragma_user_version;') -eq '8') ''

"twijfelvragen: $fail failure(s)"
exit $(if ($fail) { 1 } else { 0 })
