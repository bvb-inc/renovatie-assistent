# Tests EXP-19 (TASK-55): the mark "nagekeken" of a Document is a column of documenten (documenten.nagekeken) and the database
# itself clears it, in one place (triggers), on every change that reopens a part of the check: a re-read, a line, a link
# (koppel), an Akkoord, a total, a Factuur, a Correctie, the replacement of a Document, a Fout that is changed, answered or
# handled, the Fase of a Vordering and the coordination fee of the Project. The first test is the path found in the trial
# t52-r1 (Vordering 7.1): a Fout that covered a gap, stored again with another amount, left the mark on an open Document.
# The upgrade of an older database (marks in instellingen) is tested too.
# Made-up data only. Windows PowerShell 5.1 compatible; ASCII only.
param(
    [string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1')
)
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) { "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3"; exit 1 }
Add-Type -Namespace TestNagekeken -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestNagekeken.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('nagekeken-test-' + [guid]::NewGuid().ToString('N'))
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
function Show([hashtable]$r) { return "code=$($r.code) out=$($r.out) err=$($r.err)" }
$n = 0
function Save-Lezing([string]$json, [string[]]$extra = @()) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' (@('-Bestand', $path) + $extra)
}
$db = Join-Path $w 'assistent.db'
function Invoke-Db([string]$sql) { return (($sql | & $env:ASSISTENT_SQLITE3 -batch $db) -join "`n").Trim() }
function Test-Marked([string]$fp) { return (Invoke-Db "SELECT nagekeken IS NOT NULL FROM documenten WHERE vingerafdruk = '$fp';") -eq '1' }
function Close-Doc([string]$fp) { return Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp) }
# The ground truth of the check: the open parts of a Document as the controle lists them (the Excel is slow).
$xlsx = Join-Path $w 'rapport.xlsx'
$lees = Join-Path $PSScriptRoot '..\plugins\assistent-basis\scripts\lees.ps1'
function Get-NietAf([string]$fp) {
    [void](Invoke-Werkmap 'excel' @('-Project', 'TS55-A', '-Bestand', $xlsx))
    $text = (Invoke-Ps $lees @($xlsx, '-MaxTekens', '400000')).out
    $name = [regex]::Escape("$($fp.Substring(0, 4)).pdf")
    return @($text -split "`r?`n" | Where-Object { $_ -match ('NIET NAGEKEKEN: ' + $name + ': .*niet afgesloten') }).Count -eq 1
}

function Get-NietAfProject([string]$code) { return Invoke-Werkmap 'excel' @('-Project', $code, '-Bestand', $xlsx) }
[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Nagekeken A', '-Code', 'TS55-A'))
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Nagekeken B', '-Code', 'TS55-B'))
$fpO = 'a5' * 32; $fpV = 'b5' * 32; $fpR = 'c5' * 32; $fpT = 'd5' * 32; $fpM = 'e5' * 32; $fpP = 'f5' * 32; $fpQ = 'a6' * 32; $fpX = 'b6' * 32; $fpB = 'c6' * 32
foreach ($fp in @($fpO, $fpV, $fpR, $fpT, $fpM, $fpP, $fpQ, $fpX)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS55-A', '-Vingerafdruk', $fp, '-Kopie', "Documenten\$($fp.Substring(0, 4)).pdf", '-Datum', '2026-01-10')) }
[void](Invoke-Werkmap 'document' @('-Project', 'TS55-B', '-Vingerafdruk', $fpB, '-Kopie', "Documenten\$($fpB.Substring(0, 4)).pdf", '-Datum', '2026-01-10'))

# Offerte O: a Post and a meerwerk Post. Vordering V: one line. R: a reading that does not add up (a gap). T: only a printed total.
# M: a mail without amounts (the Akkoord). P and Q: two versions of one Offerte. X: a Document of another kind, never tied to the rest.
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2.1`", `"tekst`": `"Extra dakraam`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"soort`": `"meerwerk`" } ] }"
Test-That 'setup: the Offerte with a Post and a meerwerk Post is stored' ($r.code -eq 0) (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV`", `"vordering`": { `"project`": `"TS55-A`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 5000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }"
Test-That 'setup: the Vordering with one line is stored' ($r.code -eq 0) (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpR`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"9.9`", `"tekst`": `"Muurwerk`", `"prijs_cent`": 120000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 500000 } ] }" @('-TeltNietOp')
Test-That 'setup: a reading that does not add up is stored' ($r.code -eq 0) (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpT`", `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 0 } ] }"
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpM`", `"posten`": [], `"totalen`": [] }" @('-GeenBedragen', '-Reden', 'een mail')
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpP`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"5.1`", `"tekst`": `"Tuinpad`", `"prijs_cent`": 70000, `"btw_bp`": 600 } ] }"
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpQ`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"5.1`", `"tekst`": `"Terras`", `"prijs_cent`": 80000, `"btw_bp`": 600 } ] }"
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpX`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"6.1`", `"tekst`": `"Schilderwerk`", `"prijs_cent`": 33000, `"btw_bp`": 600 } ] }"
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpB`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Heel ander werk`", `"prijs_cent`": 12000, `"btw_bp`": 600 } ] }"
$postId = Invoke-Db "SELECT id FROM posten WHERE tekst = 'Sloopwerk' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpO');"
$meerId = Invoke-Db "SELECT id FROM posten WHERE tekst = 'Extra dakraam';"
$regelId = Invoke-Db "SELECT id FROM vorderingsregels;"
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelId, '-Post', $postId, '-Door', 'Claude'))
# The gap of R is raised as a Vermoeden tied to it (same page, same amount).
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpR, '-Pagina', '1', '-WatErStaat', 'Het eindtotaal klopt niet met de regels', '-Bedrag', '380000', '-Waarom', 'het gedrukte totaal is 3800,00 te hoog', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het eindtotaal?')
Test-That 'setup: a Vermoeden tied to the gap of R is stored' ($r.code -eq 0) (Show $r)
function Close-All {
    $out = @()
    foreach ($fp in @($fpO, $fpV, $fpR, $fpT, $fpM, $fpP, $fpQ, $fpX, $fpB)) { $r = Close-Doc $fp; if ($r.code -ne 0) { $out += "$($fp.Substring(0, 4)): $($r.out)" } }
    return $out
}
$failed = Close-All
Test-That 'setup: every Document closes' ($failed.Count -eq 0) ($failed -join "`n")
Test-That 'TASK-55 the mark is a column of documenten (nagekeken) and instellingen holds no nagekeken key' ((Test-Marked $fpO) -and (Test-Marked $fpR) -and (Invoke-Db "SELECT count(*) FROM instellingen WHERE sleutel LIKE 'nagekeken:%';") -eq '0') (Invoke-Db "SELECT group_concat(vingerafdruk || '=' || coalesce(nagekeken, '-')) FROM documenten;")

# ---- the path of t52-r1: a Fout that covered a gap is stored again with another amount; the gap is open again
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpR, '-Pagina', '1', '-WatErStaat', 'Het eindtotaal klopt niet met de regels', '-Bedrag', '223551', '-Waarom', 'het gat is een ander bedrag', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het eindtotaal?')
Test-That 'TASK-55 EXP-19 AC1 the t52 path: the same Fout stored again with another amount (it no longer covers the gap) reopens the Document' ($r.out -match 'bijgewerkt' -and -not (Test-Marked $fpR) -and (Test-Marked $fpB) -and (Get-NietAf $fpR)) "$(Show $r) marked=$(Test-Marked $fpR)"
$r = Close-Doc $fpR
Test-That 'TASK-55 EXP-19 AC1 and nagekeken refuses it, naming the gap, until the Fout covers it again' ($r.code -ne 0 -and $r.out -match 'telt niet op' -and -not (Test-Marked $fpR)) (Show $r)
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpR, '-Pagina', '1', '-WatErStaat', 'Het eindtotaal klopt niet met de regels', '-Bedrag', '380000', '-Waarom', 'het gat is weer dit bedrag', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het eindtotaal?'))
$r = Close-Doc $fpR
Test-That 'TASK-55 EXP-19 AC1 with the amount of the gap again it closes' ($r.code -eq 0 -and (Test-Marked $fpR)) (Show $r)

# ---- every other change that reopens a part (one test each; the other Documents stay closed)
$fid = Invoke-Db "SELECT id FROM fouten WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpR') AND wat_er_staat = 'Het eindtotaal klopt niet met de regels';"
$r = Invoke-Werkmap 'bevestig' @('-Fout', $fid, '-Antwoord', 'Ja, het klopt niet', '-Bedrag', '370000')
Test-That 'TASK-55 EXP-19 AC2 the answer of the user to a Vermoeden (bevestig, with another amount) reopens its Document' ($r.code -eq 0 -and -not (Test-Marked $fpR) -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpT) -and (Test-Marked $fpB)) (Show $r)
# The answer keeps its amount (a re-read never changes it); put the covering amount back by hand, then close again.
[void](Invoke-Db "UPDATE fouten SET bedrag_cent = 380000 WHERE id = $fid;")
$r = Close-Doc $fpR
Test-That 'setup: with the amount of the gap the Fout covers it again and the Document closes' ($r.code -eq 0 -and (Test-Marked $fpR)) (Show $r)
# TASK-66: the Fout holds the answer of the user (bevestig above), so only the user closes it (TASK-89: a close of the Expert never replaces his answer).
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $fid, '-Afhandeling', 'De gebruiker trekt dit in: het totaal is juist', '-Door', 'gebruiker')
Test-That 'TASK-55 EXP-19 AC2 a Fout that is withdrawn or handled (afhandeling) reopens its Document' ($r.code -eq 0 -and -not (Test-Marked $fpR) -and -not (Test-Marked $fpO) -and (Test-Marked $fpB)) (Show $r)
[void](Invoke-Db "UPDATE fouten SET afhandeling = NULL WHERE id = $fid;")
$r = Close-Doc $fpR
[void](Invoke-Db "DELETE FROM fouten WHERE id = $fid;")
Test-That 'TASK-55 EXP-19 AC2 a Fout that is deleted reopens its Document' ($r.code -eq 0 -and -not (Test-Marked $fpR)) (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpR, '-Pagina', '1', '-WatErStaat', 'Het eindtotaal klopt niet met de regels', '-Bedrag', '380000', '-Waarom', 'het gat', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het eindtotaal?')
$failed = Close-All
Test-That 'setup: everything is closed again' ($failed.Count -eq 0 -and (Test-Marked $fpR) -and (Test-Marked $fpO)) ($failed -join "`n")

$r = Invoke-Werkmap 'akkoord' @('-Rij', $meerId, '-Vingerafdruk', $fpM)
Test-That 'TASK-55 EXP-19 AC2 an Akkoord on a meerwerk Post reopens every Document of its Project, not those of another Project' ($r.code -eq 0 -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpT) -and -not (Test-Marked $fpX) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)
$r = Invoke-Werkmap 'akkoord' @('-Rij', $meerId, '-Geen')
Test-That 'TASK-55 EXP-19 AC2 removing the Akkoord (-Geen) reopens it too' ($r.code -eq 0 -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpX) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)

$r = Invoke-Werkmap 'fase' @('-Project', 'TS55-A', '-Nummer', '1', '-Fase', 'verstuurd')
Test-That 'TASK-55 EXP-19 AC2 a Fase of a Vordering reopens every Document of its Project' ($r.code -eq 0 -and -not (Test-Marked $fpV) -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpT) -and -not (Test-Marked $fpX) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)

$r = Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS55-A', '-Aandeel', '350', '-Telt', 'alles')
Test-That 'TASK-55 EXP-19 AC2 the coordination fee of a Project reopens every Document of that Project, not those of another Project' ($r.code -eq 0 -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpX) -and -not (Test-Marked $fpT) -and -not (Test-Marked $fpM) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)
$r = Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS55-A', '-Aandeel', '350', '-Telt', 'alles')
Test-That 'TASK-55 EXP-19 AC2 the same fee stored again changes nothing and reopens nothing' ($r.code -eq 0 -and (Test-Marked $fpO) -and (Test-Marked $fpX)) (Show $r)

$r = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpP, '-Nieuw', $fpQ)
Test-That 'TASK-55 EXP-19 AC2 vervangen reopens the old and the new Document, and every Document of the Project, not those of another Project' ($r.code -eq 0 -and -not (Test-Marked $fpP) -and -not (Test-Marked $fpQ) -and -not (Test-Marked $fpX) -and -not (Test-Marked $fpO) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)

$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpM, '-Nummer', 'F-55', '-Vordering', '1', '-Bedrag', '60000', '-Btw', '3600')
Test-That 'TASK-55 EXP-19 AC2 a factuur reopens the Document of the Factuur and the Vordering it links to' ($r.code -eq 0 -and -not (Test-Marked $fpM) -and -not (Test-Marked $fpV) -and -not (Test-Marked $fpX) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpM, '-Nummer', 'F-55', '-Bedrag', '70000')
Test-That 'TASK-55 EXP-19 AC2 a changed Factuur (another amount) reopens them again' ($r.code -eq 0 -and -not (Test-Marked $fpM) -and -not (Test-Marked $fpV)) (Show $r)
[void](Close-All)

$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', $postId, '-Veld', 'prijs_cent', '-Waarde', '90000', '-Reden', 'afspraak')
Test-That 'TASK-55 EXP-19 AC2 a correctie reopens the Document of the row and the Documents tied to it' ($r.code -eq 0 -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpV) -and -not (Test-Marked $fpX) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)
$r = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelId, '-Post', $meerId, '-Door', 'gebruiker')
Test-That 'TASK-55 EXP-19 AC2 a koppel reopens the Document of the line and the Document of the Post' ($r.code -eq 0 -and -not (Test-Marked $fpV) -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpX) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpX`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"6.1`", `"tekst`": `"Schilderwerk`", `"prijs_cent`": 33000, `"btw_bp`": 600 } ] }"
Test-That 'TASK-55 EXP-19 AC2 an identical re-read still reopens its Project, not another Project' ($r.code -eq 0 -and -not (Test-Marked $fpX) -and -not (Test-Marked $fpO) -and -not (Test-Marked $fpT) -and (Test-Marked $fpB)) (Show $r)
[void](Close-All)
$r = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelId, '-Post', '99999', '-Door', 'gebruiker')
$r2 = Invoke-Werkmap 'fase' @('-Project', 'TS55-A', '-Nummer', '9', '-Fase', 'verstuurd')
Test-That 'TASK-55 EXP-19 a change that the script refuses reopens nothing' ($r.code -ne 0 -and $r2.code -ne 0 -and (Test-Marked $fpV) -and (Test-Marked $fpO) -and (Test-Marked $fpX)) ''

# ---- TASK-69 item 7: the ties reach the linked Post's Document, and chains of more than one link
# Project C: O (an Offerte), P (a later Offerte whose line counts as a Post of O), V (a Vordering that charges that Post of O), Y (unrelated).
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Nagekeken C', '-Code', 'TS55-C'))
$fpO2 = 'a7' * 32; $fpP2 = 'b7' * 32; $fpV2 = 'c7' * 32; $fpY2 = 'd7' * 32; $fpZ1 = 'e7' * 32; $fpZ2 = 'f7' * 32; $fpF2 = 'a8' * 32
foreach ($fp in @($fpO2, $fpP2, $fpV2, $fpY2, $fpZ1, $fpZ2, $fpF2)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS55-C', '-Vingerafdruk', $fp, '-Kopie', "Documenten\$($fp.Substring(0, 4)).pdf", '-Datum', '2026-01-10')) }
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpO2`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Dakwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpP2`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Dakwerk herzien`", `"prijs_cent`": 110000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV2`", `"vordering`": { `"project`": `"TS55-C`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Dakwerk`", `"aandeel_bp`": 5000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpY2`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"2.1`", `"tekst`": `"Tuinhek`", `"prijs_cent`": 20000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpF2`", `"posten`": [], `"totalen`": [] }" @('-GeenBedragen', '-Reden', 'een factuur'))
$postO2 = Invoke-Db "SELECT id FROM posten WHERE tekst = 'Dakwerk' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpO2');"
$postP2 = Invoke-Db "SELECT id FROM posten WHERE tekst = 'Dakwerk herzien';"
$regelV2 = Invoke-Db "SELECT r.id FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id WHERE v.document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpV2');"
$r1 = Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', $postP2, '-Post', $postO2, '-Door', 'gebruiker')
$r2 = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelV2, '-Post', $postO2, '-Door', 'gebruiker')
Test-That 'setup: the line of P and the line of V both count as the Post of O' ($r1.code -eq 0 -and $r2.code -eq 0) "$(Show $r1) $(Show $r2)"
$r3 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'F-69', '-Vordering', '1', '-Bedrag', '60000', '-Btw', '3600')
Test-That 'setup: a Factuur on the Vordering V' ($r3.code -eq 0) (Show $r3)
function Close-C { $o = @(); foreach ($fp in @($fpO2, $fpP2, $fpV2, $fpY2, $fpF2)) { $r = Close-Doc $fp; if ($r.code -ne 0) { $o += "$($fp.Substring(0, 4)): $($r.out)" } }; return $o }
$failed = Close-C
Test-That 'setup: the Documents of Project C close' ($failed.Count -eq 0 -and (Test-Marked $fpO2) -and (Test-Marked $fpP2) -and (Test-Marked $fpV2) -and (Test-Marked $fpY2)) ($failed -join "`n")
[void](Invoke-Db "UPDATE posten SET prijs_cent = 111000 WHERE id = $postP2;")
Test-That 'TASK-69 EXP-19 item 7 a change of P reopens O (its linked Post) and V (a chain of two links: P-O-V), and the other Documents of the Project, not those of another Project' (-not (Test-Marked $fpP2) -and -not (Test-Marked $fpO2) -and -not (Test-Marked $fpV2) -and -not (Test-Marked $fpY2) -and (Test-Marked $fpB)) "P=$(Test-Marked $fpP2) O=$(Test-Marked $fpO2) V=$(Test-Marked $fpV2) Y=$(Test-Marked $fpY2)"
Test-That 'TASK-69 EXP-19 item 7 a chain of three links (P-O-V-Factuur): the Factuur is open again too' (-not (Test-Marked $fpF2)) ''
[void](Close-C)
[void](Invoke-Db "UPDATE vorderingsregels SET bedrag_cent = 51000 WHERE id = $regelV2;")
Test-That 'TASK-69 EXP-19 item 7 the other way: a change of the line of V reopens O, P and the rest of the Project' (-not (Test-Marked $fpV2) -and -not (Test-Marked $fpO2) -and -not (Test-Marked $fpP2) -and -not (Test-Marked $fpY2) -and (Test-Marked $fpB)) "P=$(Test-Marked $fpP2) O=$(Test-Marked $fpO2) V=$(Test-Marked $fpV2) Y=$(Test-Marked $fpY2)"
[void](Close-C)
[void](Invoke-Db "DELETE FROM posten WHERE id = $postP2;")
Test-That 'TASK-69 EXP-19 item 7 deleting the line of P (it links to a Post of O) reopens O and V, and the rest of the Project, not another Project' (-not (Test-Marked $fpP2) -and -not (Test-Marked $fpO2) -and -not (Test-Marked $fpV2) -and -not (Test-Marked $fpY2) -and (Test-Marked $fpB)) "P=$(Test-Marked $fpP2) O=$(Test-Marked $fpO2) V=$(Test-Marked $fpV2) Y=$(Test-Marked $fpY2)"

# ---- TASK-69 item 1: no trigger reads the view document_banden (it is gone); the partial index documenten_gemerkt serves the clearing UPDATE
$viewUse = Invoke-Db "SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%' AND sql LIKE '%document_banden%';"
$idx = Invoke-Db "SELECT count(*) FROM sqlite_schema WHERE type = 'index' AND name = 'documenten_gemerkt' AND tbl_name = 'documenten';"
Test-That 'TASK-69 EXP-19 item 1 no trigger reads the view document_banden and the index documenten_gemerkt exists' ($viewUse -eq '0' -and $idx -eq '1') "triggers using the view=$viewUse index=$idx"

# ---- TASK-69 items 2 and 5: the script's own closing text can not be written by hand; a script-closed Fout that is stored again reopens
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpY2, '-Pagina', '1', '-WatErStaat', 'Hek te duur', '-Bedrag', '1500', '-Waarom', 'prijs wijkt af'))
$fidY = Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat = 'Hek te duur';"
[void](Close-C)
$r1 = Invoke-Werkmap 'afhandeling' @('-Fout', $fidY, '-Afhandeling', 'gesloten door het script: de regel klopt inmiddels')
$r2 = Invoke-Werkmap 'afhandeling' @('-Fout', $fidY, '-Afhandeling', '  Gesloten Door Het Script: x')
Test-That 'TASK-69 EXP-19 item 2 the afhandeling verb refuses the script closing text (also in capitals, after spaces): the Fout stays open and the Document stays closed' ($r1.code -ne 0 -and $r2.code -ne 0 -and (Invoke-Db "SELECT afhandeling IS NULL FROM fouten WHERE id = $fidY;") -eq '1' -and (Test-Marked $fpY2)) "$(Show $r1) $(Show $r2)"
[void](Invoke-Db "UPDATE fouten SET afhandeling = 'gesloten door het script: de regel klopt inmiddels' WHERE id = $fidY;")
Test-That 'TASK-69 EXP-19 item 2 a real script closing does not reopen the Document (trigger side)' (Test-Marked $fpY2) ''
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpY2, '-Pagina', '1', '-WatErStaat', 'Hek te duur', '-Bedrag', '1500', '-Waarom', 'prijs wijkt af')
Test-That 'TASK-69 item 5 EXP-19: the same Fout stored again after the script closed it is open again, and its Document is open again' ($r.code -eq 0 -and (Invoke-Db "SELECT afhandeling IS NULL FROM fouten WHERE id = $fidY;") -eq '1' -and -not (Test-Marked $fpY2)) (Show $r)

# ---- TASK-69 item 3: the report clears the marks it does not believe, all of them
foreach ($fp in @($fpZ1, $fpZ2)) { [void](Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"9.9`", `"tekst`": `"Muur`", `"prijs_cent`": 120000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 500000 } ] }" @('-TeltNietOp')) }
[void](Invoke-Db "UPDATE documenten SET nagekeken = '2026-01-01' WHERE vingerafdruk IN ('$fpZ1', '$fpZ2');")
[void](Get-NietAfProject 'TS55-C')
Test-That 'TASK-69 EXP-19 item 3 a report clears the marks of two Documents with open parts together' (-not (Test-Marked $fpZ1) -and -not (Test-Marked $fpZ2)) ''
$r = Close-Doc $fpZ1
Test-That 'TASK-69 EXP-19 item 6 nagekeken on a Document with an open part is refused and leaves no mark' ($r.code -ne 0 -and -not (Test-Marked $fpZ1)) (Show $r)

# ---- a mark can never stay on a Document with an open part (also by a way the triggers do not know)
[void](Invoke-Db "UPDATE documenten SET nagekeken = '2026-01-01' WHERE vingerafdruk = '$fpR';")
[void](Invoke-Db "DELETE FROM fouten WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpR') AND pagina = 1;")
[void](Invoke-Db "UPDATE documenten SET nagekeken = '2026-01-01' WHERE vingerafdruk = '$fpR';")
$niet = Get-NietAf $fpR
Test-That 'TASK-55 EXP-19 AC3 a mark that sits on a Document with an open gap is not believed: the Overzicht lists it, and the mark is removed' ($niet -and -not (Test-Marked $fpR)) "niet=$niet marked=$(Test-Marked $fpR)"

# ---- the upgrade of an older database: the layout without the column, the marks in instellingen
$old = Invoke-Db "SELECT group_concat(name, ' ') FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%';"
Test-That 'TASK-55 the layout has the triggers that clear the mark, and no view' ($old -match 'nagekeken' -and (Invoke-Db "SELECT count(*) FROM sqlite_schema WHERE type = 'view' AND name = 'document_banden';") -eq '0') $old
$dropSql = Invoke-Db "SELECT group_concat('DROP ' || upper(type) || ' ' || name || ';', ' ') FROM sqlite_schema WHERE (type = 'trigger' AND name LIKE 'nagekeken%') OR (type = 'view' AND name = 'document_banden') OR (type = 'index' AND name = 'documenten_gemerkt');"
$fpsOpen = @($fpO, $fpV, $fpT)
$marks = ($fpsOpen | ForEach-Object { "INSERT INTO instellingen (sleutel, waarde) VALUES ('nagekeken:$_', '2026-12-01');" }) -join ' '
$rowsBefore = Invoke-Db "SELECT (SELECT count(*) FROM documenten) || '|' || (SELECT count(*) FROM posten) || '|' || (SELECT count(*) FROM vorderingsregels) || '|' || (SELECT count(*) FROM fouten) || '|' || (SELECT count(*) FROM totalen) || '|' || (SELECT count(*) FROM facturen) || '|' || (SELECT count(*) FROM correcties) || '|' || (SELECT count(*) FROM vorderingen) || '|' || (SELECT count(*) FROM projecten);"
[void](Invoke-Db "INSERT INTO instellingen (sleutel, waarde) VALUES ('hoofdmap', 'C:\Werk');")
[void](Invoke-Db "$dropSql ALTER TABLE documenten DROP COLUMN nagekeken; $marks PRAGMA user_version = 5;")
$shape = Invoke-Db "SELECT (SELECT count(*) FROM pragma_table_info('documenten') WHERE name = 'nagekeken') || '|' || (SELECT count(*) FROM instellingen WHERE sleutel LIKE 'nagekeken:%') || '|' || (SELECT user_version FROM pragma_user_version);"
Test-That 'setup: a database in the older layout (version 5, marks in instellingen)' ($shape -eq '0|3|5') $shape
$r = Invoke-Werkmap 'waarden' @('-Project', 'TS55-A')
$after = Invoke-Db "SELECT (SELECT count(*) FROM pragma_table_info('documenten') WHERE name = 'nagekeken') || '|' || (SELECT count(*) FROM instellingen WHERE sleutel LIKE 'nagekeken:%') || '|' || (SELECT user_version FROM pragma_user_version) || '|' || (SELECT count(*) FROM documenten WHERE nagekeken IS NOT NULL) || '|' || (SELECT waarde FROM instellingen WHERE sleutel = 'hoofdmap');"
Test-That 'TASK-55 DB the next verb upgrades it: the column is there, the old marks are cleared (never carried as a possibly false mark), the other settings stay' ($r.code -eq 0 -and $after -eq '1|0|8|0|C:\Werk') "$after $(Show $r)"
$rowsAfter = Invoke-Db "SELECT (SELECT count(*) FROM documenten) || '|' || (SELECT count(*) FROM posten) || '|' || (SELECT count(*) FROM vorderingsregels) || '|' || (SELECT count(*) FROM fouten) || '|' || (SELECT count(*) FROM totalen) || '|' || (SELECT count(*) FROM facturen) || '|' || (SELECT count(*) FROM correcties) || '|' || (SELECT count(*) FROM vorderingen) || '|' || (SELECT count(*) FROM projecten);"
Test-That 'TASK-55 DB the upgrade loses no row' ($rowsAfter -eq $rowsBefore) "before=$rowsBefore after=$rowsAfter"
$trig = Invoke-Db "SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%';"
Test-That 'TASK-55 DB the upgrade brings the triggers back (and no view)' ([int]$trig -ge 10 -and (Invoke-Db "SELECT count(*) FROM sqlite_schema WHERE type = 'view' AND name = 'document_banden';") -eq '0') $trig
$r = Close-Doc $fpT
Test-That 'TASK-55 DB on the upgraded database a Document closes again, with the mark in its column' ($r.code -eq 0 -and (Test-Marked $fpT)) (Show $r)
$r = Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS55-A', '-Aandeel', '400', '-Telt', 'alles')
Test-That 'TASK-55 DB and on the upgraded database a change reopens it' ($r.code -eq 0 -and -not (Test-Marked $fpT)) (Show $r)

# ---- TASK-69 item 4 (DB-11): an upgrade with a table copy, on a database that already holds the view and the triggers
# (the copy of vorderingen: its old layout has the number as an integer). SQLite 3.55 refuses to rename a table that a view or a
# trigger names, so the upgrade must drop them first and bring them back. Also item 5: old marks go on every upgrade below 6.
# The view of version 6 (it named vorderingen), and the triggers as they are now.
$oldView = "CREATE VIEW document_banden (doc, ander) AS SELECT id, id FROM documenten UNION SELECT v.document_id, p.document_id FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id JOIN posten p ON p.id = r.post_id;"
$objects = $oldView + ' ' + (Invoke-Db "SELECT group_concat(sql || ';', ' ') FROM (SELECT sql FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%' ORDER BY name);")
$dropSql = Invoke-Db "SELECT group_concat('DROP ' || upper(type) || ' ' || name || ';', ' ') FROM sqlite_schema WHERE (type = 'trigger' AND name LIKE 'nagekeken%') OR (type = 'view' AND name = 'document_banden');"
$oldVord = "CREATE TABLE vorderingen_oud (id INTEGER PRIMARY KEY, project_id INTEGER NOT NULL REFERENCES projecten (id), document_id INTEGER NOT NULL REFERENCES documenten (id), nummer INTEGER NOT NULL, datum TEXT, fase TEXT, fase_sinds TEXT, UNIQUE (project_id, nummer)); " +
    "INSERT INTO vorderingen_oud SELECT id, project_id, document_id, CAST(nummer AS INTEGER), datum, fase, fase_sinds FROM vorderingen; DROP TABLE vorderingen; ALTER TABLE vorderingen_oud RENAME TO vorderingen;"
$vordBefore = Invoke-Db "SELECT group_concat(id || ':' || nummer, ',') FROM (SELECT id, nummer FROM vorderingen ORDER BY id);"
$tmp = Join-Path $base 'oud.sql'
[IO.File]::WriteAllText($tmp, "PRAGMA foreign_keys = OFF; BEGIN; $dropSql $oldVord $objects INSERT INTO instellingen (sleutel, waarde) VALUES ('nagekeken:old', '2026-12-01'); PRAGMA user_version = 5; COMMIT;", (New-Object Text.UTF8Encoding $false))
$null = (Get-Content -Raw $tmp) | & $env:ASSISTENT_SQLITE3 -batch $db
$shape = Invoke-Db "SELECT (SELECT type FROM pragma_table_info('vorderingen') WHERE name = 'nummer') || '|' || (SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%') || '|' || (SELECT count(*) FROM sqlite_schema WHERE name = 'document_banden') || '|' || (SELECT count(*) FROM pragma_table_info('documenten') WHERE name = 'nagekeken') || '|' || (SELECT user_version FROM pragma_user_version);"
Test-That 'setup: an older layout with the vorderingen copy to do, the column already there, and the view and the triggers present' ($shape -match '^INTEGER\|([1-9]\d*)\|1\|1\|5$') $shape
$r = Invoke-Werkmap 'waarden' @('-Project', 'TS55-A')
$after = Invoke-Db "SELECT (SELECT type FROM pragma_table_info('vorderingen') WHERE name = 'nummer') || '|' || (SELECT count(*) FROM sqlite_schema WHERE name = 'document_banden') || '|' || (SELECT user_version FROM pragma_user_version) || '|' || (SELECT count(*) FROM instellingen WHERE sleutel LIKE 'nagekeken:%');"
$trigAfter = Invoke-Db "SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%';"
$vordAfter = Invoke-Db "SELECT group_concat(id || ':' || nummer, ',') FROM (SELECT id, nummer FROM vorderingen ORDER BY id);"
Test-That 'TASK-69 item 4 DB-11 the upgrade with a table copy works with the view and the triggers present: they are dropped first and are back, no Vordering lost' ($r.code -eq 0 -and $after -eq 'TEXT|0|8|0' -and [int]$trigAfter -ge 10 -and $vordAfter -eq $vordBefore) "$after triggers=$trigAfter before=$vordBefore after=$vordAfter $(Show $r)"
Test-That 'TASK-69 item 5 DB-11 the old marks in instellingen are removed on every upgrade below 6, also when the column is already there' ($after -match '\|0$') $after
$r = Close-Doc $fpV
Test-That 'TASK-69 DB-11 item 4 the triggers work again after that upgrade' ($r.code -eq 0 -and (Test-Marked $fpV)) (Show $r)

# ---- TASK-69 DB-11: a database of version 6 (the OLD view, the OLD triggers that follow it, the old index, marks in the column) is upgraded to 7
$fullTrig = Invoke-Db "SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%';"
$dropAll = Invoke-Db "SELECT group_concat('DROP TRIGGER ' || name || ';', ' ') FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%';"
$guardOld = 'EXISTS (SELECT 1 FROM documenten WHERE nagekeken IS NOT NULL)'
$clearOld = 'UPDATE documenten SET nagekeken = NULL WHERE nagekeken IS NOT NULL AND id IN (SELECT ander FROM document_banden WHERE doc IN ({0}));'
$oldTriggers = "CREATE TRIGGER nagekeken_posten_gewijzigd AFTER UPDATE ON posten WHEN $guardOld BEGIN $($clearOld -f 'SELECT OLD.document_id UNION SELECT NEW.document_id') END; " +
    "CREATE TRIGGER nagekeken_regels_gewijzigd AFTER UPDATE ON vorderingsregels WHEN $guardOld BEGIN $($clearOld -f 'SELECT document_id FROM vorderingen WHERE id = NEW.vordering_id') END; " +
    "CREATE INDEX IF NOT EXISTS documenten_nagekeken ON documenten (id) WHERE nagekeken IS NOT NULL;"
[void](Invoke-Db "UPDATE documenten SET nagekeken = '2026-12-01' WHERE id IN (SELECT id FROM documenten LIMIT 3);")
[void](Invoke-Db "$dropAll DROP INDEX IF EXISTS documenten_gemerkt; $oldView $oldTriggers PRAGMA user_version = 6;")
$setup = Invoke-Db "SELECT (SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%' AND sql LIKE '%document_banden%') || '|' || (SELECT user_version FROM pragma_user_version) || '|' || (SELECT count(*) FROM documenten WHERE nagekeken IS NOT NULL);"
Test-That 'setup: DB-11 a version 6 database with the old view, two old triggers that use it, the old index and three marks' ($setup -eq '2|6|3') $setup
$r = Invoke-Werkmap 'waarden' @('-Project', 'TS55-A')
$after = Invoke-Db "SELECT (SELECT count(*) FROM sqlite_schema WHERE name = 'document_banden') || '|' || (SELECT user_version FROM pragma_user_version) || '|' || (SELECT count(*) FROM documenten WHERE nagekeken IS NOT NULL) || '|' || (SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken%') || '|' || (SELECT count(*) FROM sqlite_schema WHERE type = 'trigger' AND sql LIKE '%document_banden%') || '|' || (SELECT count(*) FROM sqlite_schema WHERE type = 'index' AND name = 'documenten_gemerkt') || '|' || (SELECT count(*) FROM sqlite_schema WHERE name = 'documenten_nagekeken');"
Test-That 'TASK-69 DB-11 version 6 to 7: the view and the old triggers are gone and every new trigger is there, the marks are cleared, the new index replaces the old one' ($r.code -eq 0 -and $after -eq "0|8|0|$fullTrig|0|1|0") "after=$after full=$fullTrig $(Show $r)"
$r = Close-Doc $fpT
$closedT = Test-Marked $fpT
[void](Invoke-Db "UPDATE posten SET prijs_cent = prijs_cent + 1 WHERE id = $postId;")
Test-That 'TASK-69 DB-11 EXP-19 after the version 6 to 7 upgrade a Document closes, and a change in its Project clears the mark' ($r.code -eq 0 -and $closedT -and -not (Test-Marked $fpT)) (Show $r)

# ---- TASK-69 EXP-19 item 6: a change that lands between the check and the mark of nagekeken. The test makes it happen: the moment the
# mark is set, a trigger adds a counted line of the Vordering without a Post (an open part). The verb must find it at its second check,
# refuse, and leave no mark (the first check saw nothing open, so only the second check can refuse with this text).
$fpV3 = 'a9' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS55-C', '-Vingerafdruk', $fpV3, '-Kopie', "Documenten\a9a9.pdf", '-Datum', '2026-01-10'))
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV3`", `"vordering`": { `"project`": `"TS55-C`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Dakwerk`", `"aandeel_bp`": 1000, `"bedrag_cent`": 10000, `"btw_bp`": 600 } ] } }"
$regelV3 = Invoke-Db "SELECT r.id FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id WHERE v.document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpV3');"
$postForV3 = Invoke-Db "SELECT min(id) FROM posten WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpO2');"
$k3 = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelV3, '-Post', $postForV3, '-Door', 'gebruiker')
Test-That 'setup: a second Vordering of Project C with one line, linked to a Post' ($r.code -eq 0 -and $k3.code -eq 0) "$(Show $r) $(Show $k3)"
$r = Close-Doc $fpV3
Test-That 'setup: that Vordering closes when nothing interferes' ($r.code -eq 0 -and (Test-Marked $fpV3)) (Show $r)
$vid3 = Invoke-Db "SELECT id FROM vorderingen WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpV3');"
[void](Invoke-Db "UPDATE documenten SET nagekeken = NULL WHERE vingerafdruk = '$fpV3'; CREATE TRIGGER zz_race AFTER UPDATE OF nagekeken ON documenten WHEN NEW.nagekeken IS NOT NULL AND NEW.vingerafdruk = '$fpV3' BEGIN INSERT INTO vorderingsregels (vordering_id, tekst, bedrag_cent, btw_bp, pagina) VALUES ($vid3, 'Loodgieter', 5000, 600, 1); END;")
$r = Close-Doc $fpV3
Test-That 'TASK-69 EXP-19 item 6 a change that lands right after the mark is set: the second check finds the open line, the verb refuses, no mark stays' ($r.code -ne 0 -and $r.out -match 'terwijl ik dit Document afsloot' -and -not (Test-Marked $fpV3)) (Show $r)
[void](Invoke-Db "DROP TRIGGER zz_race;")

# ---- TASK-69 EXP-19 item 1 (speed): in a large connected Project, 100 changed lines clear the marks in under 1 second. 40,000 Posten,
# 15,000 Vordering lines, every line linked to a Post, one Project with 340 Documents (all marked) and one marked Document of another
# Project (so the trigger works on every row). The old view took 3 seconds and more on this.
$big = Join-Path $base 'groot'
[void][IO.Directory]::CreateDirectory($big)
[void](Invoke-Ps $Script @('aanmaken', '-Werkmap', $big))
$bigDb = Join-Path $big 'assistent.db'
$gen = @"
INSERT INTO klanten(id,naam) VALUES (1,'K');
INSERT INTO projecten(id,klant_id,naam,code) VALUES (1,1,'P','SYN-1'),(2,1,'Q','SYN-2');
WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<340) INSERT INTO documenten(id,project_id,vingerafdruk,leesstaat) SELECT i,1,printf('%064x',i),'gelezen' FROM n;
INSERT INTO documenten(id,project_id,vingerafdruk,leesstaat) VALUES (999,2,printf('%064x',999),'gelezen');
WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<40000) INSERT INTO posten(id,document_id,tekst,prijs_cent,btw_bp,pagina,nummer) SELECT i,(i%300)+1,'t'||i,1000+i,600,1,'1.'||i FROM n;
UPDATE posten SET post_id = ((id-1)%300)+1 WHERE id>300;
WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<40) INSERT INTO vorderingen(id,project_id,document_id,nummer,datum) SELECT i,1,300+i,CAST(i AS TEXT),'2026-01-01' FROM n;
WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<15000) INSERT INTO vorderingsregels(vordering_id,post_id,tekst,bedrag_cent,btw_bp) SELECT (i%40)+1, (i%300)+1, 'r'||i, 100, 600 FROM n;
UPDATE documenten SET nagekeken = '2026-12-01';
"@
$null = $gen | & $env:ASSISTENT_SQLITE3 -batch $bigDb
$counts = (("SELECT (SELECT count(*) FROM posten) || '|' || (SELECT count(*) FROM vorderingsregels) || '|' || (SELECT count(*) FROM documenten WHERE nagekeken IS NOT NULL);") | & $env:ASSISTENT_SQLITE3 -batch $bigDb) -join ''
$sw = [Diagnostics.Stopwatch]::StartNew()
$null = "UPDATE vorderingsregels SET bedrag_cent = bedrag_cent + 1 WHERE id <= 100;" | & $env:ASSISTENT_SQLITE3 -batch $bigDb
$sw.Stop()
$left = (("SELECT (SELECT count(*) FROM documenten WHERE project_id = 1 AND nagekeken IS NOT NULL) || '|' || (SELECT count(*) FROM documenten WHERE project_id = 2 AND nagekeken IS NOT NULL);") | & $env:ASSISTENT_SQLITE3 -batch $bigDb) -join ''
Test-That 'TASK-69 EXP-19 item 1 in a large connected Project 100 changed lines clear every mark of the Project in under 1 second, and leave the other Project alone' ($counts -eq '40000|15000|341' -and $left -eq '0|1' -and $sw.ElapsedMilliseconds -lt 1000) "counts=$counts left=$left ms=$($sw.ElapsedMilliseconds)"

if ($fail -gt 0) { "$fail failed (test folder kept: $base)"; exit 1 }
[void][IO.Directory]::Delete($base, $true)
'all passed'
