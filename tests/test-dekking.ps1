# Tests EXP-19 at seam S2: the report never looks complete when a part of the check did not run, and the script, not the
# Expert's word, decides when a Document is closed. The Overzicht says first (row 2) what was not checked ("NIET NAGEKEKEN"),
# per Document with its first items, the whole list on the sheet "Niet nagekeken". The verb nagekeken refuses while a check
# of the Document is open and names each one; a change of the data under a closed Document opens it again.
# Made-up data only. Windows PowerShell 5.1 compatible; ASCII only.
param(
    [string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1'),
    [string]$Lees = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\scripts\lees.ps1')
)
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) { "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3"; exit 1 }
Add-Type -Namespace TestDekking -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestDekking.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('dekking-test-' + [guid]::NewGuid().ToString('N'))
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
function Invoke-Db([string]$sql) { return ($sql | & $env:ASSISTENT_SQLITE3 -batch $db) }
$xlsx = Join-Path $w 'rapport.xlsx'
# After a fresh excel run: the Overzicht column A by row number, the whole text of the workbook, and the answer of the verb.
function Get-Overzicht {
    $r = Invoke-Werkmap 'excel' @('-Project', 'TS17-DEK', '-Bestand', $xlsx)
    $list = (Invoke-Ps $Lees @($xlsx, '-Json')).out | ConvertFrom-Json
    $rows = @{}
    foreach ($c in @($list | Where-Object { $_.blad -eq 'Overzicht' -and $_.cel -match '^A\d+$' })) { $rows[[int]$c.cel.Substring(1)] = [string]$c.waarde }
    $text = (Invoke-Ps $Lees @($xlsx, '-MaxTekens', '400000')).out
    return @{ run = $r; rows = $rows; lines = @($rows.Keys | Sort-Object | ForEach-Object { $rows[$_] }); text = $text }
}

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Dekking', '-Code', 'TS17-DEK'))
$fpO = 'a2' * 32; $fpV = 'b2' * 32; $fpU = 'c2' * 32; $fpT = 'd2' * 32; $fpF = 'e2' * 32; $fpR = 'f2' * 32; $fpG = 'a3' * 32
foreach ($fp in @($fpO, $fpV, $fpU, $fpT, $fpF, $fpR, $fpG)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS17-DEK', '-Vingerafdruk', $fp, '-Kopie', "Documenten\$($fp.Substring(0, 4)).pdf", '-Datum', '2026-01-10')) }
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }"
Test-That 'setup: the Offerte is stored' ($r.code -eq 0) (Show $r)
$vregels = @(
    '{ "pagina": 1, "nummer": "7.1", "tekst": "Sloopwerk", "aandeel_bp": 5000, "bedrag_cent": 50000, "btw_bp": 600 }',
    '{ "pagina": 1, "nummer": "7.2", "tekst": "Iets anders", "aandeel_bp": 1000, "bedrag_cent": 10000, "btw_bp": 600 }',
    '{ "pagina": 2, "nummer": "7.3", "tekst": "Ander werk", "aandeel_bp": 1000, "bedrag_cent": 10000, "btw_bp": 600 }',
    '{ "pagina": 2, "nummer": "7.4", "tekst": "Nog werk", "aandeel_bp": 1000, "bedrag_cent": 10000, "btw_bp": 600 }',
    '{ "pagina": 3, "nummer": "7.5", "tekst": "Laatste werk", "aandeel_bp": 1000, "bedrag_cent": 10000, "btw_bp": 600 }')
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV`", `"vordering`": { `"project`": `"TS17-DEK`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ $($vregels -join ', ') ] } }"
Test-That 'setup: the Vordering with five lines is stored' ($r.code -eq 0) (Show $r)
# $fpU, $fpT, $fpF, $fpR stay unread for now.
$waarden = (Invoke-Werkmap 'waarden' @('-Project', 'TS17-DEK')).out | ConvertFrom-Json
$postId = [string](@(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fpO })[0].posten)[0].id)
$regelIds = @(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fpV })[0].vordering.regels | ForEach-Object { [string]$_.id })

# ---- the first row: the warning sits at row 2 and in front of the answer
$o = Get-Overzicht
Test-That 'EXP-19 row 2 of the Overzicht says the check is not complete, above the check line' ($o.rows[2] -match '^CONTROLE NIET VOLLEDIG: \d+ deel' -and $o.rows[3] -match '^(Controle: geen problemen|CONTROLE MISLUKT)') "$($o.rows[1]) / $($o.rows[2]) / $($o.rows[3])"
Test-That 'EXP-19 the excel answer starts with the warning' ($o.run.out -match '^NIET VOLLEDIG NAGEKEKEN: \d+ deel') (Show $o.run)
Test-That 'EXP-19 a Document that was never read is NIET NAGEKEKEN' (@($o.lines -match '^NIET NAGEKEKEN: .*nog niet gelezen').Count -gt 0) ($o.lines -join "`n")
Test-That 'EXP-19 a read Offerte the Expert never closed is NIET NAGEKEKEN' (@($o.lines -match '^NIET NAGEKEKEN: .*Expert heeft .* niet afgesloten').Count -gt 0) ($o.lines -join "`n")
$vl = @($o.lines | Where-Object { $_ -match 'niet aan een Post gekoppeld' })
Test-That 'EXP-19 the Vordering lines without a Post are listed with their count and the first three, the rest named as on the sheet' ($vl.Count -eq 1 -and $vl[0] -match '\(5\)' -and $vl[0] -match '7\.1 Sloopwerk' -and $vl[0] -match '7\.3 Ander werk' -and $vl[0] -notmatch '7\.4' -and $vl[0] -match '\.\.\.') ($vl -join "`n")
Test-That 'EXP-19 the sheet Niet nagekeken lists every open line of the Vordering' ($o.text -match '=== Blad 6: Niet nagekeken ===' -and $o.text -match '7\.5 Laatste werk' -and $o.text -match '7\.4 Nog werk') $o.text

# ---- nagekeken refuses, and names what is open
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpU)
Test-That 'EXP-19 nagekeken refuses a Document that is not read' ($r.code -ne 0 -and $r.out -match 'Niet gedaan' -and $r.out -match 'gelezen') (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', ('f' * 64))
Test-That 'EXP-19 nagekeken refuses an unknown Document' ($r.code -ne 0 -and $r.out -match 'Niet gedaan') (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpV)
Test-That 'EXP-19 nagekeken refuses a Vordering with lines that have no Post, no Fout and no question, and names the lines' ($r.code -ne 0 -and $r.out -match 'niet af te sluiten' -and $r.out -match '7\.2 Iets anders' -and $r.out -match '7\.5 Laatste werk') (Show $r)
# Line 7.1 looks like the Offerte's Sloopwerk: while it has no Post the pair is open at the Offerte.
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpO)
Test-That 'EXP-19 nagekeken refuses the Offerte while a Vordering line looks like its Post and is not linked' ($r.code -ne 0 -and $r.out -match 'paar') (Show $r)
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelIds[0], '-Post', $postId, '-Door', 'Claude'))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpO)
Test-That 'EXP-19 nagekeken closes a read Document with nothing open' ($r.code -eq 0 -and $r.out -match 'nagekeken') (Show $r)

# a reading that does not add up: a printed total that no line explains (no group)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpR`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"9.9`", `"tekst`": `"Muurwerk`", `"prijs_cent`": 120000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 500000 } ] }" @('-TeltNietOp')
Test-That 'setup: a reading that does not add up is stored with -TeltNietOp' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpR)
Test-That 'EXP-19 nagekeken refuses a reading that telt niet op while its gap is in no Fout, and names the gap' ($r.code -ne 0 -and $r.out -match 'telt niet op' -and $r.out -match 'Totaal excl. btw' -and $r.out -match '3800,00') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpR, '-Pagina', '1', '-WatErStaat', 'Diverse totalen kloppen niet', '-Bedrag', '1', '-Waarom', 'vol', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt dit?')
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpR)
Test-That 'EXP-19 a Fout that is not tied to the gap (another amount) releases nothing' ($r.code -ne 0 -and $r.out -match 'telt niet op') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpR, '-Pagina', '1', '-WatErStaat', 'Het eindtotaal klopt niet met de regels', '-Bedrag', '380000', '-Waarom', 'het gedrukte totaal is 3800,00 te hoog', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het eindtotaal?')
Test-That 'setup: a Vermoeden tied to the gap (same page, same amount) is stored' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpR)
Test-That 'EXP-19 once every gap of the reading is raised as a Fout or Vermoeden, the wrong paper total is the finding and the Document closes' ($r.code -eq 0) (Show $r)
# a group total that no line explains: the script raises it itself, so the Document closes
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpG`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"8.8`", `"tekst`": `"Gevelwerk`", `"postgroep`": `"B`", `"prijs_cent`": 130000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"postgroep`": `"B`", `"label`": `"Totaal gevel`", `"gedrukt_cent`": 500000 } ] }" @('-TeltNietOp')
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpG)
$stored = Invoke-Db "SELECT count(*) FROM fouten f JOIN documenten d ON d.id = f.document_id WHERE d.vingerafdruk = '$fpG' AND f.zekerheid = 'vermoeden';"
Test-That 'EXP-19 a group total gap is raised as a Vermoeden by the script itself, and then the Document closes' ($r.code -eq 0 -and [int]$stored -ge 1) "stored=$stored $(Show $r)"

# a look-alike pair nobody decided
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpF`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }"
$pairs = @(@((Invoke-Werkmap 'gelijkend' @('-Project', 'TS17-DEK')).out | ConvertFrom-Json) | ForEach-Object { $_ })
Test-That 'setup: the second Sloopwerk makes look-alike pairs (counted, not the PowerShell 5.1 single item)' ($pairs.Count -ge 1) "pairs: $($pairs.Count)"
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpF)
Test-That 'EXP-19 nagekeken refuses a Document with a look-alike pair nobody decided, and names the pair' ($r.code -ne 0 -and $r.out -match 'paar' -and $r.out -match 'Sloopwerk') (Show $r)
$o = Get-Overzicht
Test-That 'EXP-19 the Overzicht lists the pair at both Documents with its text' (@($o.lines | Where-Object { $_ -match '^NIET NAGEKEKEN: .*paar\(en\) regels die op elkaar lijken.*Sloopwerk' }).Count -ge 2) ($o.lines -join "`n")

# a Vervangen Document takes no part in a pair
[void](Invoke-Db "UPDATE documenten SET staat = 'vervangen' WHERE vingerafdruk = '$fpF';")
$pairsAfter = @(@((Invoke-Werkmap 'gelijkend' @('-Project', 'TS17-DEK')).out | ConvertFrom-Json) | ForEach-Object { $_ })
Test-That 'EXP-19 a Vervangen Document is left out of the look-alike pairs' ($pairsAfter.Count -eq 0) "pairs: $($pairsAfter.Count)"
[void](Invoke-Db "UPDATE documenten SET staat = 'actief' WHERE vingerafdruk = '$fpF';")
[void](Invoke-Werkmap 'verschillend' @('-Tabel', 'posten', '-Rij', ([string](Invoke-Db "SELECT p.id FROM posten p JOIN documenten d ON d.id = p.document_id WHERE d.vingerafdruk = '$fpF';")).Trim(), '-Post', $postId, '-Door', 'Claude'))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpF)
Test-That 'EXP-19 once the pair is decided (verschillend) the Document closes' ($r.code -eq 0) (Show $r)

# ---- every open part can be closed
# An unread Document with no amounts: the Lezer records an empty reading, on purpose, with its reason.
$empty = "{ `"vingerafdruk`": `"$fpU`", `"posten`": [], `"totalen`": [] }"
$r = Save-Lezing $empty
Test-That 'EXP-19 an empty reading without -GeenBedragen is refused, also for a Document never read' ($r.code -ne 0 -and $r.out -match 'GeenBedragen' -and (Invoke-Db "SELECT leesstaat FROM documenten WHERE vingerafdruk = '$fpU';").Trim() -eq 'niet gelezen') (Show $r)
$r = Save-Lezing $empty @('-GeenBedragen')
Test-That 'EXP-19 an empty reading with -GeenBedragen but no reason is refused' ($r.code -ne 0 -and $r.out -match 'Reden') (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpU`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Iets`", `"prijs_cent`": 100 } ] }" @('-GeenBedragen', '-Reden', 'plattegrond')
Test-That 'EXP-19 -GeenBedragen with a reading that has lines is refused' ($r.code -ne 0 -and $r.out -match 'GeenBedragen') (Show $r)
$r = Save-Lezing $empty @('-GeenBedragen', '-Reden', 'plattegrond van de werf')
Test-That 'EXP-19 a never-read Document gets an empty reading with -GeenBedragen and its reason' ($r.code -eq 0 -and (Invoke-Db "SELECT leesstaat FROM documenten WHERE vingerafdruk = '$fpU';").Trim() -eq 'gelezen') (Show $r)
$o = Get-Overzicht
Test-That 'EXP-19 that Document is no longer open, and the Overzicht names it as read without amounts, with the reason' (@($o.lines | Where-Object { $_ -match '^NIET NAGEKEKEN: c2c2[.]pdf' }).Count -eq 0 -and @($o.lines | Where-Object { $_ -match 'Gelezen zonder bedragen \(\d+\): c2c2[.]pdf: plattegrond van de werf' }).Count -eq 1) ($o.lines -join "`n")
# The probes: an empty reading over a Document that has lines or totals never wipes it.
$before = Invoke-Db "SELECT (SELECT count(*) FROM posten) || '/' || (SELECT count(*) FROM totalen);"
$emptyO = "{ `"vingerafdruk`": `"$fpO`", `"posten`": [], `"totalen`": [] }"
$r = Save-Lezing $emptyO @('-GeenBedragen', '-Reden', 'leeg')
Test-That 'EXP-19 an empty reading over a read Document with lines is refused, and nothing is wiped' ($r.code -ne 0 -and $r.out -match 'wist nooit' -and (Invoke-Db "SELECT (SELECT count(*) FROM posten) || '/' || (SELECT count(*) FROM totalen);") -eq $before) (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpR`", `"posten`": [], `"totalen`": [] }" @('-GeenBedragen', '-Reden', 'leeg', '-TeltNietOp')
Test-That 'EXP-19 an empty reading over a Document with a gap (its totals) is refused too' ($r.code -ne 0 -and (Invoke-Db "SELECT count(*) FROM totalen t JOIN documenten d ON d.id = t.document_id WHERE d.vingerafdruk = '$fpR';").Trim() -eq '1') (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV`", `"vordering`": { `"project`": `"TS17-DEK`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [] } }" @('-GeenBedragen', '-Reden', 'leeg')
Test-That 'EXP-19 an empty reading over a Vordering with lines is refused' ($r.code -ne 0 -and (Invoke-Db "SELECT count(*) FROM vorderingsregels;").Trim() -eq '5') (Show $r)
# A Document that holds only a printed total is listed, and closable.
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpT`", `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 0 } ] }"
Test-That 'setup: a Document with only a printed total is stored' ($r.code -eq 0) (Show $r)
$o = Get-Overzicht
Test-That 'EXP-19 a Document that holds only a printed total is listed as not closed' (@($o.lines | Where-Object { $_ -match '^NIET NAGEKEKEN: [^\n]*d2d2[^\n]*niet afgesloten' }).Count -eq 1) ($o.lines -join "`n")
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpT)
Test-That 'EXP-19 and it closes' ($r.code -eq 0) (Show $r)

# The Vordering lines: line 1 is linked already, one has a question, one a Vermoeden, two get linked.
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tabel', 'vorderingsregels', '-Rij', $regelIds[1], '-Bedrag', '10000', '-Tekst', 'Bij welke post hoort dit?')
Test-That 'setup: a question for line 7.2 is stored' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpV)
Test-That 'EXP-19 a line with a question counts as handled, the ones left are still named' ($r.code -ne 0 -and $r.out -notmatch '7\.2 Iets anders' -and $r.out -match '7\.3 Ander werk') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '2', '-WatErStaat', 'Diverse: Ander werk, Nog werk, Laatste werk, Iets anders zonder post', '-Bedrag', '99', '-Waarom', 'allemaal', '-Zekerheid', 'vermoeden', '-Tekst', 'Zijn deze regels besteld?')
Test-That 'setup: one filler Fout that names many lines is stored' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpV)
Test-That 'EXP-19 a filler Fout that names many lines (not their page and amount) clears no line, and the refusal asks for a link or a question about the line itself' ($r.code -ne 0 -and $r.out -match '7\.3 Ander werk' -and $r.out -match '7\.4 Nog werk' -and $r.out -match '7\.5 Laatste werk' -and $r.out -match 'koppel de regel aan zijn post, of stel een vraag over deze regel' -and $r.out -notmatch 'bewaar er een Fout') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '2', '-WatErStaat', 'Ander werk wordt aangerekend zonder post', '-Bedrag', '10000', '-Waarom', 'geen post', '-Zekerheid', 'vermoeden', '-Tekst', 'Is dit werk besteld?')
Test-That 'setup: a Vermoeden for line 7.3 (its page and its amount) is stored' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpV)
Test-That 'EXP-19 a Fout with the page and the amount of line 7.3 handles that line only: line 7.4 has the same page and amount and is still named' ($r.code -ne 0 -and $r.out -notmatch '7\.3 Ander werk' -and $r.out -match '7\.4 Nog werk') (Show $r)
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelIds[3], '-Post', $postId, '-Door', 'Claude'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelIds[4], '-Post', $postId, '-Door', 'Claude'))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpV)
Test-That 'EXP-19 the Vordering closes once every line has a Post, a question or a Vermoeden' ($r.code -eq 0) (Show $r)

# ---- complete: the Overzicht says so
function Close-All { foreach ($fp in @($fpO, $fpV, $fpU, $fpT, $fpF, $fpR, $fpG)) { [void](Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp)) } }
Close-All
$o = Get-Overzicht
Test-That 'EXP-19 with every Document closed the Overzicht says so, with no NIET NAGEKEKEN and no sheet of open parts (TASK-110.13: a sheet with only the part Bewust overgeslagen may stand)' ($o.text -match 'Nagekeken: elk Document' -and $o.text -cnotmatch 'NIET NAGEKEKEN' -and $o.text -cnotmatch 'NIET VOLLEDIG' -and ($o.text -notmatch 'Blad 6' -or $o.text -match 'Bewust overgeslagen')) $o.text
Test-That 'EXP-19 the excel answer then names no open part' ($o.run.out -notmatch 'NIET VOLLEDIG') (Show $o.run)

# ---- a change of the data under a closed Document opens it again
function Get-Open([string]$fp) { $o = Get-Overzicht; return @($o.lines | Where-Object { $_ -match ('^NIET NAGEKEKEN: ' + [regex]::Escape("$($fp.Substring(0, 4)).pdf") + ': .*niet afgesloten') }).Count -eq 1 }
Close-All
Test-That 'setup: everything is closed again' (-not (Get-Open $fpO) -and -not (Get-Open $fpV)) ''
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }"
Test-That 'EXP-19 a new reading of the Offerte opens it again and every Document of its Project' ((Get-Open $fpO) -and (Get-Open $fpV) -and (Get-Open $fpT)) "O=$(Get-Open $fpO) V=$(Get-Open $fpV) T=$(Get-Open $fpT) $($r.out)"
Close-All
$waarden = (Invoke-Werkmap 'waarden' @('-Project', 'TS17-DEK')).out | ConvertFrom-Json
$postId = [string](@(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fpO })[0].posten)[0].id)
$r = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelIds[0], '-Post', '99999', '-Door', 'gebruiker')
$r2 = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', '99999', '-Veld', 'prijs_cent', '-Waarde', '1', '-Reden', 'x')
Test-That 'EXP-19 a koppel or a correctie that is refused reopens nothing (the clear is part of the same transaction)' ($r.code -ne 0 -and $r2.code -ne 0 -and -not (Get-Open $fpV) -and -not (Get-Open $fpO)) ''
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regelIds[0], '-Post', $postId, '-Door', 'gebruiker'))
Test-That 'EXP-19 a koppel opens every Document of the Project' ((Get-Open $fpV) -and (Get-Open $fpO) -and (Get-Open $fpT)) ''
Close-All
[void](Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', $postId, '-Veld', 'prijs_cent', '-Waarde', '90000', '-Reden', 'afspraak'))
Test-That 'EXP-19 a correctie opens every Document of the Project' ((Get-Open $fpO) -and (Get-Open $fpV) -and (Get-Open $fpT)) ''
Close-All
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpU, '-Nummer', 'F-1', '-Vordering', '1', '-Bedrag', '60000', '-Btw', '3600')
Test-That 'setup: a Factuur is stored' ($r.code -eq 0) (Show $r)
Test-That 'EXP-19 a factuur opens every Document of the Project' ((Get-Open $fpU) -and (Get-Open $fpV) -and (Get-Open $fpT)) ''

# ---- TASK-53 AC1: a re-read that drops lines or totals against the stored reading is stored, but each dropped row is a Vermoeden
# with a question, and nagekeken refuses until each is decided.
$fpH = 'a4' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-DEK', '-Vingerafdruk', $fpH, '-Kopie', 'Documenten\a4a4.pdf', '-Datum', '2026-01-11'))
function New-HerLezing([int]$count, [bool]$total) {
    $lines = @(1..$count | ForEach-Object { "{ `"pagina`": $_, `"nummer`": `"5.$_`", `"tekst`": `"Werk nummer $_`", `"prijs_cent`": $($_ * 10000), `"btw_bp`": 600 }" })
    $tot = if ($total) { ", `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 100000 } ]" } else { '' }
    return "{ `"vingerafdruk`": `"$fpH`", `"posten`": [ $($lines -join ', ') ]$tot }"
}
$r = Save-Lezing (New-HerLezing 4 $true)
Test-That 'setup: a Document with 4 lines and a printed total is stored' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpH)
Test-That 'setup: it closes' ($r.code -eq 0) (Show $r)
$r = Save-Lezing (New-HerLezing 4 $true)
$nHer = [int](Invoke-Db "SELECT count(*) FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%';")
Test-That 'TASK-53 EXP-18 EXP-19 AC1 a re-read that drops nothing raises nothing' ($r.code -eq 0 -and $nHer -eq 0) "n=$nHer $(Show $r)"
$r = Save-Lezing (New-HerLezing 1 $false)
Test-That 'TASK-53 EXP-18 EXP-19 AC1 a re-read with 1 line instead of 4 and no total is stored' ($r.code -eq 0 -and [int](Invoke-Db "SELECT count(*) FROM posten p JOIN documenten d ON d.id = p.document_id WHERE d.vingerafdruk = '$fpH';") -eq 1) (Show $r)
$her = @((Invoke-Db "SELECT zekerheid || '|' || coalesce(pagina, '') || '|' || coalesce(bedrag_cent, '') || '|' || wat_er_staat || '|' || coalesce(vraag, '') FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' ORDER BY id;") -split "`r?`n" | Where-Object { $_ })
Test-That 'TASK-53 EXP-18 AC1 each of the 3 dropped lines and the dropped total is a Vermoeden with its page, its amount and a question' ($her.Count -eq 4 -and @($her | Where-Object { $_ -match '^vermoeden\|\d+\|\d+\|Herlezing: (regel|totaal) weg: .+\|.+\?' }).Count -eq 4 -and @($her -match '5\.4 Werk nummer 4').Count -eq 1 -and @($her -match '\|1\|100000\|Herlezing: totaal weg: Totaal excl. btw').Count -eq 1) ($her -join "`n")
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpH)
Test-That 'TASK-53 EXP-19 AC1 nagekeken refuses, and names every dropped row' ($r.code -ne 0 -and $r.out -match 'niet af te sluiten' -and $r.out -match 'Werk nummer 4' -and $r.out -match 'Werk nummer 2' -and $r.out -match 'Totaal excl' -and $r.out -match 'regel weg') (Show $r)
$o = Get-Overzicht
Test-That 'TASK-53 EXP-19 AC1 the Overzicht lists the dropped rows as an open part of that Document' (@($o.lines | Where-Object { $_ -match '^NIET NAGEKEKEN: a4a4[.]pdf: .*herlezing' }).Count -ge 1) ($o.lines -join "`n")
$ids = @((Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' ORDER BY id;") -split "`r?`n" | Where-Object { $_ })
# Fix round 1, point 1: bevestig would make a false Zeker Fout of a line that is still missing from Posten.
$r = Invoke-Werkmap 'bevestig' @('-Fout', $ids[1], '-Antwoord', 'ja, de regel was er')
Test-That 'TASK-53 EXP-18 AC1 bevestig on a re-read row is refused: the line exists, so the Document is read again; the row stays a Vermoeden' ($r.code -ne 0 -and $r.out -match 'Niet gedaan' -and $r.out -match 'opnieuw' -and (Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '') FROM fouten WHERE id = $($ids[1]);").Trim() -eq 'vermoeden|') (Show $r)
$o = Get-Overzicht
Test-That 'TASK-53 EXP-18 AC1 a re-read row never counts in the Zeker sum of the Overzicht' ($o.text -match 'Fouten Zeker: 0,') ($o.lines -join "`n")
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $ids[0], '-Afhandeling', 'de regel stond echt niet meer in het Document', '-Vingerafdruk', $fpH, '-Pagina', '1'))
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $ids[2], '-Afhandeling', 'ok', '-Door', 'gebruiker'))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpH)
Test-That 'TASK-53 EXP-19 AC1 with rows still undecided nagekeken still refuses, and the part says how to decide' ($r.code -ne 0 -and $r.out -match 'niet af te sluiten' -and $r.out -match 'opnieuw' -and $r.out -match 'afhandeling') (Show $r)
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $ids[1], '-Afhandeling', 'de oude lezing was fout', '-Vingerafdruk', $fpH, '-Pagina', '1'))
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $ids[3], '-Afhandeling', 'ok', '-Door', 'gebruiker'))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpH)
Test-That 'TASK-53 EXP-19 AC1 once each dropped row has an Afhandeling the Document closes' ($r.code -eq 0) (Show $r)
$r = Save-Lezing (New-HerLezing 4 $true)
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpH)
Test-That 'TASK-53 EXP-19 AC1 a re-read that holds the rows again drops nothing and raises no new row' ($r.code -eq 0 -and $r2.code -eq 0 -and [int](Invoke-Db "SELECT count(*) FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%';") -eq 4) "$(Show $r) / $(Show $r2)"
# Point 3: an undecided row closes by itself when a later re-read holds the row again.
$r = Save-Lezing (New-HerLezing 1 $false)
$openNow = [int](Invoke-Db "SELECT count(*) FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL;")
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpH)
Test-That 'TASK-53 EXP-18 AC1 the second drop opens 4 new rows (the decided ones stay decided) and nagekeken refuses' ($openNow -eq 4 -and $r2.code -ne 0) "open=$openNow $(Show $r2)"
$r = Save-Lezing (New-HerLezing 4 $true)
$byScript = [int](Invoke-Db "SELECT count(*) FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling LIKE 'gesloten door het script%';")
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpH)
Test-That 'TASK-53 EXP-18 EXP-19 AC1 a later re-read that holds the rows again closes the undecided ones by itself, and the Document then closes' ($byScript -eq 4 -and $r2.code -eq 0) "script=$byScript $(Show $r2)"
# Point 4: A, B, A, B never stores the same text twice while one is open.
$r = Save-Lezing (New-HerLezing 1 $false)
$r = Save-Lezing (New-HerLezing 1 $false)
$dupes = [int](Invoke-Db "SELECT count(*) FROM (SELECT wat_er_staat FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL GROUP BY pagina, wat_er_staat HAVING count(*) > 1);")
$openB = [int](Invoke-Db "SELECT count(*) FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL;")
Test-That 'TASK-53 EXP-18 AC1 re-read A, B, A, B and B again: no text is stored twice while one of it is open' ($dupes -eq 0 -and $openB -eq 4) "dupes=$dupes open=$openB"
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpH, '-Pagina', '1', '-WatErStaat', 'Herlezing: regel weg: nep', '-Waarom', 'x')
Test-That 'TASK-53 EXP-18 AC1 the fout verb refuses a text that starts like a row of the re-read check (the Expert cannot write or cover one)' ($r.code -ne 0 -and $r.out -match 'Niet gedaan') (Show $r)
foreach ($row in @((Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL;") -split "`r?`n" | Where-Object { $_ })) { [void](Invoke-Werkmap 'afhandeling' @('-Fout', $row, '-Afhandeling', 'ok', '-Door', 'gebruiker')) }

# Point 2: two identical printed totals, one dropped, is raised (totals are paired by count). Point 5: a line whose amount changed.
$fpJ = 'a6' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-DEK', '-Vingerafdruk', $fpJ, '-Kopie', 'Documenten\a6a6.pdf', '-Datum', '2026-01-13'))
$twin = '{ "pagina": 1, "label": "Subtotaal", "gedrukt_cent": 50000 }'
function New-TwinLezing([int]$amount, [int]$totals) {
    $t = @(1..$totals | ForEach-Object { $twin }) -join ', '
    return "{ `"vingerafdruk`": `"$fpJ`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"6.1`", `"tekst`": `"Werk`", `"prijs_cent`": $amount, `"btw_bp`": 600 } ], `"totalen`": [ $t ] }"
}
$r = Save-Lezing (New-TwinLezing 10000 2) @('-TeltNietOp')
$r = Save-Lezing (New-TwinLezing 10000 1) @('-TeltNietOp')
$tw = @((Invoke-Db "SELECT wat_er_staat FROM fouten d WHERE wat_er_staat LIKE 'Herlezing:%' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpJ');") -split "`r?`n" | Where-Object { $_ })
Test-That 'TASK-53 EXP-18 AC1 dropping one of two identical printed totals raises one row' ($tw.Count -eq 1 -and $tw[0] -eq 'Herlezing: totaal weg: Subtotaal') ($tw -join "`n")
$r = Save-Lezing (New-TwinLezing 15000 1) @('-TeltNietOp')
$ch = @((Invoke-Db "SELECT wat_er_staat || '|' || coalesce(bedrag_cent, '') || '|' || coalesce(juiste_waarde, '') FROM fouten WHERE wat_er_staat LIKE 'Herlezing: regel%' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpJ');") -split "`r?`n" | Where-Object { $_ })
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpJ)
Test-That 'TASK-53 EXP-18 AC1 a line whose amount changed is worded gewijzigd with the old and the new amount, not weg' ($ch.Count -eq 1 -and $ch[0] -eq 'Herlezing: regel gewijzigd: 6.1 Werk|10000|150,00' -and $r2.out -match 'regel gewijzigd: 6\.1 Werk \(oud 100,00, nu 150,00\)') "$($ch -join "`n") / $(Show $r2)"

# Point 6: a dropped line with no price and no page.
$fpK = 'a7' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-DEK', '-Vingerafdruk', $fpK, '-Kopie', 'Documenten\a7a7.pdf', '-Datum', '2026-01-14'))
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpK`", `"posten`": [ { `"tekst`": `"Zonder prijs`" }, { `"pagina`": 1, `"tekst`": `"Met prijs`", `"prijs_cent`": 100, `"btw_bp`": 600 } ] }"
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpK`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Met prijs`", `"prijs_cent`": 100, `"btw_bp`": 600 } ] }"
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpK)
Test-That 'TASK-53 EXP-18 AC1 a dropped line without price and page says geen bedrag and names no page' ($r2.code -ne 0 -and $r2.out -match 'Fout \d+: regel weg: Zonder prijs \(geen bedrag\)') (Show $r2)

# ---- TASK-53 AC2: every Document read with -GeenBedragen is named on row 2 of the Overzicht, with its reason
$fpZ = 'a5' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-DEK', '-Vingerafdruk', $fpZ, '-Kopie', 'Documenten\a5a5.pdf', '-Datum', '2026-01-12'))
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpZ`", `"posten`": [], `"totalen`": [] }" @('-GeenBedragen', '-Reden', 'x')
Test-That 'setup: a second never-read Document is read with -GeenBedragen and the reason x' ($r.code -eq 0) (Show $r)
$o = Get-Overzicht
Test-That 'TASK-53 AC2 row 2 names every Document read without amounts, with its reason, next to the CONTROLE line' ($o.rows[2] -match '^(CONTROLE|Controle)' -and $o.rows[2] -match 'Gelezen zonder bedragen' -and $o.rows[2] -match 'c2c2[.]pdf[^;]*plattegrond van de werf' -and $o.rows[2] -match 'a5a5[.]pdf[^;]*: x') "row2=$($o.rows[2])"
Test-That 'TASK-53 AC2 it is not repeated further down' (@($o.lines | Where-Object { $_ -match 'Gelezen zonder bedragen' }).Count -eq 1) ($o.lines -join "`n")

if ($fail -gt 0) { "$fail failed (test folder kept: $base)"; exit 1 }
[void][IO.Directory]::Delete($base, $true)
'all passed'
