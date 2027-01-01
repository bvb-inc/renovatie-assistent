# Tests the totals check and the never-cut output of scripts\assistent.ps1 of the expertise plugin at seam S2 (TASK-44;
# EXP-06, EXP-10, EXP-18, LZR-03, XLS-05): the database in a made-up work folder. Every value here is made up; no dossier
# data. Expected amounts are worked out by hand in the comments. Windows PowerShell 5.1 compatible; ASCII only.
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
Add-Type -Namespace TestTotalen -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestTotalen.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('totalen-test-' + [guid]::NewGuid().ToString('N'))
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
function Save-Lezing([string]$json, [string[]]$extra = @()) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' (@('-Bestand', $path) + $extra)
}
function ConvertFrom-JsonList([string]$json) { $o = $json | ConvertFrom-Json; return @($o | ForEach-Object { $_ }) }
# A JSON list read from a file as one PowerShell list (Windows PowerShell 5.1 may hand a JSON array on as one object).
function ConvertFrom-JsonText([string]$t) { $x = ConvertFrom-Json -InputObject $t; return ,@($x | ForEach-Object { $_ }) }
function Get-Fouten([string]$code) { return ConvertFrom-JsonList (Invoke-Werkmap 'fouten' @('-Project', $code)).out }
# Bulk rows straight into the database with the pinned sqlite3.exe (the verbs would need minutes for hundreds of rows).
function Invoke-Bulk([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $env:ASSISTENT_SQLITE3, "-batch -bail `"$(Join-Path $w 'assistent.db')`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.Write($sql); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    if ($p.ExitCode -ne 0) { throw "sqlite3: $err" }
    return $out.Trim()
}
# The path that a long output names ("staat in '<path>'" or "(...) staat in '<path>'"), or $null.
function Get-NamedPath([string]$out) { $m = [regex]::Match($out, "staat in '([^']+)'"); if ($m.Success) { return $m.Groups[1].Value }; return $null }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
$p44 = 'TS44-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Totalen', '-Code', $p44))
function New-Doc([string]$fp, [string]$project = $p44, [string]$kopie = '') {
    $a = @('-Project', $project, '-Vingerafdruk', $fp); if ($kopie) { $a += @('-Kopie', $kopie) }
    [void](Invoke-Werkmap 'document' $a)
}

# ---- AC2: an end total against the printed group totals
# Document E: Vloeren 100,00 + 50,00 = 150,00; Deuren 200,00; Keuken 300,00. The three printed group totals add up to
# 650,00, but the printed end total Excl. btw says 350,00: 300,00 too low (the Keuken group was left out of it).
$fpE = 'e1' * 32; New-Doc $fpE
$offer = @"
{ "vingerafdruk": "$fpE",
  "posten": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Tegels vloer", "prijs_cent": 10000, "btw_bp": 600, "postgroep": "Vloeren" },
    { "pagina": 1, "nummer": "1.2", "tekst": "Plint", "prijs_cent": 5000, "btw_bp": 600, "postgroep": "Vloeren" },
    { "pagina": 1, "nummer": "2.1", "tekst": "Binnendeur", "prijs_cent": 20000, "btw_bp": 600, "postgroep": "Deuren" },
    { "pagina": 1, "nummer": "3.1", "tekst": "Keukenblok", "prijs_cent": 30000, "btw_bp": 600, "postgroep": "Keuken" } ],
  "totalen": [
    { "pagina": 1, "label": "TOTAAL VLOEREN", "postgroep": "Vloeren", "gedrukt_cent": 15000 },
    { "pagina": 1, "label": "TOTAAL DEUREN", "postgroep": "Deuren", "gedrukt_cent": 20000 },
    { "pagina": 1, "label": "TOTAAL KEUKEN", "postgroep": "Keuken", "gedrukt_cent": 30000 },
    { "pagina": 1, "label": "Excl. btw", "gedrukt_cent": 35000 } ] }
"@
[void](Save-Lezing $offer @('-TeltNietOp'))
# Document F adds up: two groups, 100,00 + 200,00 = 300,00 = its end total (nothing to report).
$fpF = 'f2' * 32; New-Doc $fpF
$r = Save-Lezing @"
{ "vingerafdruk": "$fpF",
  "posten": [ { "pagina": 1, "nummer": "1", "tekst": "Schilderwerk", "prijs_cent": 10000, "btw_bp": 600, "postgroep": "Verf" },
    { "pagina": 1, "nummer": "2", "tekst": "Behang", "prijs_cent": 20000, "btw_bp": 600, "postgroep": "Behang" } ],
  "totalen": [ { "pagina": 1, "label": "TOTAAL VERF", "postgroep": "Verf", "gedrukt_cent": 10000 },
    { "pagina": 1, "label": "TOTAAL BEHANG", "postgroep": "Behang", "gedrukt_cent": 20000 },
    { "pagina": 1, "label": "Excl. btw", "gedrukt_cent": 30000 } ] }
"@
Test-That 'TASK-44 setup: the Document whose end total equals its group totals is stored as gelezen' ($r.code -eq 0) (Show $r)
# Document L: the group Vloeren has lines 100,00 + 50,00 = 150,00, the group total printed says 200,00 (50,00 more).
$fpL = 'a3' * 32; New-Doc $fpL
[void](Save-Lezing @"
{ "vingerafdruk": "$fpL",
  "posten": [ { "pagina": 1, "nummer": "1", "tekst": "Parket", "prijs_cent": 10000, "btw_bp": 600, "postgroep": "Vloeren" },
    { "pagina": 1, "nummer": "2", "tekst": "Plint eik", "prijs_cent": 5000, "btw_bp": 600, "postgroep": "Vloeren" } ],
  "totalen": [ { "pagina": 1, "label": "TOTAAL VLOEREN", "postgroep": "Vloeren", "gedrukt_cent": 20000 } ] }
"@ @('-TeltNietOp'))
$r = Invoke-Werkmap 'controle' @('-Project', $p44)
Test-That 'TASK-44 AC2 controle names the end total that is 300,00 under the sum of its three group totals' (
    $r.code -eq 1 -and $r.out -match "eindtotaal klopt niet met de groepstotalen: pagina 1, 'Excl\. btw': gedrukt 35000, de 3 groepstotalen samen 65000, verschil -30000") (Show $r)
Test-That 'TASK-44 AC2 an end total that equals its group totals is not reported' (@([regex]::Matches($r.out, 'eindtotaal klopt niet')).Count -eq 1) (Show $r)
$r = Invoke-Werkmap 'excel' @('-Project', $p44, '-Bestand', (Join-Path $w 'Rapport.xlsx'))
Test-That 'TASK-44 AC2 excel says how many Vermoeden it stored for the totals' ($r.code -eq 0 -and $r.out -match 'Totaalcontrole: 2 Vermoeden bewaard \(2 nieuw') (Show $r)
$eind = @(Get-Fouten $p44 | Where-Object { $_.wat_er_staat -match '^Eindtotaal klopt niet met de groepstotalen' })
Test-That 'TASK-44 AC2 the end total gap is stored as a Vermoeden with the amount 300,00 and a question' (
    $eind.Count -eq 1 -and $eind[0].zekerheid -eq 'vermoeden' -and $eind[0].bedrag_cent -eq 30000 -and $eind[0].vraag -match 'Klopt het eindtotaal' -and $eind[0].vraag -match '350,00' -and $eind[0].vraag -match '650,00' -and $eind[0].pagina -eq 1) ($eind | ConvertTo-Json -Compress)
$grp = @(Get-Fouten $p44 | Where-Object { $_.wat_er_staat -match '^Groepstotaal klopt niet met zijn regels' })
Test-That 'TASK-44 AC2 a group total that its own lines do not add up to is a Vermoeden of 50,00 too' (
    $grp.Count -eq 1 -and $grp[0].zekerheid -eq 'vermoeden' -and $grp[0].bedrag_cent -eq 5000 -and $grp[0].vraag -match '200,00' -and $grp[0].vraag -match '150,00') ($grp | ConvertTo-Json -Compress)
[void](Invoke-Werkmap 'afhandeling' @('-Fout', [string]$eind[0].id, '-Afhandeling', 'De klant rekent het na', '-Door', 'gebruiker'))
$r = Invoke-Werkmap 'excel' @('-Project', $p44, '-Bestand', (Join-Path $w 'Rapport.xlsx'))
$eind2 = @(Get-Fouten $p44 | Where-Object { $_.wat_er_staat -match '^Eindtotaal klopt niet met de groepstotalen' })
Test-That 'TASK-44 AC2 run again stores no second Fout and keeps the Afhandeling' ($r.code -eq 0 -and $eind2.Count -eq 1 -and $eind2[0].afhandeling -eq 'Antwoord van de gebruiker: De klant rekent het na' -and $r.out -match '2 Vermoeden bewaard \(0 nieuw') "$(Show $r) $($eind2 | ConvertTo-Json -Compress)"
# Read again with the right end total (650,00): the Vermoeden of it closes, with its row kept.
[void](Invoke-Werkmap 'afhandeling' @('-Fout', [string]$grp[0].id, '-Afhandeling', 'nog open', '-Door', 'gebruiker'))
$fixed = $offer.Replace('"gedrukt_cent": 35000', '"gedrukt_cent": 65000')
$r = Save-Lezing $fixed
Test-That 'TASK-44 AC2 setup: the corrected reading is stored' ($r.code -eq 0) (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', $p44, '-Bestand', (Join-Path $w 'Rapport.xlsx')))
$eind3 = @(Get-Fouten $p44 | Where-Object { $_.wat_er_staat -match '^Eindtotaal klopt niet met de groepstotalen' })
Test-That 'TASK-44 AC2 a Vermoeden of a total that adds up after a re-read is closed by the script, never deleted' ($eind3.Count -eq 1 -and $eind3[0].afhandeling -eq 'Antwoord van de gebruiker: De klant rekent het na') ($eind3 | ConvertTo-Json -Compress)

# ---- AC3: a group total stored with no postgroep is a reading problem for a re-read, not a gap
# Document G: Deuren 100,00 + 200,00 and Ramen 50,00 (350,00 together). The group total 'Totaal Deuren' (300,00) was stored
# with no postgroep, so it cannot be held against the lines of Deuren: it is held against the page (350,00) and would "not add up".
$fpG = 'b4' * 32; New-Doc $fpG
[void](Save-Lezing @"
{ "vingerafdruk": "$fpG",
  "posten": [ { "pagina": 1, "nummer": "1", "tekst": "Deur A", "prijs_cent": 10000, "btw_bp": 600, "postgroep": "Deuren" },
    { "pagina": 1, "nummer": "2", "tekst": "Deur B", "prijs_cent": 20000, "btw_bp": 600, "postgroep": "Deuren" },
    { "pagina": 1, "nummer": "3", "tekst": "Raam", "prijs_cent": 5000, "btw_bp": 600, "postgroep": "Ramen" } ],
  "totalen": [ { "pagina": 1, "label": "Totaal Deuren", "gedrukt_cent": 30000 } ] }
"@ @('-TeltNietOp'))
$r = Invoke-Werkmap 'controle' @('-Project', $p44)
Test-That 'TASK-44 AC3 a group total with no postgroep is flagged as a reading problem for a re-read' (
    $r.code -eq 1 -and $r.out -match "leesprobleem: groepstotaal pagina 1, 'Totaal Deuren': gedrukt 30000 staat zonder postgroep opgeslagen" -and $r.out -match 'opnieuw') (Show $r)
Test-That 'TASK-44 AC3 and it is not reported as a gap' ($r.out -notmatch "telt niet op: pagina 1, 'Totaal Deuren'") (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', $p44, '-Bestand', (Join-Path $w 'Rapport.xlsx')))
Test-That 'TASK-44 AC3 no Vermoeden is stored for it (it is a reading problem, not an amount in doubt)' (@(Get-Fouten $p44 | Where-Object { $_.wat_er_staat -match 'Totaal Deuren' }).Count -eq 0) ''
# A plain page subtotal (generic label) that does not add up stays a gap.
$fpH = 'c5' * 32; New-Doc $fpH
[void](Save-Lezing @"
{ "vingerafdruk": "$fpH",
  "posten": [ { "pagina": 1, "nummer": "1", "tekst": "Afbraak muur", "prijs_cent": 8000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Subtotaal excl. btw", "gedrukt_cent": 9000 } ] }
"@ @('-TeltNietOp'))
$r = Invoke-Werkmap 'controle' @('-Project', $p44)
Test-That 'TASK-44 AC3 a total with a generic label that does not add up is still a gap' ($r.out -match "telt niet op: pagina 1, 'Subtotaal excl\. btw': gedrukt 9000, regels 8000, verschil 1000") (Show $r)

# ---- AC1: the gaps first, the near-duplicate lines only counted, nothing cut
# Document E is read with the wrong end total again (350,00), so controle has an end total gap, gaps and a reading problem.
[void](Save-Lezing $offer @('-TeltNietOp'))
# Two Documenten with 25 equal lines each (25 look-alike pairs), and Document J with 150 page totals that do not add up.
$fpP = 'd6' * 32; $fpQ = 'd7' * 32; New-Doc $fpP; New-Doc $fpQ
$lines = (1..25 | ForEach-Object { "{ `"pagina`": 1, `"nummer`": `"$_`", `"tekst`": `"Werkzaamheid $_ van het tweede soort`", `"prijs_cent`": $(1000 + $_), `"btw_bp`": 600 }" }) -join ','
foreach ($fp in @($fpP, $fpQ)) { [void](Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $lines ] }") }
$fpJ = 'd8' * 32; New-Doc $fpJ
$tot = (1..150 | ForEach-Object { "{ `"pagina`": $_, `"label`": `"Subtotaal pagina $_ excl. btw`", `"gedrukt_cent`": $(100 + $_) }" }) -join ','
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpJ`", `"posten`": [ ], `"totalen`": [ $tot ] }" @('-TeltNietOp')
Test-That 'TASK-44 AC1 setup: the Document with 150 gaps is stored with the mark' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'controle' @('-Project', $p44)
$out = $r.out
Test-That 'TASK-44 AC1 the near-duplicate lines are only counted: one line with their number, none of them listed' (
    $out -match '\d+ paar\(en\) regels lijken op elkaar' -and $out -notmatch 'Twee regels lijken op elkaar' -and $out -match 'gelijkend') (Show $r)
$pairCount = [int][regex]::Match($out, '(\d+) paar\(en\) regels lijken op elkaar').Groups[1].Value
Test-That 'TASK-44 AC1 the pairs are at least the 25 of the two Documenten with equal lines' ($pairCount -ge 25) "pairs=$pairCount"
Test-That 'TASK-44 AC1 the output stays well under the 30000 characters of the tool' ($out.Length -lt 24000) "length $($out.Length)"
$path = Get-NamedPath $out
Test-That 'TASK-44 AC1 a list too long for the screen names the file that holds all of it' ($path -and $path.StartsWith($w + '\') -and [IO.File]::Exists($path) -and $out -match 'niets is weggelaten') "path=$path $(Show $r)"
$text = if ($path -and [IO.File]::Exists($path)) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) } else { '' }
$fileGaps = @([regex]::Matches($text, "'Subtotaal pagina \d+ excl\. btw': gedrukt")).Count
Test-That 'TASK-44 AC1 the file holds every one of the 150 gaps and every look-alike pair that the screen counted' ($fileGaps -eq 150 -and @([regex]::Matches($text, 'Twee regels lijken op elkaar')).Count -eq $pairCount) "gaps=$fileGaps pairs=$pairCount"
$iEind = $text.IndexOf('eindtotaal klopt niet'); $iGap = $text.IndexOf('telt niet op'); $iLees = $text.IndexOf('leesprobleem:')
Test-That 'TASK-44 AC1 controle lists the total gaps first: end totals, then gaps, then reading problems (the file shows the whole order, the screen its start)' (
    $r.code -eq 1 -and $iEind -ge 0 -and $iGap -gt $iEind -and $iLees -gt $iGap -and $out.IndexOf('eindtotaal klopt niet') -lt $out.IndexOf('telt niet op') -and $out -match 'Waarvan 1 eindtotalen .* 153 totalen .* 1 groepstotalen zonder postgroep') (Show $r)
$shownGaps = @([regex]::Matches($out, "'Subtotaal pagina \d+ excl\. btw': gedrukt")).Count
Test-That 'TASK-44 AC1 what the screen shows plus what the file adds is all there is: the screen shows some gaps, the note names the rest' ($shownGaps -gt 20 -and $shownGaps -lt 150 -and $out -match 'Nog \d+ regel\(s\) niet getoond') "shown=$shownGaps"

# ---- TASK-46: an error result is never cut. Claude Code cut results with exit code 1 at about 10000 characters (measured in
# TASK-45: 12.7k results, 10,039 kept); a result that ends with a non-zero exit code spills to a file above 8000 characters.
# Every verb that can fail long: controle (exit 1 with the gaps) and opslaan (refused, telt niet op).
function Test-ErrorSpill([string]$what, [hashtable]$r, [int]$lines, [string]$linePattern) {
    $path = Get-NamedPath $r.out
    $text = if ($path -and [IO.File]::Exists($path)) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) } else { '' }
    $got = @([regex]::Matches($text, $linePattern)).Count
    Test-That "TASK-46 AC1 $what exit code 1: the screen stays under 9000 characters and names the file" ($r.code -eq 1 -and $r.out.Length -lt 9000 -and $path -and $path.StartsWith($w + '\') -and $r.out -match 'niets (is )?weggelaten') "length=$($r.out.Length) $(Show $r)"
    Test-That "TASK-46 AC3 ${what}: the file holds all $lines lines" ($got -eq $lines) "got=$got"
}
Test-ErrorSpill 'controle' $r 150 "'Subtotaal pagina \d+ excl\. btw': gedrukt"
Test-That 'TASK-46 AC1 the key lines come first: the count and the end total gap are on the screen' ($r.out -match '^\d+ probleem/problemen:' -and $r.out.IndexOf('eindtotaal klopt niet') -ge 0 -and $r.out.IndexOf('eindtotaal klopt niet') -lt 1500) (Show $r)
$fpX = 'd9' * 32; New-Doc $fpX
$totX = (1..150 | ForEach-Object { "{ `"pagina`": $_, `"label`": `"Subtotaal pagina $_ excl. btw`", `"gedrukt_cent`": $(100 + $_) }" }) -join ','
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpX`", `"posten`": [ ], `"totalen`": [ $totX ] }"
Test-ErrorSpill 'opslaan (refused)' $r 150 "pagina \d+, 'Subtotaal pagina \d+ excl\. btw': gedrukt"
Test-That 'TASK-46 AC1 opslaan: the first gaps are on the screen, whole' ($r.out -match "pagina 1, 'Subtotaal pagina 1 excl\. btw': gedrukt 101") (Show $r)
$r = Invoke-Werkmap 'controle' @('-Project', $p44)
Test-That 'TASK-46 AC2 the exit code is the same after the spill (controle 1)' ($r.code -eq 1) (Show $r)
$r = Invoke-Werkmap 'zoek' @('-Soort', 'klant')
Test-That 'TASK-46 AC2 a short error result is printed as it is, no file, exit 1' ($r.code -eq 1 -and $r.out -match '^Niet gedaan' -and $r.out -notmatch 'staat in') (Show $r)
# An uncaught error after a long output also ends with a non-zero exit code: it must spill too. A copy of the script whose
# controle prints 300 lines of 70 characters (21000, under the 24000 of a good result) and then throws.
$copyDir = Join-Path $base 'kopie\scripts'
[void][IO.Directory]::CreateDirectory($copyDir)
Copy-Item (Join-Path (Split-Path $Script) '..\sqlite3.json') (Join-Path $base 'kopie\sqlite3.json')
$src = [IO.File]::ReadAllText($Script, [Text.Encoding]::UTF8)
$marker = 'Write-Controle $found $script:roundingNotes'
$boom = '1..300 | ForEach-Object { [Console]::Out.WriteLine(("x" * 60) + (" regel {0:D4}" -f $_)) }; throw "boem"'
$copy = Join-Path $copyDir 'assistent.ps1'
[IO.File]::WriteAllText($copy, $src.Replace($marker, $boom), (New-Object Text.UTF8Encoding $true))
Test-That 'TASK-46 AC1 setup: the test copy of the script really throws after a long output' ($src.Contains($marker) -and (Get-Content $copy -Raw).Contains('throw "boem"')) ''
$saved = $Script; $Script = $copy
$r = Invoke-Werkmap 'controle' @('-Project', $p44)
$Script = $saved
$path = Get-NamedPath $r.out
$text = if ($path -and [IO.File]::Exists($path)) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) } else { '' }
Test-That 'TASK-46 AC1 an uncaught error after a long output: exit code stays non-zero, the screen is short, the file holds all 300 lines' (
    $r.code -ne 0 -and $r.out.Length -lt 9000 -and @([regex]::Matches($text, 'regel \d{4}')).Count -eq 300) (Show $r)

# The file cannot be written (the work folder refuses new files): a failed long result still prints a summary under 8000
# characters and says so, never the whole text.
$noWrite = Join-Path $base 'geenschrijf'
[void][IO.Directory]::CreateDirectory($noWrite)
Copy-Item (Join-Path $w 'assistent.db') $noWrite
$me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$acl = Get-Acl $noWrite
$rule = New-Object Security.AccessControl.FileSystemAccessRule($me, 'CreateFiles', 'Deny')
$acl.AddAccessRule($rule); Set-Acl $noWrite $acl
$wSaved = $w; $w = $noWrite
$r = Invoke-Werkmap 'controle' @('-Project', $p44)
$w = $wSaved
$acl.RemoveAccessRule($rule) | Out-Null; Set-Acl $noWrite $acl
Test-That 'TASK-46 AC1 the file cannot be written: exit 1, a summary under 8000 characters, one line that says so' (
    $r.code -eq 1 -and $r.out.Length -lt 8000 -and $r.out -match 'kon niet in een bestand worden gezet' -and $r.out -match 'eindtotaal klopt niet') (Show $r)

# ---- AC5: no output is cut. A made-up Project that makes each long verb long.
$p5 = 'TS44-LANG'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Lang', '-Code', $p5))
$fpM = '91' * 32; $fpN = '92' * 32; $fpO = '93' * 32; $fpV = '94' * 32
New-Doc $fpM $p5 'Offertes\2024-01-05 - Offerte Lang.pdf'
$long = (1..400 | ForEach-Object { "{ `"pagina`": $(1 + [int][Math]::Floor($_ / 50)), `"nummer`": `"$_`", `"tekst`": `"Post nummer $_ met een lange omschrijving van het werk dat gedaan wordt`", `"prijs_cent`": $(100 + $_), `"btw_bp`": 600, `"postgroep`": `"Groep $([int][Math]::Floor($_ / 40))`" }" }) -join ','
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpM`", `"posten`": [ $long ] }"
Test-That 'TASK-44 AC5 setup: a Document with 400 Posten is stored' ($r.code -eq 0) (Show $r)
function Test-Spilled([string]$what, [hashtable]$r, [scriptblock]$check) {
    $path = Get-NamedPath $r.out
    $full = if ($path -and [IO.File]::Exists($path)) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) } else { '' }
    $okShort = $r.out.Length -lt 10500
    $okFile = $path -and $path.StartsWith($w + '\') -and (Split-Path $path -Leaf).StartsWith('Uitvoer ') -and $full.Length -gt 30000
    $okFull = $false
    try { $okFull = [bool](& $check $full) } catch { $okFull = $false }
    Test-That "TASK-44 AC5 ${what}: a short summary with the path, the whole result in the file" ($okShort -and $okFile -and $okFull -and $r.out -match 'niets weggelaten') "short=$okShort file=$okFile full=$okFull length=$($r.out.Length) path=$path out=$($r.out.Substring(0, [Math]::Min(600, $r.out.Length)))"
}
$r = Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fpM)
Test-Spilled 'lezing' $r { param($t) @((ConvertFrom-Json -InputObject $t).posten).Count -eq 400 }
Test-That 'TASK-44 AC5 the summary of lezing says what the file holds' ($r.out -match 'posten: 400' -and $r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'waarden' @('-Project', $p5)
Test-Spilled 'waarden' $r { param($t) @(@((ConvertFrom-Json -InputObject $t).documenten)[0].posten).Count -eq 400 }
$r = Invoke-Werkmap 'totalen' @('-Project', $p5)
Test-Spilled 'totalen' $r { param($t) @((ConvertFrom-Json -InputObject $t).posten).Count -eq 400 }
$json = [IO.File]::ReadAllText((Get-NamedPath $r.out), [Text.Encoding]::UTF8)
Test-That 'TASK-44 AC5 a JSON result goes in the file with one line per Post, so it reads in pieces' (@($json -split "`n").Count -gt 400) "lines=$(@($json -split "`n").Count)"

# fouten: 150 Fouten with long texts
$docM = Invoke-Bulk "SELECT id FROM documenten WHERE vingerafdruk = '$fpM';"
[void](Invoke-Bulk @"
WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 150)
INSERT INTO fouten (document_id, pagina, wat_er_staat, juiste_waarde, bedrag_cent, waarom, zekerheid, vraag)
  SELECT $docM, 1, 'Fout nummer ' || i || ' ' || replace(hex(zeroblob(40)), '00', 'x'), NULL, i * 100, 'Een lange reden ' || replace(hex(zeroblob(60)), '00', 'y'), 'vermoeden',
    'Een lange vraag aan de gebruiker ' || replace(hex(zeroblob(60)), '00', 'z') FROM n;
"@)
$r = Invoke-Werkmap 'fouten' @('-Project', $p5)
Test-Spilled 'fouten' $r { param($t) (ConvertFrom-JsonText $t).Count -eq 150 }
Test-That 'TASK-44 AC5 the summary of fouten puts the biggest open Vermoeden first' ($r.out -match '150 Fouten: 0 Zeker, 150 Vermoeden' -and $r.out.IndexOf('Fout 150 ') -gt 0 -and $r.out.IndexOf('Fout 150 ') -lt $r.out.IndexOf('Fout 149 ') -and $r.out.IndexOf('Fout 149 ') -lt $r.out.IndexOf('Fout 148 ')) (Show $r)

# documenten: 120 Documenten with long copy names
[void](Invoke-Bulk @"
WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 120)
INSERT INTO documenten (project_id, vingerafdruk, kopie_pad)
  SELECT (SELECT id FROM projecten WHERE code = '$p5'), lower(hex(randomblob(32))), 'Offertes\2024-02-01 - Meetstaat nummer ' || i || ' ' || replace(hex(zeroblob(60)), '00', 'q') || '.pdf' FROM n;
"@)
$r = Invoke-Werkmap 'documenten' @('-Project', $p5)
Test-Spilled 'documenten' $r { param($t) (ConvertFrom-JsonText $t).Count -ge 120 }

# vragen: 120 open questions of the Expert
[void](Invoke-Bulk @"
WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 120)
INSERT INTO vragen (soort, document_id, gegevens, gesteld_op)
  SELECT 'expert', $docM, json_object('tabel', 'posten', 'rij', i, 'vraag', 'Een lange vraag ' || i || ' ' || replace(hex(zeroblob(80)), '00', 'v'), 'bedrag_cent', i * 100), '2026-01-01' FROM n;
"@)
$r = Invoke-Werkmap 'vragen' @('-Project', $p5)
Test-Spilled 'vragen' $r { param($t) (ConvertFrom-JsonText $t).Count -ge 120 }

# gelijkend: two more Documenten with 150 equal lines each (150 look-alike pairs)
New-Doc $fpN $p5; New-Doc $fpO $p5
$same = (1..150 | ForEach-Object { "{ `"pagina`": 1, `"nummer`": `"$_`", `"tekst`": `"Gelijke werkzaamheid $_ met een lange omschrijving erbij`", `"prijs_cent`": $(5000 + $_), `"btw_bp`": 600 }" }) -join ','
foreach ($fp in @($fpN, $fpO)) { [void](Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $same ] }") }
$r = Invoke-Werkmap 'gelijkend' @('-Project', $p5)
Test-Spilled 'gelijkend' $r { param($t) (ConvertFrom-JsonText $t).Count -ge 150 }

# controle on this Project: 150 pairs only counted, and no file needed when nothing else is long
$r = Invoke-Werkmap 'controle' @('-Project', $p5)
Test-That 'TASK-44 AC5 controle counts 150 look-alike pairs on one line and stays short' ($r.out -match '150 paar\(en\) regels lijken op elkaar' -and $r.out.Length -lt 3000) (Show $r)

# opslaan: a reading with 300 gaps is refused with one long message
$bad = (1..300 | ForEach-Object { "{ `"pagina`": $_, `"label`": `"Subtotaal pagina $_ excl. btw`", `"gedrukt_cent`": $(100 + $_) }" }) -join ','
$fpR = '95' * 32; New-Doc $fpR $p5
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpR`", `"posten`": [ ], `"totalen`": [ $bad ] }"
$pathR = Get-NamedPath $r.out
$textR = if ($pathR -and [IO.File]::Exists($pathR)) { [IO.File]::ReadAllText($pathR, [Text.Encoding]::UTF8) } else { '' }
Test-That 'TASK-44 AC5 opslaan: a refusal that lists 300 gaps is kept whole in a file; the exit code stays 1' (
    $r.code -eq 1 -and $r.out.Length -lt 10500 -and $r.out -match 'Niet opgeslagen' -and @([regex]::Matches($textR, 'gedrukt \d+')).Count -eq 300) "path=$pathR $(Show $r)"

# zoeklijst: 500 names
$namesFile = Join-Path $base 'namen.json'
[IO.File]::WriteAllText($namesFile, (ConvertTo-Json -InputObject @(1..500 | ForEach-Object { "Klant nummer $_ met een heel lange naam" }) -Compress), (New-Object Text.UTF8Encoding $false))
$r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Bestand', $namesFile)
Test-Spilled 'zoeklijst' $r { param($t) (ConvertFrom-JsonText $t).Count -eq 500 }

# tel: 300 files
$filesDir = Join-Path $base ('bestanden-' + ('x' * 40)); [void][IO.Directory]::CreateDirectory($filesDir)
$list = @(1..300 | ForEach-Object { $f = Join-Path $filesDir "document nummer $_ met een lange naam.txt"; [IO.File]::WriteAllText($f, 'x'); $f })
$listFile = Join-Path $base 'paden.json'
[IO.File]::WriteAllText($listFile, (ConvertTo-Json -InputObject $list -Compress), (New-Object Text.UTF8Encoding $false))
$r = Invoke-Werkmap 'tel' @('-Bestand', $listFile)
Test-Spilled 'tel' $r { param($t) @((ConvertFrom-Json -InputObject $t).bestanden).Count -eq 300 }

# nooitaangerekend: an Offerte of 250 Posten of which a Vordering charges one
$fpOf = '96' * 32; $fpVo = '97' * 32
New-Doc $fpOf $p5 'Offertes\2024-01-05 - Offerte Nooit.pdf'
New-Doc $fpVo $p5 'Vorderingen\vordering-nooit.pdf'
$many = (1..250 | ForEach-Object { "{ `"pagina`": 1, `"nummer`": `"$_`", `"tekst`": `"Nooit gedaan werk nummer $_ met een lange omschrijving`", `"prijs_cent`": $(2000 + $_), `"btw_bp`": 600 }" }) -join ','
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpOf`", `"posten`": [ $many ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpVo`", `"vordering`": { `"project`": `"$p5`", `"nummer`": 1, `"datum`": `"2024-03-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Nooit gedaan werk nummer 1 met een lange omschrijving`", `"aandeel_bp`": 10000, `"bedrag_cent`": 2001, `"btw_bp`": 600 } ] } }")
$ids = (Invoke-Bulk "SELECT (SELECT id FROM vorderingsregels LIMIT 1) || '|' || (SELECT id FROM posten WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpOf') AND nummer = '1');").Split('|')
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $ids[0], '-Post', $ids[1], '-Door', 'Claude'))
$r = Invoke-Werkmap 'nooitaangerekend' @('-Vingerafdruk', $fpOf, '-Datum', '2024-01-05')
Test-Spilled 'nooitaangerekend' $r { param($t) @((ConvertFrom-Json -InputObject $t).posten).Count -eq 249 }
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpOf, '-Datum', '2024-01-05')
Test-Spilled 'nooitbewaar' $r { param($t) @((ConvertFrom-Json -InputObject $t).posten).Count -eq 249 }

# ---- fix round 1 (review of TASK-44)
$p6 = 'TS44-REG'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Regressie', '-Code', $p6))
$xl6 = Join-Path $w 'Rapport6.xlsx'
# 1. A Vermoeden that the script closed reopens when the same gap returns; a user's Afhandeling stays.
$fpA6 = 'b1' * 32; New-Doc $fpA6 $p6
function New-EndRead([string]$fp, [int]$excl) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Verf`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Verf`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Behang`", `"prijs_cent`": 20000, `"btw_bp`": 600, `"postgroep`": `"Behang`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL VERF`", `"postgroep`": `"Verf`", `"gedrukt_cent`": 10000 }, { `"pagina`": 1, `"label`": `"TOTAAL BEHANG`", `"postgroep`": `"Behang`", `"gedrukt_cent`": 20000 },
      { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": $excl } ] }"
}
function Get-End6 { return @(Get-Fouten $p6 | Where-Object { $_.wat_er_staat -match '^Eindtotaal klopt niet' -and $_.wat_er_staat -match '250,00' }) }
[void](Save-Lezing (New-EndRead $fpA6 25000) @('-TeltNietOp'))
[void](Invoke-Werkmap 'excel' @('-Project', $p6, '-Bestand', $xl6))
$e1 = @(Get-End6)
Test-That 'TASK-44 fix 1 setup: the end total gap is stored open' ($e1.Count -eq 1 -and -not $e1[0].afhandeling) ($e1 | ConvertTo-Json -Compress)
[void](Save-Lezing (New-EndRead $fpA6 30000))
$r = Invoke-Werkmap 'excel' @('-Project', $p6, '-Bestand', $xl6)
$e2 = @(Get-End6)
Test-That 'TASK-44 fix 1 a gap that adds up after a re-read is closed by the script (the close step really runs)' ($e2.Count -eq 1 -and $e2[0].afhandeling -match '^gesloten door het script') "$(Show $r) $($e2 | ConvertTo-Json -Compress)"
[void](Save-Lezing (New-EndRead $fpA6 25000) @('-TeltNietOp'))
$r = Invoke-Werkmap 'excel' @('-Project', $p6, '-Bestand', $xl6)
$e3 = @(Get-End6)
Test-That 'TASK-44 fix 1 the same gap back after a re-read reopens: no script Afhandeling, still one row' ($e3.Count -eq 1 -and -not $e3[0].afhandeling -and $e3[0].id -eq $e1[0].id) "$(Show $r) $($e3 | ConvertTo-Json -Compress)"
[void](Invoke-Werkmap 'afhandeling' @('-Fout', [string]$e3[0].id, '-Afhandeling', 'De klant rekent het na', '-Door', 'gebruiker'))
[void](Invoke-Werkmap 'excel' @('-Project', $p6, '-Bestand', $xl6))
Test-That 'TASK-44 fix 1 an Afhandeling of the user is never touched by a returning gap' (@(Get-End6)[0].afhandeling -eq 'Antwoord van de gebruiker: De klant rekent het na') ''

# 2. An overall total, a carry-over or a VAT label is never a group: a total that does not add up stays a gap.
$labels = @('Totaal offerte', 'Totaal werken', 'Totaalprijs', 'Totaal vordering', 'Algemeen totaal', 'Total HTVA', 'Totaal na korting', 'Transport', 'Totaal excl. btw', 'Overdracht', 'Totaal te factureren', 'Totaal nu te factureren')
$i = 0
foreach ($lab in $labels) {
    $i++
    $fp = ($i.ToString('x2') + 'c0') * 16
    $pr = "TS44-L$i"
    [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', "Label $i", '-Code', $pr))
    New-Doc $fp $pr
    [void](Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Werk $i`", `"prijs_cent`": 8000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"$lab`", `"gedrukt_cent`": 90000 } ] }" @('-TeltNietOp'))
    $r = Invoke-Werkmap 'controle' @('-Project', $pr)
    Test-That "TASK-44 fix 2 the label '$lab' is a gap that does not add up, not a reading problem" ($r.out -match "telt niet op: pagina 1, '$lab': gedrukt 90000, regels 8000" -and $r.out -notmatch 'leesprobleem:') (Show $r)
}
$fpX = 'd9' * 32; New-Doc $fpX $p6
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpX`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Enig werk`", `"prijs_cent`": 5000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal offerte`", `"gedrukt_cent`": 5000 }, { `"pagina`": 1, `"label`": `"Totaal werken`", `"gedrukt_cent`": 5000 }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 5000 } ] }")
$r = Invoke-Werkmap 'controle' @('-Project', $p6)
Test-That 'TASK-44 fix 2 two overall totals are no group totals: no false end total gap' ($r.out -notmatch "Excl\. btw': gedrukt 5000") (Show $r)

# 4. Only the excl. VAT total of a group counts as its group total: an incl. total with the same postgroep does not replace it.
$fpI = 'e8' * 32; New-Doc $fpI $p6
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpI`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Parket`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" },
  { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Deurtje`", `"prijs_cent`": 20000, `"btw_bp`": 600, `"postgroep`": `"Deuren`" } ],
  `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL VLOEREN`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": 10000 }, { `"pagina`": 1, `"label`": `"TOTAAL DEUREN`", `"postgroep`": `"Deuren`", `"gedrukt_cent`": 20000 },
  { `"pagina`": 1, `"label`": `"Totaal vloeren incl. btw`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": 10600 }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 30000 } ] }"
$r2 = Invoke-Werkmap 'controle' @('-Project', $p6)
Test-That 'TASK-44 fix 4 an incl. btw total of a group does not stand for the group: no false end total gap' ($r.code -eq 0 -and $r2.out -notmatch "Excl\. btw': gedrukt 30000, de ") "$(Show $r) $(Show $r2)"
# 7. A printed Korting between the group totals and the end total is allowed: 100,00 + 200,00 = 300,00 less 5% = 285,00.
$fpK = 'f7' * 32; New-Doc $fpK $p6
function New-KortingRead([string]$fp, [int]$excl) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Kast`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"korting_bp`": 500, `"postgroep`": `"Kasten`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Tafel`", `"prijs_cent`": 20000, `"btw_bp`": 600, `"korting_bp`": 500, `"postgroep`": `"Tafels`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL KASTEN`", `"postgroep`": `"Kasten`", `"gedrukt_cent`": 10000 }, { `"pagina`": 1, `"label`": `"TOTAAL TAFELS`", `"postgroep`": `"Tafels`", `"gedrukt_cent`": 20000 },
      { `"pagina`": 1, `"label`": `"Korting 5%`", `"gedrukt_cent`": 1500 }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": $excl } ] }"
}
[void](Save-Lezing (New-KortingRead $fpK 28500) @('-TeltNietOp'))
$r = Invoke-Werkmap 'controle' @('-Project', $p6)
Test-That 'TASK-44 fix 7 an end total that equals the group totals less the printed Korting is explained' ($r.out -notmatch "eindtotaal klopt niet[^`n]*'Excl\. btw': gedrukt 28500") (Show $r)
[void](Save-Lezing (New-KortingRead $fpK 27000) @('-TeltNietOp'))
$r = Invoke-Werkmap 'controle' @('-Project', $p6)
Test-That 'TASK-44 fix 7 an end total that is off even after the Korting is still reported' ($r.out -match "eindtotaal klopt niet[^`n]*'Excl\. btw': gedrukt 27000, de 2 groepstotalen samen 30000") (Show $r)

# 3. Two runs that write a file keep two files (one name per run).
function New-BadRead([string]$fp, [int]$offset) {
    $t = (1..400 | ForEach-Object { "{ `"pagina`": $_, `"label`": `"Subtotaal pagina $_ excl. btw`", `"gedrukt_cent`": $($offset + $_) }" }) -join ','
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ ], `"totalen`": [ $t ] }"
}
$fpR1 = 'a7' * 32; $fpR2 = 'a8' * 32; New-Doc $fpR1 $p6; New-Doc $fpR2 $p6
$ra = Save-Lezing (New-BadRead $fpR1 100)
$rb = Save-Lezing (New-BadRead $fpR2 90000)
$pa = Get-NamedPath $ra.out; $pb = Get-NamedPath $rb.out
$ta = if ($pa -and [IO.File]::Exists($pa)) { [IO.File]::ReadAllText($pa) } else { '' }
$tb = if ($pb -and [IO.File]::Exists($pb)) { [IO.File]::ReadAllText($pb) } else { '' }
Test-That 'TASK-44 fix 3 two opslaan refusals keep two files, each with its own gaps' ($pa -and $pb -and $pa -ne $pb -and $ta -match 'gedrukt 101,' -and $tb -match 'gedrukt 90001,' -and $ta -notmatch 'gedrukt 90001,') "pa=$pa pb=$pb $($ra.out.Substring(0, [Math]::Min(300, $ra.out.Length)))"
[void](Save-Lezing (New-BadRead $fpR1 100) @('-TeltNietOp'))
$ca = Invoke-Werkmap 'controle' @('-Project', $p6); $cb = Invoke-Werkmap 'controle' @('-Project', $p6)
$qa = Get-NamedPath $ca.out; $qb = Get-NamedPath $cb.out
Test-That 'TASK-44 fix 3 and 5 two runs of controle keep two files, and no file name is shared with another verb' ($qa -and $qb -and $qa -ne $qb -and [IO.File]::Exists($qa) -and [IO.File]::Exists($qb) -and $qa -ne $pa) "qa=$qa qb=$qb"

# A short result is printed as it is, and the exit code of a refusal stays.
$r = Invoke-Werkmap 'controle' @('-Project', 'GEEN-PRO')
Test-That 'TASK-44 AC5 a short result is printed as it is, with no file and the same exit code' ($r.code -eq 1 -and $r.out -match 'GEEN-PRO' -and $r.out -notmatch 'niets weggelaten') (Show $r)

# ---- TASK-48: fewer false alarms from the script total checks, one Fout raised once (EXP-18, EXP-16, LZR-03, XLS-05)
# EXP-18: a gap never waits for a re-read and no state can hide or close a standing gap.
$p48 = 'TS48-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Eenmaal', '-Code', $p48))
$xl48 = Join-Path $w 'Rapport48.xlsx'
function Get-Script48([string]$project, [string]$what) { return @(Get-Fouten $project | Where-Object { $_.wat_er_staat -match $what }) }
# Document Z: Vloeren has lines 100,00 + 50,00 = 150,00 and its total 150,00. The printed group total TOTAAL DEUREN (200,00) has
# no line under its postgroep 'Deuren': the two door lines (100,00 each) sit under 'Deuren - Begane grond'. That is a reading
# problem for the Lezer (AC1) and a Vermoeden at once. The groups print 150,00 + 200,00 = 350,00; the end total says $excl.
function New-Z48([string]$fp, [int]$excl) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Tegels`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plint`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" },
      { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Deur A`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Deuren - Begane grond`" },
      { `"pagina`": 1, `"nummer`": `"4`", `"tekst`": `"Deur B`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Deuren - Begane grond`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL VLOEREN`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": 15000 }, { `"pagina`": 1, `"label`": `"TOTAAL DEUREN`", `"postgroep`": `"Deuren`", `"gedrukt_cent`": 20000 },
      { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": $excl } ] }"
}
$fpZ = 'e4' * 32; New-Doc $fpZ $p48
$r = Save-Lezing (New-Z48 $fpZ 15000) @('-TeltNietOp')
Test-That 'EXP-18 TASK-48 setup: the reading with the empty group is stored with the mark' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'controle' @('-Project', $p48)
Test-That 'LZR-03 TASK-48 AC1 controle shows a group total whose lines add up to 0,00 as a leesprobleem for the Lezer, not a gap' (
    $r.code -eq 1 -and $r.out -match "leesprobleem: groepstotaal pagina 1, 'TOTAAL DEUREN': gedrukt 20000 heeft geen regels in zijn postgroep 'Deuren'" -and $r.out -match 'opnieuw' -and $r.out -notmatch "telt niet op: pagina 1, 'TOTAAL DEUREN'") (Show $r)
$r = Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48)
$g48 = @(Get-Script48 $p48 '^Groepstotaal klopt niet.*TOTAAL DEUREN'); $e48 = @(Get-Script48 $p48 '^Eindtotaal klopt niet')
Test-That 'EXP-18 TASK-48 AC1 excel stores the empty group at once as a Vermoeden with its amount and the question to read again first' (
    $r.code -eq 0 -and $g48.Count -eq 1 -and $g48[0].zekerheid -eq 'vermoeden' -and $g48[0].bedrag_cent -eq 20000 -and $g48[0].vraag -match 'Lees het Document eerst opnieuw' -and $g48[0].vraag -match 'andere groep') "$(Show $r) $($g48 | ConvertTo-Json -Compress)"
Test-That 'EXP-18 TASK-48 AC2 and the end total gap that follows from it is stored too (350,00 against 150,00: 200,00), also at once' (
    $e48.Count -eq 1 -and $e48[0].zekerheid -eq 'vermoeden' -and $e48[0].bedrag_cent -eq 20000 -and -not $e48[0].afhandeling) "$(Show $r) $($e48 | ConvertTo-Json -Compress)"
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
[void](Save-Lezing (New-Z48 $fpZ 15000) @('-TeltNietOp'))
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$g48b = @(Get-Script48 $p48 '^(Groepstotaal|Eindtotaal) klopt niet')
Test-That 'EXP-18 TASK-48 no state hides or closes a standing gap: run again and read again with the same gap, both rows stay open' (
    $g48b.Count -eq 2 -and @($g48b | Where-Object { $_.afhandeling }).Count -eq 0 -and $g48b[0].id -eq (@($g48 + $e48 | Sort-Object id)[0]).id) ($g48b | ConvertTo-Json -Compress)
$fixed48 = (New-Z48 $fpZ 35000).Replace('Deuren - Begane grond', 'Deuren')
[void](Save-Lezing $fixed48)
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
Test-That 'EXP-18 TASK-48 AC1 a re-read that fixes the postgroep closes both Vermoeden (the rows stay)' (
    @(Get-Script48 $p48 '^(Groepstotaal|Eindtotaal) klopt niet' | Where-Object { $_.afhandeling -match '^gesloten door het script' }).Count -eq 2) ((Get-Script48 $p48 '^(Groepstotaal|Eindtotaal) klopt niet') | ConvertTo-Json -Compress)

# B: a parent group total that is the sum of its printed sub-group totals is explained (0,01); any other stays a gap.
$p48b = 'TS48-OUD'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Ouder', '-Code', $p48b))
function New-Parent48([string]$fp, [int]$parent) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Tegels`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Vloeren - Gelijkvloers`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plint`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"postgroep`": `"Vloeren - Verdieping 1`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"Vloeren - Gelijkvloers`", `"postgroep`": `"Vloeren - Gelijkvloers`", `"gedrukt_cent`": 10000 }, { `"pagina`": 1, `"label`": `"Vloeren - Verdieping 1`", `"postgroep`": `"Vloeren - Verdieping 1`", `"gedrukt_cent`": 5000 },
      { `"pagina`": 1, `"label`": `"TOTAAL VLOEREN 6%`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": $parent }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": $parent } ] }"
}
$fpP = 'f4' * 32; New-Doc $fpP $p48b
$r = Save-Lezing (New-Parent48 $fpP 15000)
Test-That 'EXP-18 LZR-03 TASK-48 B a parent total equal to its sub-group totals (100,00 + 50,00) is no gap: the reading is stored with no refusal' ($r.code -eq 0 -and $r.out -match 'telt op') (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', $p48b, '-Bestand', (Join-Path $w 'Rapport48b.xlsx')))
$c = Invoke-Werkmap 'controle' @('-Project', $p48b)
Test-That 'EXP-18 XLS-05 TASK-48 B no leesprobleem, no end total gap and no Vermoeden for the explained parent total (the sub-groups are not added twice)' (
    $c.out -notmatch 'leesprobleem' -and $c.out -notmatch 'eindtotaal klopt niet' -and (Get-Script48 $p48b '^(Groepstotaal|Eindtotaal) klopt niet').Count -eq 0) (Show $c)
$fpP2 = 'f5' * 32; New-Doc $fpP2 $p48b
[void](Save-Lezing (New-Parent48 $fpP2 16000) @('-TeltNietOp'))
$c = Invoke-Werkmap 'controle' @('-Project', $p48b)
[void](Invoke-Werkmap 'excel' @('-Project', $p48b, '-Bestand', (Join-Path $w 'Rapport48b.xlsx')))
$off = @(Get-Script48 $p48b "^Groepstotaal klopt niet.*TOTAAL VLOEREN 6% 160,00")
Test-That 'EXP-18 TASK-48 B a parent total that is off by 1,00 stays a gap: a leesprobleem in controle and a Vermoeden of 160,00 in the database' (
    $c.out -match "leesprobleem: groepstotaal pagina 1, 'TOTAAL VLOEREN 6%': gedrukt 16000" -and $off.Count -eq 1 -and $off[0].zekerheid -eq 'vermoeden' -and $off[0].bedrag_cent -eq 16000) "$(Show $c) $($off | ConvertTo-Json -Compress)"

# AC3 (EXP-16, EXP-18): the Expert has a Fout that is still open on the same Document, page and amount and about a total:
# the script row is stored closed with the link to that Fout. Anything else is another finding: both stay.
function New-Gap48([string]$fp, [int]$printed) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Parket`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plint eik`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL VLOEREN`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": $printed } ] }"
}
function Get-DocFouten([string]$fp) { return @(Get-Fouten $p48 | Where-Object { $_.document -eq $fp }) }
function Get-ScriptRow([string]$fp) { return @(Get-DocFouten $fp | Where-Object { $_.wat_er_staat -match '^Groepstotaal klopt niet' }) }
function New-ExpertFout([string]$fp, [string]$what, [string]$cent) { return Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp, '-Pagina', '1', '-WatErStaat', $what, '-Juist', '200,00', '-Bedrag', $cent, '-Waarom', 'het groepstotaal telt te veel') }
$fpY = 'e5' * 32; New-Doc $fpY $p48
[void](Save-Lezing (New-Gap48 $fpY 20000) @('-TeltNietOp'))
$r = New-ExpertFout $fpY 'Totaal vloeren laat 50,00 weg' '5001'
Test-That 'EXP-16 TASK-48 AC3 setup: the Expert stores a Zeker Fout about the total, 50,01 (within 0,01 of the 50,00 gap)' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48)
$y = @(Get-DocFouten $fpY); $yx = @($y | Where-Object { $_.zekerheid -eq 'zeker' }); $ys = @(Get-ScriptRow $fpY)
Test-That 'EXP-16 EXP-18 TASK-48 AC3 the script row for the same finding is closed with the link to the Expert Fout in its own Afhandeling, and stdout names it' (
    $ys.Count -eq 1 -and $ys[0].afhandeling -match "^gesloten door het script: dezelfde bevinding als Fout $($yx[0].id) " -and -not $yx[0].afhandeling -and $r.out -match "al door de Expert bewaard.*Fout $($yx[0].id)\b") "$(Show $r) $($y | ConvertTo-Json -Compress)"
# The Expert's Fout is closed by the user: the standing gap opens again by itself.
[void](Invoke-Werkmap 'afhandeling' @('-Fout', [string]$yx[0].id, '-Afhandeling', 'De klant rekent het na', '-Door', 'gebruiker'))
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
Test-That 'EXP-18 TASK-48 AC3 when the Expert Fout is closed the script row opens again (a gap is never left hidden behind a closed Fout)' (@(Get-ScriptRow $fpY)[0].afhandeling -eq $null) ((Get-ScriptRow $fpY) | ConvertTo-Json -Compress)
# TASK-66 (TASK-49 note): only an open Fout of the Expert covers a total gap. An open row of another check of the script (here a line
# check row that names the same total, on the same page, with the same amount) is not the Expert: the gap stays open.
$fpZ = 'ea' * 32; New-Doc $fpZ $p48
[void](Save-Lezing (New-Gap48 $fpZ 20000) @('-TeltNietOp'))
[void](Invoke-Bulk "INSERT INTO fouten (document_id, pagina, wat_er_staat, bedrag_cent, waarom, zekerheid, vraag) SELECT id, 1, 'Post zit niet in het gedrukte totaal: TOTAAL VLOEREN', 5000, 'x', 'vermoeden', 'Vraag?' FROM documenten WHERE vingerafdruk = '$fpZ';")
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$zRows = @(Get-ScriptRow $fpZ)
Test-That 'EXP-18 TASK-66 a row of the line check is no Expert Fout: the total gap on the same page and amount stays open, not closed as the same finding' ($zRows.Count -eq 1 -and -not $zRows[0].afhandeling) ($zRows | ConvertTo-Json -Compress)
# Not about a total: "prijs te hoog" of 50,00 on the same page and amount is another finding: both stay open.
$fpY2 = 'e6' * 32; New-Doc $fpY2 $p48
[void](Save-Lezing (New-Gap48 $fpY2 20000) @('-TeltNietOp'))
[void](New-ExpertFout $fpY2 'Parket prijs te hoog' '5000')
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$z = @(Get-DocFouten $fpY2)
Test-That 'EXP-18 TASK-48 AC3 an Expert Fout about a price, with the same page and amount as a total gap, is not the same Fout: both stay open' (
    $z.Count -eq 2 -and @($z | Where-Object { $_.afhandeling }).Count -eq 0) ($z | ConvertTo-Json -Compress)
# Another amount: both stay. An Expert Fout that was answered or closed is no cover either.
$fpY3 = 'e7' * 32; New-Doc $fpY3 $p48
[void](Save-Lezing (New-Gap48 $fpY3 20000) @('-TeltNietOp'))
[void](New-ExpertFout $fpY3 'Totaal vloeren laat een ander bedrag weg' '4000')
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
Test-That 'EXP-18 TASK-48 AC3 another amount on the same page is another Fout: the script row stays open' (@(Get-ScriptRow $fpY3)[0].afhandeling -eq $null -and @(Get-DocFouten $fpY3).Count -eq 2) ((Get-DocFouten $fpY3) | ConvertTo-Json -Compress)
# The script stored its Vermoeden first, the Expert stores the same Fout later as Zeker (also 0,01 off): TASK-80 AC3 refuses
# the new row and points to bevestig -Waarom, which makes the script row Zeker in place (before TASK-80 the next run closed
# the script row as "dezelfde bevinding" behind the new row, as t67-r3 did by hand).
$fpY4 = 'e9' * 32; New-Doc $fpY4 $p48
[void](Save-Lezing (New-Gap48 $fpY4 20000) @('-TeltNietOp'))
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$before4 = @(Get-ScriptRow $fpY4)
$r4 = @((New-ExpertFout $fpY4 'Totaal vloeren laat 50,00 weg' '5000'), (New-ExpertFout $fpY4 'Totaal vloeren laat 50,01 weg' '5001'))
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$after4 = @(Get-ScriptRow $fpY4)
Test-That 'EXP-16 TASK-48 TASK-80 AC3 a Zeker the Expert stores later on a script Vermoeden (same or 0,01 off) is refused and points to bevestig; the script row stays one, open (same id)' (
    $before4.Count -eq 1 -and -not $before4[0].afhandeling -and @($r4 | Where-Object { $_.code -eq 1 -and $_.out.Contains("bevestig -Fout '$($before4[0].id)' -Waarom") }).Count -eq 2 -and
    @(Get-DocFouten $fpY4).Count -eq 1 -and $after4[0].id -eq $before4[0].id -and -not $after4[0].afhandeling) "$($r4 | ForEach-Object { Show $_ }) $($after4 | ConvertTo-Json -Compress)"

# D: the Korting between the group sum and the end total counts once (EXP-18, XLS-05).
function New-KortRead([string]$fp, [int]$end, [bool]$inside) {
    # Verf 100,00 and Behang 200,00; a Korting of 30,00 printed in its own group. $inside: the Korting is a line of Behang
    # (17.000 net) and printed under that group; also on the summary without a group.
    if ($inside) {
        $lines = "{ `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Behang`", `"prijs_cent`": 20000, `"btw_bp`": 600, `"postgroep`": `"Behang`" }, { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Korting`", `"prijs_cent`": -3000, `"btw_bp`": 600, `"postgroep`": `"Behang`" }"
        $tot = "{ `"pagina`": 1, `"label`": `"TOTAAL BEHANG`", `"postgroep`": `"Behang`", `"gedrukt_cent`": 17000 }, { `"pagina`": 1, `"label`": `"Korting Behang`", `"postgroep`": `"Behang`", `"gedrukt_cent`": -3000 }, { `"pagina`": 1, `"label`": `"Korting`", `"gedrukt_cent`": -3000 }"
    } else {
        $lines = "{ `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Behang`", `"prijs_cent`": 20000, `"btw_bp`": 600, `"postgroep`": `"Behang`" }, { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Korting`", `"prijs_cent`": -3000, `"btw_bp`": 600, `"postgroep`": `"Korting`" }"
        $tot = "{ `"pagina`": 1, `"label`": `"TOTAAL BEHANG`", `"postgroep`": `"Behang`", `"gedrukt_cent`": 20000 }, { `"pagina`": 1, `"label`": `"Korting`", `"postgroep`": `"Korting`", `"gedrukt_cent`": -3000 }, { `"pagina`": 1, `"label`": `"Korting 10%`", `"gedrukt_cent`": -3000 }"
    }
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Verf`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Verf`" }, $lines ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL VERF`", `"postgroep`": `"Verf`", `"gedrukt_cent`": 10000 }, $tot, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": $end } ] }"
}
$kortCases = @(
    @{ n = 1; fp = 'c1' * 32; end = 27000; inside = $false; gap = $false; what = 'a Korting printed in its group and on the summary is taken off once: 300,00 less 30,00 = 270,00 is explained' },
    @{ n = 2; fp = 'c2' * 32; end = 24000; inside = $false; gap = $true; what = 'the same Korting is not taken off twice: an end total of 240,00 stays a gap' },
    @{ n = 3; fp = 'c3' * 32; end = 27000; inside = $true; gap = $false; what = 'a Korting that is inside its group net total is not added again: 270,00 is explained' },
    @{ n = 4; fp = 'c4' * 32; end = 24000; inside = $true; gap = $true; what = 'a Korting inside its group net total is not taken off a second time: an end total of 240,00 stays a gap' })
foreach ($case in $kortCases) {
    $pk = "TS48-K$($case.n)"
    [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', "Korting $($case.n)", '-Code', $pk))
    New-Doc $case.fp $pk
    [void](Save-Lezing (New-KortRead $case.fp $case.end $case.inside) @('-TeltNietOp'))
    $r = Invoke-Werkmap 'controle' @('-Project', $pk)
    $hit = $r.out -match "eindtotaal klopt niet[^`n]*'Excl\. btw': gedrukt $($case.end)"
    Test-That "EXP-18 XLS-05 TASK-48 D case $($case.n): $($case.what)" ($hit -eq $case.gap) (Show $r)
}

# TASK-49 AC1: the close step of the totals check touches only the script's own rows, exact and case-sensitive. A Document that adds up
# has no script row; an open Vermoeden of the Expert on it whose text starts like a totals row in another case (or with no colon) stays open.
$fpK = 'c9' * 32; New-Doc $fpK $p48
[void](Save-Lezing (New-Gap48 $fpK 15000) @('-TeltNietOp'))
$kx1 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpK, '-Pagina', '1', '-WatErStaat', 'EINDTOTAAL klopt niet met de groepstotalen: van de Expert', '-Bedrag', '1234', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Vraag van de Expert?')
$kx2 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpK, '-Pagina', '1', '-WatErStaat', 'groepstotaal klopt niet met zijn regels: van de Expert', '-Bedrag', '1235', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Vraag van de Expert?')
$kx3 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpK, '-Pagina', '1', '-WatErStaat', 'Eindtotaal klopt niet met de groepstotalen volgens de Expert', '-Bedrag', '1236', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Vraag van de Expert?')
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$kx = @(Get-DocFouten $fpK)
Test-That 'TASK-49 AC1 an Expert Vermoeden that starts like a totals row in another case (or with no colon) is not closed by the script' (
    $kx1.code -eq 0 -and $kx2.code -eq 0 -and $kx3.code -eq 0 -and $kx.Count -eq 3 -and @($kx | Where-Object { $_.afhandeling }).Count -eq 0) "$(Show $kx1) $($kx | ConvertTo-Json -Compress)"

# ---- TASK-82 (EXP-18, EXP-19, LZR-03): a btw-rate column holds the lines at its rate; a Korting and a Btw are held by their own rule
# (rate times base), never as a sum of lines. Never exempt: a column, a Korting or a Btw that its rule does not explain stays a gap.
$p82 = 'TS82-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Btw kolommen', '-Code', $p82))
function New-Line82([string]$tekst, [int]$cent, [int]$bp) { return "{ `"pagina`": 1, `"tekst`": `"$tekst`", `"prijs_cent`": $cent, `"btw_bp`": $bp }" }
function New-Total82([string]$label, [int]$cent) { return "{ `"pagina`": 1, `"label`": `"$label`", `"gedrukt_cent`": $cent }" }
function New-Read82([string]$fp, [string[]]$lines, [string[]]$totals) { return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($lines -join ', ') ], `"totalen`": [ $($totals -join ', ') ] }" }
# A Factuur in columns: 1.000,00 at 6% and 200,00 at 21%. Excl. 6% 1.000,00; 21% 200,00; 0% and 12% empty; btw 60,00 and 42,00; incl. 1.060,00 and 242,00.
$cols82 = @((New-Total82 'Excl. btw 0% BTW' 0), (New-Total82 'Excl. btw 6,00% BTW' 100000), (New-Total82 'Excl. btw 12,00% BTW' 0), (New-Total82 'Excl. btw 21,00% BTW' 20000),
    (New-Total82 'Excl. btw totaal' 120000), (New-Total82 'Btw 0%' 0), (New-Total82 'Btw 6%' 6000), (New-Total82 'Btw 21%' 4200), (New-Total82 'Btw totaal' 10200),
    (New-Total82 'Incl. btw 0% BTW' 0), (New-Total82 'Incl. btw 6,00% BTW' 106000), (New-Total82 'Incl. btw 12,00% BTW' 0), (New-Total82 'Incl. btw 21,00% BTW' 24200), (New-Total82 'Incl. btw totaal' 130200))
$fpC82 = '81' * 32; New-Doc $fpC82 $p82
$r = Save-Lezing (New-Read82 $fpC82 @((New-Line82 'Dakwerk' 100000 600), (New-Line82 'Werfkosten' 20000 2100)) $cols82)
Test-That 'TASK-82 AC1 LZR-03 each btw-rate column (excl., btw, incl.; an empty one too) is held against the lines at its rate: the Factuur adds up' ($r.code -eq 0 -and $r.out -notmatch 'telt niet op') (Show $r)
# The same columns, but the 200,00 line is read at 6% while the Factuur prints it at 21%: both columns must stay gaps (EXP-18).
$fpD82 = '82' * 32; New-Doc $fpD82 $p82
$r = Save-Lezing (New-Read82 $fpD82 @((New-Line82 'Dakwerk' 100000 600), (New-Line82 'Werfkosten' 20000 600)) $cols82)
Test-That 'TASK-82 AC1 EXP-18 LZR-03 a line at another rate than its column: the 6% and the 21% column are both raised with the 200,00 (never exempt)' (
    $r.code -ne 0 -and $r.out -match "'Excl\. btw 6,00% BTW': gedrukt 100000, regels 120000, verschil -20000" -and $r.out -match "'Excl\. btw 21,00% BTW': gedrukt 20000, regels 0, verschil 20000") (Show $r)
# Korting 5% of a printed base, and Btw 6% of the printed base: the lines sum to 1.000,00, but the printed Excl. btw says 1.200,00 (a gap).
# 5% of 1.200,00 = 60,00; 6% of 1.200,00 = 72,00. Only the Excl. btw is the gap; the Korting and the Btw hold by their own rule.
$fpE82 = '83' * 32; New-Doc $fpE82 $p82
$r = Save-Lezing (New-Read82 $fpE82 @((New-Line82 'Gevel' 100000 600)) @((New-Total82 'Excl. btw' 120000), (New-Total82 'Korting 5%' 6000), (New-Total82 'Btw 6%' 7200)))
Test-That 'TASK-82 AC2 EXP-18 LZR-03 a Korting and a Btw that are rate times the printed base are no gap; the base that its lines do not explain is' (
    $r.code -ne 0 -and $r.out -match "'Excl\. btw': gedrukt 120000, regels 100000, verschil 20000" -and $r.out -notmatch "'Korting 5%'" -and $r.out -notmatch "'Btw 6%'") (Show $r)
[void](Save-Lezing (New-Read82 $fpE82 @((New-Line82 'Gevel' 100000 600)) @((New-Total82 'Excl. btw' 120000), (New-Total82 'Korting 5%' 6000), (New-Total82 'Btw 6%' 7200))) @('-TeltNietOp'))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpE82)
Test-That 'TASK-82 AC2 EXP-19 nagekeken names only the base gap, not the Korting or the Btw' ($r.code -ne 0 -and $r.out -match "'Excl\. btw': verschil 200,00" -and $r.out -notmatch "Korting 5%" -and $r.out -notmatch "'Btw 6%'") (Show $r)
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpE82, '-Pagina', '1', '-WatErStaat', 'Excl. btw 1.200,00 is 200,00 meer dan de regels', '-Bedrag', '20000', '-Waarom', 'de regels tellen 1.000,00', '-Zekerheid', 'vermoeden', '-Tekst', 'Ontbreekt er een regel?'))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpE82)
Test-That 'TASK-82 AC2 EXP-19 with the base gap raised the Document closes: no Vermoeden is needed for the Korting or the Btw' ($r.code -eq 0) (Show $r)
# A Korting or a Btw that its rule does not explain stays a gap: Korting 5% 70,00 (5% of 1.000,00 is 50,00) and Btw 6% 75,00 (6% of 1.000,00 is 60,00).
$fpF82 = '84' * 32; New-Doc $fpF82 $p82
$r = Save-Lezing (New-Read82 $fpF82 @((New-Line82 'Gevel' 100000 600)) @((New-Total82 'Excl. btw' 100000), (New-Total82 'Korting 5%' 7000), (New-Total82 'Btw 6%' 7500)))
Test-That 'TASK-82 AC2 EXP-18 LZR-03 a Korting and a Btw that are not rate times any base stay gaps, against their own rule' (
    $r.code -ne 0 -and $r.out -match "'Korting 5%': gedrukt 7000, regels 5000, verschil 2000" -and $r.out -match "'Btw 6%': gedrukt 7500, regels 6000, verschil 1500" -and $r.out -notmatch "'Excl\. btw'") (Show $r)
# Btw after a printed Korting: Subtotaal 1.000,00, Korting 5% 50,00, Btw 6% of 950,00 = 57,00; and a Korting printed as a minus amount (-50,00).
$fpG82 = '85' * 32; New-Doc $fpG82 $p82
$r = Save-Lezing (New-Read82 $fpG82 @((New-Line82 'Gevel' 100000 600)) @((New-Total82 'Subtotaal' 100000), (New-Total82 'Korting 5%' -5000), (New-Total82 'Btw 6%' 5700)))
Test-That 'TASK-82 AC2 LZR-03 a Btw of the base less the printed Korting, and a Korting printed as a minus amount, hold by their own rule' ($r.code -eq 0 -and $r.out -notmatch 'telt niet op') (Show $r)
# A Korting line inside the lines (a Factuur that lists the Korting as a line): the Korting total is 5% of the other lines.
$fpH82 = '86' * 32; New-Doc $fpH82 $p82
$r = Save-Lezing (New-Read82 $fpH82 @((New-Line82 'Gevel' 100000 600), (New-Line82 'Korting 5%' -5000 600)) @((New-Total82 'Korting 5%' -5000), (New-Total82 'Excl. btw' 95000), (New-Total82 'Btw 6%' 5700)))
Test-That 'TASK-82 AC2 LZR-03 a Korting total next to its own Korting line is 5% of the other lines' ($r.code -eq 0 -and $r.out -notmatch 'telt niet op') (Show $r)

# ---- TASK-82 fix round 1 (review): the own rule never hides a real gap (EXP-18). A line or total with a page, a Postgroep, a korting or no rate.
function New-Line82x([string]$tekst, [int]$cent, $bp, [string]$groep = '', $korting = $null) {
    $rate = if ($null -eq $bp) { '' } else { ", `"btw_bp`": $bp" }
    $g = if ($groep) { ", `"postgroep`": `"$groep`"" } else { '' }
    $kb = if ($null -ne $korting) { ", `"korting_bp`": $korting" } else { '' }
    return "{ `"pagina`": 1, `"tekst`": `"$tekst`", `"prijs_cent`": $cent$rate$g$kb }"
}
function New-Total82x([string]$label, [int]$cent, [int]$page = 1, [string]$groep = '') {
    $g = if ($groep) { ", `"postgroep`": `"$groep`"" } else { '' }
    return "{ `"pagina`": $page, `"label`": `"$label`", `"gedrukt_cent`": $cent$g }"
}
$n82 = 0
function Save-Probe82([string[]]$lines, [string[]]$totals) {
    $script:n82++
    $fp =('{0:x2}' -f (0x40 + $script:n82)) * 32
    New-Doc $fp $p82
    return Save-Lezing (New-Read82 $fp $lines $totals)
}
# P1: Btw 6% 63,60 is 6% of the incl. Totaal 1.060,00 (btw on btw). An incl. Totaal is no base: the Btw is raised (6% of 1.000,00 is 60,00).
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600)) @((New-Total82x 'Excl. btw' 100000), (New-Total82x 'Btw 6%' 6360), (New-Total82x 'Totaal' 106000))
Test-That 'TASK-82 fix 1 EXP-18 LZR-03 a Btw that is its rate of the incl. Totaal is raised: an incl. total is no base' ($r.code -ne 0 -and $r.out -match "'Btw 6%': gedrukt 6360, regels 6000, verschil 360") (Show $r)
# P9: groups A 1.000,00 and B 1.200,00, Excl. btw 2.200,00; Btw 6% 72,00 is 6% of group B only. A group total is no base: raised.
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600 'A'), (New-Line82x 'Dak' 120000 600 'B')) @((New-Total82x 'A' 100000 1 'A'), (New-Total82x 'B' 120000 1 'B'), (New-Total82x 'Excl. btw' 220000), (New-Total82x 'Btw 6%' 7200))
Test-That 'TASK-82 fix 1 EXP-18 LZR-03 a Btw that is its rate of one group total only is raised: a total with a Postgroep is no base' ($r.code -ne 0 -and $r.out -match "'Btw 6%': gedrukt 7200, regels 13200, verschil -6000") (Show $r)
# P3: groups A and B 1.000,00 each, a Korting line -50,00: 5% of group A only (5% of all is 100,00). A Korting uses the whole Document: raised.
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600 'A'), (New-Line82x 'Dak' 100000 600 'B'), (New-Line82x 'Korting 5%' -5000 600)) @((New-Total82x 'A' 100000 1 'A'), (New-Total82x 'B' 100000 1 'B'), (New-Total82x 'Korting 5%' -5000), (New-Total82x 'Excl. btw' 195000), (New-Total82x 'Btw 6%' 11700))
Test-That 'TASK-82 fix 1 EXP-18 a Korting that is its rate of one group only is raised: a Korting is held against the whole Document' ($r.code -ne 0 -and $r.out -match "'Korting 5%': gedrukt -5000,") (Show $r)
# P5: Btw 6% 60,00 printed on page 1 and again on page 2; Btw totaal 120,00 on page 2. Only the page's own Btw totals, each once: raised.
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600)) @((New-Total82x 'Btw 6%' 6000 1), (New-Total82x 'Btw 6%' 6000 2), (New-Total82x 'Btw totaal' 12000 2), (New-Total82x 'Totaal' 106000 2))
Test-That 'TASK-82 fix 2 EXP-18 a Btw totaal that counts a repeated Btw 6% twice is raised' ($r.code -ne 0 -and $r.out -match "'Btw totaal': gedrukt 12000,") (Show $r)
# The Btw totaal rule on its own: lines 1.000,00 at 6% and 200,00 at 21% (btw 102,00), printed Btw 6% 60,00 and Btw 21% 43,00 (1,00 too
# high, raised). Btw totaal 103,00 is the sum of the printed Btw totals: no second gap. Btw totaal 105,00 is no sum of them: raised.
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600), (New-Line82x 'Werf' 20000 2100)) @((New-Total82x 'Btw 6%' 6000), (New-Total82x 'Btw 21%' 4300), (New-Total82x 'Btw totaal' 10300))
Test-That 'TASK-82 fix 2 EXP-18 a Btw totaal that the lines do not explain but the printed Btw totals of its page do: only the wrong Btw 21% is raised' ($r.code -ne 0 -and $r.out -match "'Btw 21%': gedrukt 4300," -and $r.out -notmatch "'Btw totaal'") (Show $r)
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600), (New-Line82x 'Werf' 20000 2100)) @((New-Total82x 'Btw 6%' 6000), (New-Total82x 'Btw 21%' 4200), (New-Total82x 'Btw totaal' 10500))
Test-That 'TASK-82 fix 2 EXP-18 a Btw totaal that neither the lines nor the printed Btw totals explain is raised' ($r.code -ne 0 -and $r.out -match "'Btw totaal': gedrukt 10500, regels 10200, verschil 300") (Show $r)
# P7: one line 1.000,00 at 6% with 5% korting; 'Excl. btw na 5% korting' 950,00. The 5% is a korting, not a btw rate: it adds up.
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600 '' 500)) @((New-Total82x 'Excl. btw na 5% korting' 95000))
Test-That 'TASK-82 fix 4 LZR-03 a label whose rate is a korting (Excl. btw na 5% korting) is no btw column: it adds up as on main' ($r.code -eq 0 -and $r.out -notmatch 'telt niet op') (Show $r)
# P8: 1.000,00 at 6% and 500,00 read with no rate; 'Excl. btw 6%' 1.500,00. A line with no rate may be at this rate: it adds up.
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600), (New-Line82x 'Dak' 50000 $null)) @((New-Total82x 'Excl. btw 6%' 150000))
Test-That 'TASK-82 fix 4 LZR-03 a line with no rate next to a rated line counts in a btw column: it adds up as on main' ($r.code -eq 0 -and $r.out -notmatch 'telt niet op') (Show $r)
# P12: Korting 5% of 1.000,00 is 50,00: printed 50,02 adds up (2 cents, reported); 50,03 is raised.
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600)) @((New-Total82x 'Korting 5%' 5002))
$r2 = Save-Probe82 @((New-Line82x 'Gevel' 100000 600)) @((New-Total82x 'Korting 5%' 5003))
Test-That 'TASK-82 fix 5 LZR-03 EXP-18 a Korting 2 cents off its rule adds up and the difference is reported; 3 cents off is raised' (
    $r.code -eq 0 -and $r.out -match "Afrondingsverschil[^`n]*'Korting 5%': gedrukt 5002, regels 5000, verschil 2\b" -and $r2.code -ne 0 -and $r2.out -match "'Korting 5%': gedrukt 5003, regels 5000, verschil 3\b") "$(Show $r) $(Show $r2)"
# P10 (fix round 2): lines 1.000,00 and a Korting line -47,62; Korting 5% 47,62, Excl. btw 952,38, Btw 6% 57,14. 47,62 is 5% of 952,38,
# the amount with the Korting already off: no base. 5% of 1.000,00 is 50,00, so the Korting is raised (2,38 too little discount).
$r = Save-Probe82 @((New-Line82x 'Gevel' 100000 600), (New-Line82x 'Korting 5%' -4762 600)) @((New-Total82x 'Korting 5%' 4762), (New-Total82x 'Excl. btw' 95238), (New-Total82x 'Btw 6%' 5714))
Test-That 'TASK-82 fix round 2 EXP-18 a Korting that is its rate of the amount with that Korting already off is raised: 47,62 where 50,00 is due' (
    $r.code -ne 0 -and $r.out -match "'Korting 5%': gedrukt 4762, regels 5000, verschil -238\b") (Show $r)

# ---- TASK-80 (EXP-10, EXP-18): the script's Vermoeden of a group gap that the Expert proves becomes Zeker in place. t67-r3 stored
# a new Zeker on the same Document, page and amount and closed the script row "Vervangen door zekere Fout N" (10 pairs).
# Document Q: the group Ramen has lines 100,00 + 50,00 = 150,00, its printed total says 200,00 (50,00 more).
$p80 = 'TS80-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Bewezen', '-Code', $p80))
$fpQ = 'c8' * 32; New-Doc $fpQ $p80 'Offertes\ramen.pdf'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpQ",
  "posten": [ { "pagina": 1, "nummer": "1", "tekst": "Raam", "prijs_cent": 10000, "btw_bp": 600, "postgroep": "Ramen" },
    { "pagina": 1, "nummer": "2", "tekst": "Dorpel", "prijs_cent": 5000, "btw_bp": 600, "postgroep": "Ramen" } ],
  "totalen": [ { "pagina": 1, "label": "TOTAAL RAMEN", "postgroep": "Ramen", "gedrukt_cent": 20000 } ] }
"@ @('-TeltNietOp'))
[void](Invoke-Werkmap 'excel' @('-Project', $p80, '-Bestand', (Join-Path $w 'Rapport80.xlsx')))
$g80 = @(Get-Fouten $p80 | Where-Object { $_.wat_er_staat -match '^Groepstotaal klopt niet met zijn regels' })
Test-That 'TASK-80 setup: the script stores the group gap of 50,00 as a Vermoeden' ($g80.Count -eq 1 -and $g80[0].zekerheid -eq 'vermoeden' -and $g80[0].bedrag_cent -eq 5000) ($g80 | ConvertTo-Json -Compress)
$id80 = [string]$g80[0].id
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpQ, '-Pagina', '1', '-WatErStaat', 'TOTAAL RAMEN 200,00 telt de Dorpel 50,00 twee keer', '-Juist', '150,00', '-Bedrag', '5000', '-Waarom', 'de regels samen 150,00')
Test-That 'TASK-80 AC3 a new Zeker on the Document, page and amount of the script Vermoeden is refused and points to bevestig with its Fout' ($r.code -eq 1 -and
    $r.out.Contains("bevestig -Fout '$id80' -Waarom") -and @(Get-Fouten $p80).Count -eq 1) (Show $r)
$r = Invoke-Werkmap 'bevestig' @('-Fout', $id80, '-Waarom', 'TOTAAL RAMEN telt de Dorpel 50,00 twee keer; de regels samen 150,00', '-Vingerafdruk', $fpQ, '-Pagina', '1', '-Juist', 'TOTAAL RAMEN 150,00')
$f80 = @(Get-Fouten $p80)
Test-That 'TASK-80 AC1 bevestig -Waarom makes the script Vermoeden Zeker in place: one row, its text, the reason with the source, no question' ($r.code -eq 0 -and $f80.Count -eq 1 -and
    [string]$f80[0].id -eq $id80 -and $f80[0].zekerheid -eq 'zeker' -and $f80[0].wat_er_staat -match '^Groepstotaal klopt niet met zijn regels' -and $null -eq $f80[0].vraag -and
    $f80[0].waarom -ceq 'TOTAAL RAMEN telt de Dorpel 50,00 twee keer; de regels samen 150,00 (bron: ramen.pdf, pagina 1)' -and $f80[0].juiste_waarde -eq 'TOTAAL RAMEN 150,00') "$(Show $r) $($f80 | ConvertTo-Json -Compress)"
$r = Invoke-Werkmap 'excel' @('-Project', $p80, '-Bestand', (Join-Path $w 'Rapport80.xlsx'))
$f80 = @(Get-Fouten $p80)
Test-That 'TASK-80 AC1 the next run of the script keeps the one row Zeker, open, with the reason and value of the Expert' ($r.code -eq 0 -and $f80.Count -eq 1 -and $f80[0].zekerheid -eq 'zeker' -and
    $null -eq $f80[0].afhandeling -and $null -eq $f80[0].vraag -and $f80[0].waarom -match '^TOTAAL RAMEN telt de Dorpel' -and $f80[0].juiste_waarde -eq 'TOTAAL RAMEN 150,00' -and $f80[0].bedrag_cent -eq 5000) "$(Show $r) $($f80 | ConvertTo-Json -Compress)"
# A proved (Zeker) script row is never closed behind a later Vermoeden of the Expert about the same total (TASK-48 cover).
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpQ, '-Pagina', '1', '-WatErStaat', 'Totaal ramen telt mogelijk iets dubbel', '-Bedrag', '5000', '-Waarom', 'nog na te gaan', '-Zekerheid', 'vermoeden', '-Tekst', 'Telt het totaal iets dubbel?')
[void](Invoke-Werkmap 'excel' @('-Project', $p80, '-Bestand', (Join-Path $w 'Rapport80.xlsx')))
$g80 = @(Get-Fouten $p80 | Where-Object { [string]$_.id -eq $id80 })
Test-That 'TASK-80 AC1 the Zeker script row stays open when the Expert later stores a Vermoeden about the same total' ($r.code -eq 0 -and $g80[0].zekerheid -eq 'zeker' -and $null -eq $g80[0].afhandeling) "$(Show $r) $($g80 | ConvertTo-Json -Compress)"
# Fix 2: the proof (reason) stays, the amount is never changed in silence. A re-read makes the gap 20,00 (Dorpel 80,00): the Zeker
# keeps its 50,00 and reason, and the new amount is a new Vermoeden with its question next to it. A re-read to no gap closes that one.
function Save-Ramen80([int]$dorpel) {
    [void](Save-Lezing @"
{ "vingerafdruk": "$fpQ",
  "posten": [ { "pagina": 1, "nummer": "1", "tekst": "Raam", "prijs_cent": 10000, "btw_bp": 600, "postgroep": "Ramen" },
    { "pagina": 1, "nummer": "2", "tekst": "Dorpel", "prijs_cent": $dorpel, "btw_bp": 600, "postgroep": "Ramen" } ],
  "totalen": [ { "pagina": 1, "label": "TOTAAL RAMEN", "postgroep": "Ramen", "gedrukt_cent": 20000 } ] }
"@ @('-TeltNietOp'))
    [void](Invoke-Werkmap 'excel' @('-Project', $p80, '-Bestand', (Join-Path $w 'Rapport80.xlsx')))
    return @(Get-Fouten $p80 | Where-Object { $_.wat_er_staat -match '^Groepstotaal klopt niet met zijn regels' })
}
$g = Save-Ramen80 8000
$z = @($g | Where-Object { [string]$_.id -eq $id80 }); $nv = @($g | Where-Object { [string]$_.id -ne $id80 })
Test-That 'TASK-80 fix 2 a re-read to a 20,00 gap keeps the Zeker at 50,00 with its reason, and stores 20,00 as a new open Vermoeden with its question' (
    $z[0].zekerheid -eq 'zeker' -and $z[0].bedrag_cent -eq 5000 -and $z[0].waarom -match '^TOTAAL RAMEN telt de Dorpel' -and $null -eq $z[0].afhandeling -and
    $nv.Count -eq 1 -and $nv[0].zekerheid -eq 'vermoeden' -and $nv[0].bedrag_cent -eq 2000 -and $nv[0].vraag -match '20,00' -and $null -eq $nv[0].afhandeling -and $nv[0].wat_er_staat -match "nieuw na Fout $id80") ($g | ConvertTo-Json -Compress)
$g = Save-Ramen80 8000
Test-That 'TASK-80 fix 2 the next run with the same 20,00 gap keeps the two rows as they are (no third row)' ($g.Count -eq 2 -and @($g | Where-Object { $_.afhandeling }).Count -eq 0) ($g | ConvertTo-Json -Compress)
$g = Save-Ramen80 10000
$z = @($g | Where-Object { [string]$_.id -eq $id80 }); $nv = @($g | Where-Object { [string]$_.id -ne $id80 })
Test-That 'TASK-80 fix 2 a re-read to no gap closes the new Vermoeden by script; the Zeker of the Expert stays as he proved it (50,00, open)' (
    $nv.Count -eq 1 -and $nv[0].afhandeling -match '^gesloten door het script' -and $z[0].zekerheid -eq 'zeker' -and $z[0].bedrag_cent -eq 5000 -and $null -eq $z[0].afhandeling) ($g | ConvertTo-Json -Compress)
# Fix 5: the TASK-48 link stays for an Expert Fout stored later as a Vermoeden (with the same amount).
$fpY5 = 'e3' * 32; New-Doc $fpY5 $p48
[void](Save-Lezing (New-Gap48 $fpY5 20000) @('-TeltNietOp'))
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpY5, '-Pagina', '1', '-WatErStaat', 'Totaal vloeren laat mogelijk 50,00 weg', '-Bedrag', '5000', '-Waarom', 'na te gaan', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het totaal?')
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
Test-That 'TASK-80 fix 5 TASK-48 a script row is still linked when the Expert stores the same finding later as a Vermoeden' ($r.code -eq 0 -and
    @(Get-ScriptRow $fpY5)[0].afhandeling -match "^gesloten door het script: dezelfde bevinding als Fout $([regex]::Match($r.out, 'Fout (\d+)').Groups[1].Value) ") "$(Show $r) $((Get-DocFouten $fpY5) | ConvertTo-Json -Compress)"
# Without an amount there is no same place to check: the Zeker is stored (the TASK-48 link needs an amount, as before).
$fpY6 = 'ab' * 32; New-Doc $fpY6 $p48
[void](Save-Lezing (New-Gap48 $fpY6 20000) @('-TeltNietOp'))
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpY6, '-Pagina', '1', '-WatErStaat', 'Totaal vloeren laat een regel weg', '-Waarom', 'het groepstotaal telt te veel')
[void](Invoke-Werkmap 'excel' @('-Project', $p48, '-Bestand', $xl48))
Test-That 'TASK-80 fix 5 a Zeker without an amount on the page of a script row is stored, not refused; the script row stays open (TASK-48 links only on an amount)' (
    $r.code -eq 0 -and @(Get-DocFouten $fpY6).Count -eq 2 -and -not @(Get-ScriptRow $fpY6)[0].afhandeling) "$(Show $r) $((Get-DocFouten $fpY6) | ConvertTo-Json -Compress)"

# ---- TASK-96 (EXP-18, LZR-03): a subgroup total inside a group total is not counted again in the end total
# Sanitair (postgroep 1, printed 180,00) holds its sections 1.1, 1.2 and 1.4; the lines of 1.4 sit under their own postgroep (Pomp 20,00 and
# Div 10,00) and are inside the 180,00. Verwarming (postgroep 2) 200,00. The end total is 180,00 + 200,00 = 380,00, not 410,00.
# The group of the lines of postgroep 1 is another matter (150,00 against 180,00): only the end total is asserted here.
function New-Sub96([string]$fp, [int]$excl, [string]$section = '1.4', [int]$pomp = 2000, [int]$san = 18000) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Afvoer`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"1`" },
      { `"pagina`": 1, `"nummer`": `"1.2`", `"tekst`": `"Toevoer`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"postgroep`": `"1`" },
      { `"pagina`": 1, `"nummer`": `"$section`", `"tekst`": `"Pomp A`", `"prijs_cent`": $pomp, `"btw_bp`": 600, `"postgroep`": `"Pomp`" },
      { `"pagina`": 1, `"nummer`": `"$section`", `"tekst`": `"Div A`", `"prijs_cent`": 1000, `"btw_bp`": 600, `"postgroep`": `"Div`" },
      { `"pagina`": 2, `"nummer`": `"2.1`", `"tekst`": `"Ketel`", `"prijs_cent`": 20000, `"btw_bp`": 600, `"postgroep`": `"2`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"Pomp`", `"postgroep`": `"Pomp`", `"gedrukt_cent`": $pomp }, { `"pagina`": 1, `"label`": `"Div`", `"postgroep`": `"Div`", `"gedrukt_cent`": 1000 },
      { `"pagina`": 1, `"label`": `"TOTAAL SANITAIR`", `"postgroep`": `"1`", `"gedrukt_cent`": $san }, { `"pagina`": 2, `"label`": `"TOTAAL VERWARMING`", `"postgroep`": `"2`", `"gedrukt_cent`": 20000 },
      { `"pagina`": 2, `"label`": `"Excl. btw`", `"gedrukt_cent`": $excl } ] }"
}
function Get-EindOut96([string]$fp, [int]$excl, [string]$section = '1.4', [int]$pomp = 2000, [int]$san = 18000) {
    $pc = "TS96-$($script:n96)"; $script:n96++
    [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', "Onderdeel $($script:n96 - 1)", '-Code', $pc))
    New-Doc $fp $pc
    [void](Save-Lezing (New-Sub96 $fp $excl $section $pomp $san) @('-TeltNietOp'))
    return (Invoke-Werkmap 'controle' @('-Project', $pc))
}
$n96 = 1
$r = Get-EindOut96 ('d961' * 16) 38000
Test-That 'TASK-96 AC2 the subgroup totals 20,00 + 10,00 inside TOTAAL SANITAIR are not added again: the end total 380,00 raises nothing' ($r.out -notmatch 'eindtotaal klopt niet') (Show $r)
$r = Get-EindOut96 ('d962' * 16) 41000
Test-That 'TASK-96 AC2 the plain sum of all printed group totals (410,00) still explains the end total as before' ($r.out -notmatch 'eindtotaal klopt niet') (Show $r)
$r = Get-EindOut96 ('d963' * 16) 39000
Test-That 'TASK-96 AC2 an end total that neither sum explains (390,00) is still a gap' ($r.out -match "eindtotaal klopt niet met de groepstotalen: pagina 2, 'Excl\. btw': gedrukt 39000") (Show $r)
$r = Get-EindOut96 ('d964' * 16) 38000 '9.1'
Test-That 'TASK-96 AC2 a subgroup whose lines are numbered in no printed group (9.1) is not taken as inside one: the gap of 30,00 stays' ($r.out -match 'eindtotaal klopt niet met de groepstotalen' -and $r.out -match 'verschil -3000') (Show $r)
$r = Get-EindOut96 ('d965' * 16) 38000 '1.4' 20000
Test-That 'TASK-96 AC2 a subgroup total (200,00) that is more than the group total it is said to be inside (180,00) is not dropped: the gap stays' ($r.out -match 'eindtotaal klopt niet met de groepstotalen') (Show $r)

$r = Get-EindOut96 ('d966' * 16) 35000 '1.4' 2000 15000
Test-That 'TASK-96 round 1 the group total that equals its own lines (150,00 = 100,00 + 50,00) holds no subgroup: 20,00 + 10,00 are missing from the end total 350,00, and that gap is raised, with the sum without the subgroups shown too' (
    $r.out -match 'eindtotaal klopt niet met de groepstotalen' -and $r.out -match 'verschil -3000' -and $r.out -match 'zonder de groepstotalen binnen een ander groepstotaal \(Pomp; Div\) samen 35000') (Show $r)
$r = Get-EindOut96 ('d967' * 16) 38000 '1.4' 2000 17000
Test-That 'TASK-96 round 1 subgroups of 30,00 together are more than the 20,00 that the group total (170,00) holds above its own lines (150,00): not dropped, the gap stays' ($r.out -match 'eindtotaal klopt niet met de groepstotalen') (Show $r)
# ---- TASK-97 (EXP-10, EXP-18): a price comparison gets no Offerte total checks; an Offerte and a chosen comparison still do
# The same lines in each Document: Parket 100,00 + Plint eik 50,00 = 150,00 in group Vloeren, printed group total 200,00 (a gap of 50,00) and a
# group Deuren (Deur 100,00, printed 100,00) and a printed end total Excl. btw of 999,00 against the group totals 200,00 + 100,00 (a gap of 699,00).
$n97 = 1
function New-Vergelijk97([string]$fp, [string]$pc, [string]$kopie) {
    [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', "Vergelijk $($script:n97)", '-Code', $pc)); $script:n97++
    New-Doc $fp $pc $kopie
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Parket`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plint eik`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"postgroep`": `"Vloeren`" },
      { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Deur`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Deuren`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"Verschil op volledig project`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": 20000 }, { `"pagina`": 1, `"label`": `"TOTAAL DEUREN`", `"postgroep`": `"Deuren`", `"gedrukt_cent`": 10000 }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 99900 } ] }" @('-TeltNietOp')
}
function Get-Script97([string]$pc) {
    [void](Invoke-Werkmap 'excel' @('-Project', $pc, '-Bestand', (Join-Path $w "Rapport-$pc.xlsx")))
    return @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -match '^(Groepstotaal|Eindtotaal) klopt niet' })
}
$fpPv = 'e971' * 16
[void](New-Vergelijk97 $fpPv 'TS97-PV' 'Offertes\2025-04-09 - Prijsvergelijk leveranciers.pdf')
$r = Invoke-Werkmap 'controle' @('-Project', 'TS97-PV')
Test-That 'TASK-97 AC2 a price comparison (Prijsvergelijk leveranciers) gets no group total check and no end total check: controle names none' ($r.code -eq 0 -and $r.out -notmatch 'klopt niet' -and $r.out -notmatch 'telt niet op') (Show $r)
$pv = @(Get-Script97 'TS97-PV')
Test-That 'TASK-97 AC2 excel stores no total Vermoeden for the price comparison' ($pv.Count -eq 0) ($pv | ConvertTo-Json -Compress)
$fpOf = 'e972' * 16
[void](New-Vergelijk97 $fpOf 'TS97-OF' 'Offertes\2025-04-09 - Offerte Vergelijk keuken.pdf')
$r = Invoke-Werkmap 'controle' @('-Project', 'TS97-OF')
$of = @(Get-Script97 'TS97-OF')
Test-That 'TASK-97 an Offerte whose name only contains the word Vergelijk keeps both total checks (group gap 50,00 and end gap 699,00)' (
    $r.out -match 'telt niet op' -and $r.out -match 'eindtotaal klopt niet' -and $of.Count -eq 2 -and @($of | Where-Object { $_.bedrag_cent -eq 5000 }).Count -eq 1 -and @($of | Where-Object { $_.bedrag_cent -eq 69900 }).Count -eq 1) "$(Show $r) $($of | ConvertTo-Json -Compress)"
# A price comparison that a Vordering charges is the chosen Offerte: its totals are checked as before.
$fpCh = 'e973' * 16; $fpCv = 'e974' * 16
[void](New-Vergelijk97 $fpCh 'TS97-CH' 'Offertes\2025-04-09 - Prijsvergelijk leveranciers.pdf')
New-Doc $fpCv 'TS97-CH' 'Vorderingen\vordering-1.pdf'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpCv`", `"vordering`": { `"project`": `"TS97-CH`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Parket lijn`", `"aandeel_bp`": 10000, `"bedrag_cent`": 10000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
$ids = (Invoke-Bulk "SELECT (SELECT id FROM vorderingsregels WHERE tekst = 'Parket lijn' AND vordering_id IN (SELECT id FROM vorderingen WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpCv'))) || '|' || (SELECT id FROM posten WHERE tekst = 'Parket' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpCh'));").Split('|')
$rk = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $ids[0], '-Post', $ids[1], '-Door', 'Claude')
$ch = @(Get-Script97 'TS97-CH')
Test-That 'TASK-97 a price comparison that a Vordering charges is the chosen Offerte: it keeps both total checks' ($rk.code -eq 0 -and $ch.Count -eq 2) "$(Show $rk) $($ch | ConvertTo-Json -Compress)"
# The same when the Vordering lines have no link but the names of the Posten of the comparison (charged by name, the rule of Add-NaamAanrekeningen:
# at least half of the Posten named, here Plint eik and Parket of three): not skipped.
$fpNh = 'e975' * 16; $fpNv = 'e976' * 16
[void](New-Vergelijk97 $fpNh 'TS97-NM' 'Offertes\2025-04-09 - Prijsvergelijk leveranciers.pdf')
New-Doc $fpNv 'TS97-NM' 'Vorderingen\vordering-1.pdf'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpNv`", `"vordering`": { `"project`": `"TS97-NM`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Plint eik`", `"aandeel_bp`": 10000, `"bedrag_cent`": 5000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Parket`", `"aandeel_bp`": 10000, `"bedrag_cent`": 10000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
$nm = @(Get-Script97 'TS97-NM')
Test-That 'TASK-97 a price comparison whose Post a Vordering line charges by name is not skipped either' ($nm.Count -eq 2) ($nm | ConvertTo-Json -Compress)
# A Vordering line linked to a Post of the comparison that itself continues a Post of an older Offerte (chain made in the database): the comparison is charged.
$fpKh = 'e977' * 16; $fpKo = 'e978' * 16; $fpKv = 'e979' * 16
[void](New-Vergelijk97 $fpKh 'TS97-KT' 'Offertes\2025-04-09 - Prijsvergelijk leveranciers.pdf')
New-Doc $fpKo 'TS97-KT' 'Offertes\2024-01-10 - Offerte Parket.pdf'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpKo`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Parket oud`", `"prijs_cent`": 10000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
New-Doc $fpKv 'TS97-KT' 'Vorderingen\vordering-1.pdf'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpKv`", `"vordering`": { `"project`": `"TS97-KT`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Parket lijn`", `"aandeel_bp`": 10000, `"bedrag_cent`": 10000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
$kid = (Invoke-Bulk "SELECT (SELECT id FROM vorderingsregels WHERE tekst = 'Parket lijn' AND vordering_id IN (SELECT id FROM vorderingen WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpKv'))) || '|' || (SELECT id FROM posten WHERE tekst = 'Parket' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpKh')) || '|' || (SELECT id FROM posten WHERE tekst = 'Parket oud');").Split('|')
$rk2 = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $kid[0], '-Post', $kid[1], '-Door', 'Claude')
[void](Invoke-Bulk "UPDATE posten SET post_id = $($kid[2]), gekoppeld_door = 'Claude' WHERE id = $($kid[1]);")
$kt = @(Get-Script97 'TS97-KT')
Test-That 'TASK-97 round 1 a Vordering line linked to a Post of the comparison, which itself continues an older Offerte Post, charges the comparison: its checks stay' ($rk2.code -eq 0 -and $kt.Count -eq 2) "$(Show $rk2) $($kt | ConvertTo-Json -Compress)"
# "Vergelijkbare offerte" is no price comparison (whole word only).
$fpVb = 'e97a' * 16
[void](New-Vergelijk97 $fpVb 'TS97-VB' 'Offertes\2025-04-09 - Vergelijkbare offerte.pdf')
$vb = @(Get-Script97 'TS97-VB')
Test-That 'TASK-97 round 1 a Document named Vergelijkbare offerte is no price comparison: it keeps both total checks' ($vb.Count -eq 2) ($vb | ConvertTo-Json -Compress)
# A price comparison keeps its reading problems: a group total with no lines under its postgroep is still a leesprobleem and still stored.
$fpRp = 'e97b' * 16
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Vergelijk RP', '-Code', 'TS97-RP'))
New-Doc $fpRp 'TS97-RP' 'Offertes\2025-04-09 - Prijsvergelijk leveranciers.pdf'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpRp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Parket`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"Anders`" } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"TOTAAL VLOEREN`", `"postgroep`": `"Vloeren`", `"gedrukt_cent`": 20000 }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 99900 } ] }" @('-TeltNietOp'))
$r = Invoke-Werkmap 'controle' @('-Project', 'TS97-RP')
$rp = @(Get-Script97 'TS97-RP')
Test-That 'TASK-97 round 1 a price comparison keeps its reading problem (group total with no lines under its postgroep) but gets no end total or plain total gap' (
    $r.out -match 'leesprobleem' -and $r.out -notmatch 'eindtotaal klopt niet' -and $r.out -notmatch 'telt niet op' -and $rp.Count -eq 1 -and $rp[0].wat_er_staat -match '^Groepstotaal') "$(Show $r) $($rp | ConvertTo-Json -Compress)"

# TASK-115 AC3 (LZR-01, LZR-03, EXP-18): a group total is held against the lines of its own postgroep only, matched on the
# whole name (case and outer spaces aside). A re-read in release run 31 Dec printed 'Vloeren - Gelijkvloers' (with a dash) but
# stored the group total as 'Vloeren Gelijkvloers' (no dash) and its lines under 'Vloeren' only. The two spellings are not the
# same postgroep: the lines count 0,00. Made-up amounts: two floor lines of 100,00 and 50,00, their group total 150,00.
$p115 = 'TS115-STR'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Streepje', '-Code', $p115))
function New-Dash115([string]$fp, [string]$linesGroup, [string]$totalGroup) {
    return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Tegels`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"postgroep`": `"$linesGroup`" },
      { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plint`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"postgroep`": `"$linesGroup`" } ],
      `"totalen`": [ { `"pagina`": 1, `"label`": `"Vloeren - Gelijkvloers`", `"postgroep`": `"$totalGroup`", `"gedrukt_cent`": 15000 }, { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 15000 } ] }"
}
$fpD1 = 'a115' * 16; New-Doc $fpD1 $p115
$r = Save-Lezing (New-Dash115 $fpD1 'Vloeren - Gelijkvloers' 'vloeren - gelijkvloers ')
Test-That 'TASK-115 AC3 control: the same postgroep in another case and with a trailing space matches its lines (150,00): stored, telt op' ($r.code -eq 0 -and $r.out -match 'telt op') (Show $r)
$fpD2 = 'b115' * 16; New-Doc $fpD2 $p115
$r = Save-Lezing (New-Dash115 $fpD2 'Vloeren - Gelijkvloers' 'Vloeren Gelijkvloers')
Test-That 'TASK-115 AC3 the group total check does NOT match the postgroep without the dash to its lines with the dash: refused, the lines count 0' (
    $r.code -eq 1 -and $r.out -match "Niet opgeslagen: telt niet op\. pagina 1, 'Vloeren - Gelijkvloers': gedrukt 15000, regels 0, verschil 15000") (Show $r)
$fpD3 = 'c115' * 16; New-Doc $fpD3 $p115
$r = Save-Lezing (New-Dash115 $fpD3 'Vloeren' 'Vloeren Gelijkvloers')
Test-That 'TASK-115 AC3 the run shape (lines under the head group Vloeren, total without the dash) is refused the same way: no spelling rule can match it' (
    $r.code -eq 1 -and $r.out -match "'Vloeren - Gelijkvloers': gedrukt 15000, regels 0, verschil 15000") (Show $r)
[void](Save-Lezing (New-Dash115 $fpD3 'Vloeren' 'Vloeren Gelijkvloers') @('-TeltNietOp'))
[void](Invoke-Werkmap 'excel' @('-Project', $p115, '-Bestand', (Join-Path $w 'Rapport115.xlsx')))
$g115 = @(Get-Fouten $p115 | Where-Object { $_.document -eq $fpD3 -and $_.wat_er_staat -match '^Groepstotaal klopt niet met zijn regels: Vloeren - Gelijkvloers 150,00' })
Test-That 'TASK-115 AC3 stored with the mark, excel raises one open Vermoeden of 150,00 that asks to read again (as in the run)' (
    $g115.Count -eq 1 -and $g115[0].zekerheid -eq 'vermoeden' -and $g115[0].bedrag_cent -eq 15000 -and -not $g115[0].afhandeling -and $g115[0].vraag -match 'Lees het Document eerst opnieuw') ($g115 | ConvertTo-Json -Compress)
if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
