# Tests TASK-58 (EXP-10, EXP-14, EXP-18): copies of one Vordering (7, 7.1, 7.2 share the whole number) raise ONE Vermoeden per
# fact, naming every copy; a copy with another amount keeps its own row; a Vordering number that has several current copies
# gets one question (which one counts), and the shared rule Get-VorderingKopieen says which copy counts. Every value is made
# up; no dossier data. Windows PowerShell 5.1 compatible; ASCII only.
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
Add-Type -Namespace TestKopie -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestKopie.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('kopie-test-' + [guid]::NewGuid().ToString('N'))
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
function Get-Fouten([string]$code) {
    $out = (Invoke-Werkmap 'fouten' @('-Project', $code)).out
    $spill = [regex]::Match($out, "volledige uitvoer staat in '([^']+)'")
    if ($spill.Success) { $out = [IO.File]::ReadAllText($spill.Groups[1].Value, [Text.Encoding]::UTF8) }
    return @(($out | ConvertFrom-Json) | ForEach-Object { $_ } | Where-Object { $_ -and $_.wat_er_staat -notlike 'Herlezing:*' })
}
function Invoke-Excel([string]$code) { return Invoke-Werkmap 'excel' @('-Project', $code, '-Bestand', (Join-Path $w 'Rapport.xlsx')) }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
$pc = 'TS58-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Kopieen', '-Code', $pc))
function New-Doc([string]$fp, [string]$kopie, [string]$datum = '') {
    $a = @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', $kopie); if ($datum) { $a += @('-Datum', $datum) }
    [void](Invoke-Werkmap 'document' $a)
}

# Offerte: Kimblokken 625,65 and Dakrand 3.000,00. Vordering 7, 7.1 and 7.2 (copies of one Vordering) and Vordering 8 charge:
#   Kimblokken 7.000,00 in all four: 6.374,35 above the Post -> ONE Vermoeden for 7, 7.1, 7.2 (amount 637435), one for 8.
#   Dakrand: 3.000,00 in 7 and 7.1 (right), 3.500,00 in 7.2 (500,00 above) -> the 7.2 line keeps its own row (amount 50000).
$fpO = 'a1' * 32; New-Doc $fpO 'Offertes\offerte-a.pdf' '2024-01-10'
$ro = Save-Lezing @"
{ "vingerafdruk": "$fpO",
  "posten": [
    { "pagina": 1, "nummer": "1", "tekst": "Kimblokken", "prijs_cent": 62565, "btw_bp": 600 },
    { "pagina": 1, "nummer": "2", "tekst": "Dakrand", "prijs_cent": 300000, "btw_bp": 600 } ] }
"@ @('-TeltNietOp')
$fps = @{}
$c = 0
foreach ($nr in @('7', '7.1', '7.2', '8')) {
    $c++
    $fp = ('b{0}' -f $c) * 32; $fps[$nr] = $fp
    New-Doc $fp "Vorderingen\vordering-$nr.pdf" '2026-03-01'
    $dak = if ($nr -eq '7.2') { 350000 } else { 300000 }
    $r = Save-Lezing @"
{ "vingerafdruk": "$fp", "vordering": { "project": "$pc", "nummer": "$nr", "datum": "2026-03-01", "regels": [
    { "pagina": 2, "tekst": "Kimblokken", "aandeel_bp": 10000, "bedrag_cent": 700000, "btw_bp": 600 },
    { "pagina": 2, "tekst": "Dakrand", "aandeel_bp": 10000, "bedrag_cent": $dak, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp')
    if ($r.code -ne 0) { "FAIL  setup Vordering ${nr}: $(Show $r)"; $fail++ }
}
Test-That 'setup: the Offerte is stored' ($ro.code -eq 0) (Show $ro)
$r = Invoke-Excel $pc
Test-That 'setup: excel runs' ($r.code -eq 0) (Show $r)
# TASK-63 (a): a copy path never names the database or one of its side files (Get-WorkProblem steering list)
foreach ($side in @('assistent.db', 'assistent.db-journal', 'assistent.db-wal', 'assistent.db-shm')) {
    $r = Invoke-Werkmap 'document' @('-Project', $pc, '-Vingerafdruk', ('ab' * 32), '-Kopie', $side)
    Test-That "TASK-63: a copy named $side is refused (Claude steers it)" ($r.code -eq 1 -and $r.out -match 'die Claude stuurt') (Show $r)
}

# ---- EXP-10 / EXP-14: one row per fact across the copies, naming every copy
$kim = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Kimblokken*' })
Test-That 'TASK-58 EXP-10: the Kimblokken charge of 7, 7.1, 7.2 and 8 is two rows: one for the copies, one for Vordering 8' ($kim.Count -eq 2) ($kim | ConvertTo-Json -Compress)
$copies = @($kim | Where-Object { $_.waarom -match 'Vordering 7\b' -or $_.waarom -match 'Ook in Vordering' })
$group = @($kim | Where-Object { $_.waarom -match 'Ook in Vordering' })
Test-That 'TASK-58 EXP-10: the one row of the copies keeps the amount 6.374,35 and names the other copies with their page' (
    $group.Count -eq 1 -and $group[0].bedrag_cent -eq 637435 -and $group[0].waarom -match 'Ook in Vordering 7\.1 \(pagina 2' -and $group[0].waarom -match 'Ook in Vordering 7\.2 \(pagina 2' -and
    $group[0].waarom -match 'vordering-7\.1\.pdf' -and $group[0].waarom -match 'vordering-7\.2\.pdf') ($group | ConvertTo-Json -Compress)
Test-That 'TASK-58 EXP-10: Vordering 8 is another Vordering: its own row, no copies named' (
    @($kim | Where-Object { $_.waarom -notmatch 'Ook in Vordering' }).Count -eq 1 -and @($kim | Where-Object { $_.waarom -notmatch 'Ook in Vordering' })[0].waarom -match 'Vordering 8') ($kim | ConvertTo-Json -Compress)

# ---- EXP-18: a copy with another amount keeps its own row
$dakRows = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Dakrand*' })
Test-That 'TASK-58 EXP-18: the Dakrand line of 7.2 (500,00 above the Post) keeps its own row; 7 and 7.1 charge the Post and raise nothing' (
    $dakRows.Count -eq 1 -and $dakRows[0].bedrag_cent -eq 50000 -and $dakRows[0].waarom -match 'Vordering 7\.2') ($dakRows | ConvertTo-Json -Compress)

# ---- run again: stable
$before = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag*' })
$r = Invoke-Excel $pc
$after = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag*' })
$g2 = @($after | Where-Object { $_.waarom -match 'Ook in Vordering' })
Test-That 'TASK-58 EXP-10: run again stores no second row and names each copy once' (
    $r.code -eq 0 -and $after.Count -eq $before.Count -and $g2.Count -eq 1 -and ([regex]::Matches($g2[0].waarom, 'Ook in Vordering 7\.1')).Count -eq 1) "$(Show $r) $($g2 | ConvertTo-Json -Compress)"

# ---- the Expert's own Fout (verb fout): same text and amount on a copy joins; another amount keeps its row
$a1 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fps['7'], '-Pagina', '2', '-WatErStaat', 'Korting ontbreekt 500,00', '-Waarom', 'Ruwbouw geeft korting', '-Bedrag', '50000', '-Zekerheid', 'vermoeden', '-Tekst', 'Geldt de korting?')
$a2 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fps['7.1'], '-Pagina', '2', '-WatErStaat', 'Korting ontbreekt 500,00', '-Waarom', 'Ruwbouw geeft korting', '-Bedrag', '50000', '-Zekerheid', 'vermoeden', '-Tekst', 'Geldt de korting?')
$a3 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fps['7.2'], '-Pagina', '2', '-WatErStaat', 'Korting ontbreekt 500,00', '-Waarom', 'Ruwbouw geeft korting', '-Bedrag', '60000', '-Zekerheid', 'vermoeden', '-Tekst', 'Geldt de korting?')
$a4 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fps['8'], '-Pagina', '2', '-WatErStaat', 'Korting ontbreekt 500,00', '-Waarom', 'Ruwbouw geeft korting', '-Bedrag', '50000', '-Zekerheid', 'vermoeden', '-Tekst', 'Geldt de korting?')
$kor = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -eq 'Korting ontbreekt 500,00' })
Test-That 'TASK-58 EXP-10: the Expert Fout on 7 and 7.1 (same page, text, amount) is one row naming 7.1; 7.2 with another amount and Vordering 8 keep their own' (
    $kor.Count -eq 3 -and @($kor | Where-Object { $_.waarom -match 'Ook in Vordering 7\.1 \(pagina 2' }).Count -eq 1 -and @($kor | Where-Object { $_.bedrag_cent -eq 60000 }).Count -eq 1 -and
    $a2.code -eq 0 -and $a2.out -match 'kopie') "$($kor | ConvertTo-Json -Compress) $(Show $a2)"

# ---- the shared rule: one question per Vordering number with several current copies
$vraag = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Kopieen van Vordering*' })
Test-That 'TASK-58 EXP-18: one question for Vordering 7 (copies 7, 7.1, 7.2), none for 8; the question names every copy and asks which one counts' (
    $vraag.Count -eq 1 -and $vraag[0].zekerheid -eq 'vermoeden' -and $vraag[0].wat_er_staat -match 'Vordering: 7 ' -and $vraag[0].vraag -match '7, 7\.1 en 7\.2' -and $vraag[0].vraag -match 'welke') ($vraag | ConvertTo-Json -Compress)
$r = Invoke-Excel $pc
Test-That 'TASK-58 EXP-18: run again keeps the one question' ($r.code -eq 0 -and @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Kopieen van Vordering*' }).Count -eq 1) (Show $r)
# The user answers by marking the older copies Vervangen (existing verb). 7 by 7.1, 7.1 by 7.2: 7.2 is the only current copy.
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fps['7'], '-Nieuw', $fps['7.1']))
$r1 = Invoke-Excel $pc
$open = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Kopieen van Vordering*' -and -not $_.afhandeling })
Test-That 'TASK-58 EXP-18: with 7.1 and 7.2 still current the question stays open' ($open.Count -eq 1) ($open | ConvertTo-Json -Compress)
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fps['7.1'], '-Nieuw', $fps['7.2']))
$r2 = Invoke-Excel $pc
$open = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Kopieen van Vordering*' -and -not $_.afhandeling })
Test-That 'TASK-58 EXP-18: once one copy is current the question is closed by the script (the row stays)' (
    $r2.code -eq 0 -and $open.Count -eq 0 -and @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Kopieen van Vordering*' }).Count -eq 1) (Show $r2)

# ---- fix round 1 (review): a fold never hides a finding. Project B has 7, 7.1 and 7.2, all current, each with the Kimblokken overcharge
# and a group total gap (group Vloeren: lines 100,00 + 50,00, printed 200,00: a gap of 50,00).
$pb = 'TS58-PRB'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Kopieen B', '-Code', $pb))
function New-DocB([string]$fp, [string]$kopie, [string]$datum = '') {
    $a = @('-Project', $pb, '-Vingerafdruk', $fp, '-Kopie', $kopie); if ($datum) { $a += @('-Datum', $datum) }
    [void](Invoke-Werkmap 'document' $a)
}
$fpOB = 'e1' * 32; New-DocB $fpOB 'Offertes\offerte-b.pdf' '2024-01-10'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpOB", "posten": [ { "pagina": 1, "nummer": "1", "tekst": "Kimblokken", "prijs_cent": 62565, "btw_bp": 600 } ] }
"@ @('-TeltNietOp'))
$fb = @{}
$c = 0
foreach ($nr in @('7', '7.1', '7.2')) {
    $c++
    $fp = ('f{0}' -f $c) * 32; $fb[$nr] = $fp
    New-DocB $fp "Vorderingen\b-vordering-$nr.pdf" '2026-03-01'
    $r = Save-Lezing @"
{ "vingerafdruk": "$fp", "vordering": { "project": "$pb", "nummer": "$nr", "datum": "2026-03-01", "regels": [
    { "pagina": 2, "tekst": "Kimblokken", "aandeel_bp": 10000, "bedrag_cent": 700000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "1", "tekst": "Parket", "bedrag_cent": 10000, "btw_bp": 600, "postgroep": "Vloeren" },
    { "pagina": 1, "nummer": "2", "tekst": "Plint eik", "bedrag_cent": 5000, "btw_bp": 600, "postgroep": "Vloeren" } ] },
  "totalen": [ { "pagina": 1, "label": "TOTAAL VLOEREN", "postgroep": "Vloeren", "gedrukt_cent": 20000 } ] }
"@ @('-TeltNietOp')
    if ($r.code -ne 0) { "FAIL  setup B Vordering ${nr}: $(Show $r)"; $fail++ }
}
$r = Invoke-Excel $pb
Test-That 'TASK-58 fix1 setup: excel runs on project B' ($r.code -eq 0) (Show $r)
$kimB = @(Get-Fouten $pb | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Kimblokken*' })
Test-That 'TASK-58 fix1 setup: the three copies fold into one open row, named on the first copy' ($kimB.Count -eq 1 -and $kimB[0].waarom -match 'Ook in Vordering 7\.1' -and $kimB[0].waarom -match 'Document f2f2f2f2f2f2') ($kimB | ConvertTo-Json -Compress)

# The total gap: never folded; every copy holds its own row (the gap check ties a Fout on the same Document).
$gapB = @(Get-Fouten $pb | Where-Object { $_.wat_er_staat -like 'Groepstotaal klopt niet*' })
Test-That 'TASK-58 fix1 EXP-19: a total gap is one row per copy (3), none folded' ($gapB.Count -eq 3 -and @($gapB | Where-Object { $_.waarom -match 'Ook in Vordering' }).Count -eq 0 -and @($gapB | Where-Object { $_.bedrag_cent -eq 5000 }).Count -eq 3) ($gapB | ConvertTo-Json -Compress)
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fb['7.1'])
Test-That 'TASK-58 fix1 EXP-19: the gap check of copy 7.1 finds its own row: nagekeken names no untied total gap' ($r.out -notmatch 'totaalgat|staat in geen Fout of Vermoeden|telt niet op') (Show $r)

# The Expert's Fout: a closed row does not take a copy, an open one on a Vervangen copy neither.
$fa = { param($nr, $text) Invoke-Werkmap 'fout' @('-Vingerafdruk', $fb[$nr], '-Pagina', '2', '-WatErStaat', $text, '-Waarom', 'reden', '-Bedrag', '12300', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt dit?') }
$q1 = & $fa '7.2' 'Korting Q 123,00'
$q1id = [regex]::Match($q1.out, 'Fout (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $q1id, '-Afhandeling', 'De gebruiker zegt: geen fout.', '-Door', 'gebruiker'))
$q2 = & $fa '7.1' 'Korting Q 123,00'
$qq = @(Get-Fouten $pb | Where-Object { $_.wat_er_staat -eq 'Korting Q 123,00' })
Test-That 'TASK-58 fix1 EXP-18: a closed row on a copy does not take the same Fout of another copy: it gets its own open row' (
    $qq.Count -eq 2 -and $q2.out -notmatch 'kopie' -and @($qq | Where-Object { -not $_.afhandeling }).Count -eq 1 -and $qq[1].document -eq $fb['7.1']) "$(Show $q2) $($qq | ConvertTo-Json -Compress)"
[void](& $fa '7.2' 'Korting V 123,00')

# The user closes the folded Kimblokken row, then marks 7 and 7.2 Vervangen: 7.1 counts. Its overcharge must be an open row again.
$kid = $kimB[0].id
[void](Invoke-Werkmap 'afhandeling' @('-Fout', "$kid", '-Afhandeling', 'De gebruiker zegt: 7.1 geldt, 7 en 7.2 tellen niet.', '-Door', 'gebruiker'))
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fb['7'], '-Nieuw', $fb['7.1']))
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fb['7.2'], '-Nieuw', $fb['7.1']))
$r = Invoke-Excel $pb
$kimB2 = @(Get-Fouten $pb | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Kimblokken*' -and -not $_.afhandeling })
Test-That 'TASK-58 fix1 EXP-18: after the user closed the folded row and 7 and 7.2 are Vervangen, the overcharge of 7.1 is an open row of 7.1' (
    $r.code -eq 0 -and $kimB2.Count -eq 1 -and $kimB2[0].document -eq $fb['7.1'] -and $kimB2[0].waarom -notmatch 'Ook in Vordering') "$(Show $r) $($kimB2 | ConvertTo-Json -Compress)"
$vb = & $fa '7.1' 'Korting V 123,00'
$vv = @(Get-Fouten $pb | Where-Object { $_.wat_er_staat -eq 'Korting V 123,00' })
Test-That 'TASK-58 fix1 EXP-18: the fout verb puts a fact on the counting copy 7.1 although the same Fout stands on the Vervangen 7.2' (
    $vv.Count -eq 2 -and $vb.out -notmatch 'kopie' -and @($vv | Where-Object { $_.document -eq $fb['7.1'] }).Count -eq 1) "$(Show $vb) $($vv | ConvertTo-Json -Compress)"
$qa = @(Get-Fouten $pb | Where-Object { $_.wat_er_staat -like 'Kopieen van Vordering*' })
Test-That 'TASK-58 fix1 EXP-18: the copy question is closed once one copy is left; bevestig on it is refused' (
    $qa.Count -eq 1 -and [bool]$qa[0].afhandeling -and (Invoke-Werkmap 'bevestig' @('-Fout', "$($qa[0].id)", '-Antwoord', 'ja')).code -ne 0) ($qa | ConvertTo-Json -Compress)

# A re-read of the counting copy: its own Herlezing row, never folded; the rows stay.
[void](Save-Lezing @"
{ "vingerafdruk": "$($fb['7.1'])", "vordering": { "project": "$pb", "nummer": "7.1", "datum": "2026-03-01", "regels": [
    { "pagina": 1, "nummer": "1", "tekst": "Parket", "bedrag_cent": 10000, "btw_bp": 600, "postgroep": "Vloeren" } ] },
  "totalen": [ { "pagina": 1, "label": "TOTAAL VLOEREN", "postgroep": "Vloeren", "gedrukt_cent": 10000 } ] }
"@ @('-TeltNietOp'))
$out = (Invoke-Werkmap 'fouten' @('-Project', $pb)).out
$spill = [regex]::Match($out, "volledige uitvoer staat in '([^']+)'"); if ($spill.Success) { $out = [IO.File]::ReadAllText($spill.Groups[1].Value, [Text.Encoding]::UTF8) }
$her = @(($out | ConvertFrom-Json) | ForEach-Object { $_ } | Where-Object { $_.wat_er_staat -like 'Herlezing:*' })
Test-That 'TASK-58 fix1: a re-read of copy 7.1 that drops lines raises its own Herlezing rows on 7.1, none folded' ($her.Count -ge 1 -and @($her | Where-Object { $_.document -ne $fb['7.1'] -or $_.waarom -match 'Ook in Vordering' }).Count -eq 0) ($her | ConvertTo-Json -Compress)

# ---- TASK-87 (EXP-10, EXP-18): when a copy is set Vervangen, its open Fouten move to the copy that counts (the -Nieuw copy).
# Project C: Vordering 7.1 and 7.2 are copies. The line 'Gyproc Verdieping 1' is 4.581,99 on both (page 2 on 7.2, page 3 on 7.1);
# '5% korting op alle werken' is -2.596,72 on 7.2 and -2.344,94 on 7.1 (another amount: not the same line).
$pk = 'TS87-PRC'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Kopieen C', '-Code', $pk))
$fc = @{}
foreach ($nr in @('7.1', '7.2')) {
    $fp = $(if ($nr -eq '7.1') { '91' } else { '92' }) * 32; $fc[$nr] = $fp
    [void](Invoke-Werkmap 'document' @('-Project', $pk, '-Vingerafdruk', $fp, '-Kopie', "Vorderingen\c-vordering-$nr.pdf", '-Datum', '2026-12-15'))
    $gp = if ($nr -eq '7.1') { 3 } else { 2 }
    $kc = if ($nr -eq '7.1') { -234494 } else { -259672 }
    $r = Save-Lezing @"
{ "vingerafdruk": "$fp", "vordering": { "project": "$pk", "nummer": "$nr", "datum": "2026-12-15", "regels": [
    { "pagina": $gp, "tekst": "Gyproc Verdieping 1", "aandeel_bp": 9000, "bedrag_cent": 458199, "btw_bp": 600 },
    { "pagina": 2, "tekst": "5% korting op alle werken", "aandeel_bp": 500, "bedrag_cent": $kc, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp')
    if ($r.code -ne 0) { "FAIL  setup C Vordering ${nr}: $(Show $r)"; $fail++ }
}
$g1 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fc['7.2'], '-Pagina', '2', '-WatErStaat', 'Gyproc Verdieping 1 90% van 5.091,10, inclusief stijlwand toilet (652,50)',
    '-Waarom', 'De stijlwand lijkt dubbel. Zelfde regels in vordering 7.1.', '-Bedrag', '58725', '-Zekerheid', 'vermoeden', '-Tekst', 'Is de stijlwand twee keer aangerekend?')
$g1id = [regex]::Match($g1.out, 'Fout (\d+)').Groups[1].Value
# Its line has another amount on 7.1: not the same line.
$g2 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fc['7.2'], '-Pagina', '2', '-WatErStaat', '5% korting op alle werken geldt ook op HVAC',
    '-Waarom', 'De offerte geeft geen korting op HVAC.', '-Bedrag', '118871', '-Zekerheid', 'vermoeden', '-Tekst', 'Was die korting afgesproken?')
$g2id = [regex]::Match($g2.out, 'Fout (\d+)').Groups[1].Value
# A Zeker Fout that names no line of 7.2.
$g3 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fc['7.2'], '-Pagina', '2', '-WatErStaat', 'Btw verlegd ontbreekt', '-Waarom', 'De klant is particulier.', '-Bedrag', '10000')
$g3id = [regex]::Match($g3.out, 'Fout (\d+)').Groups[1].Value
$r = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fc['7.2'], '-Nieuw', $fc['7.1'])
$fcAll = @(Get-Fouten $pk)
$moved = @($fcAll | Where-Object { $_.wat_er_staat -like 'Gyproc Verdieping 1 90%*' -and $_.document -eq $fc['7.1'] })
$oldRow = @($fcAll | Where-Object { "$($_.id)" -eq $g1id })
Test-That 'TASK-87 #1 EXP-10: vervangen moves the open Fout of 7.2 to 7.1 (the copy that counts), on the page of its line there (3), same amount, level and question' (
    $r.code -eq 0 -and $moved.Count -eq 1 -and -not $moved[0].afhandeling -and $moved[0].pagina -eq 3 -and $moved[0].bedrag_cent -eq 58725 -and
    $moved[0].zekerheid -eq 'vermoeden' -and $moved[0].vraag -eq 'Is de stijlwand twee keer aangerekend?') "$(Show $r) $($fcAll | ConvertTo-Json -Compress)"
Test-That 'TASK-87 #1 EXP-18: the 7.2 row is closed as "Vervangen door Fout N" naming the moved row (never deleted)' (
    $oldRow.Count -eq 1 -and $moved.Count -eq 1 -and $oldRow[0].afhandeling -match "^Vervangen door Fout $($moved[0].id)\b") ($oldRow | ConvertTo-Json -Compress)
Test-That 'TASK-87 extra: the vervangen message counts the questions (was empty: || binds before -) and the moved Fouten' (
    $r.out -match '0 Correctie\(s\) bevestigd; 0 vraag/vragen' -and $r.out -match '1 Fout\(en\) van deze kopie staan nu op de kopie die geldt; 2 Fout\(en\) blijven open') (Show $r)
$k2 = @($fcAll | Where-Object { "$($_.id)" -eq $g2id })
Test-That 'TASK-87 #2 EXP-18: a Fout whose line has another amount on 7.1 stays open on 7.2 as a Vermoeden; its question names both amounts and keeps the earlier question' (
    $k2.Count -eq 1 -and -not $k2[0].afhandeling -and $k2[0].document -eq $fc['7.2'] -and $k2[0].zekerheid -eq 'vermoeden' -and
    $k2[0].vraag -match '^Vordering 7\.2 is vervangen door Vordering 7\.1, die geldt\.' -and $k2[0].vraag -match '-2596,72 op Vordering 7\.2 en -2344,94 op Vordering 7\.1' -and
    $k2[0].vraag -match 'Eerdere vraag: Was die korting afgesproken\?$' -and
    @($fcAll | Where-Object { $_.wat_er_staat -like '5% korting*' }).Count -eq 1) ($fcAll | ConvertTo-Json -Compress)
$k3 = @($fcAll | Where-Object { "$($_.id)" -eq $g3id })
Test-That 'TASK-87 #2 EXP-18: a Zeker Fout that names no line stays open on 7.2, now a Vermoeden with the question (never dropped, never moved blind)' (
    $k3.Count -eq 1 -and -not $k3[0].afhandeling -and $k3[0].zekerheid -eq 'vermoeden' -and $k3[0].bedrag_cent -eq 10000 -and $k3[0].vraag -match 'geen regel of totaal die deze Fout noemt' -and
    @($fcAll | Where-Object { $_.wat_er_staat -eq 'Btw verlegd ontbreekt' }).Count -eq 1) ($k3 | ConvertTo-Json -Compress)
# The same answer given again changes nothing: no second row, no question twice.
$r = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fc['7.2'], '-Nieuw', $fc['7.1'])
$fcAgain = @(Get-Fouten $pk)
$k2b = @($fcAgain | Where-Object { "$($_.id)" -eq $g2id })
Test-That 'TASK-87 #1 #2: vervangen run again stores no second row and asks each question once' (
    $r.code -eq 0 -and $fcAgain.Count -eq $fcAll.Count -and $k2b[0].vraag -eq $k2[0].vraag) "$(Show $r) $($k2b | ConvertTo-Json -Compress)"

# ---- TASK-87 fix round 1: every branch of the move. Project D: Vordering 5.2 is replaced by 5.1 (copies); Vordering 6 is another one.
$pd = 'TS87-PRD'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Kopieen D', '-Code', $pd))
$fdd = @{ '5.1' = ('d1' * 32); '5.2' = ('d2' * 32); '6' = ('d3' * 32) }
$linesD = @{
    '5.1' = '{ "pagina": 2, "tekst": "Gyproc Verdieping 1", "bedrag_cent": 458199 }, { "pagina": 2, "tekst": "Stelpost", "bedrag_cent": 10000 },
    { "pagina": 2, "tekst": "Korting", "bedrag_cent": -5000 }, { "pagina": 2, "tekst": "5% korting op alle werken", "bedrag_cent": -20000 },
    { "pagina": 2, "tekst": "Raam dubbel glas", "bedrag_cent": 30000 }, { "pagina": 3, "tekst": "Dakgoot", "bedrag_cent": 40000 }'
    '5.2' = '{ "pagina": 2, "tekst": "Gyproc Verdieping 1", "bedrag_cent": 458199 }, { "pagina": 2, "tekst": "Plint eik", "bedrag_cent": 5000 },
    { "pagina": 2, "tekst": "Stelpost", "bedrag_cent": 10000 }, { "pagina": 2, "tekst": "Stelpost", "bedrag_cent": 20000 },
    { "pagina": 2, "tekst": "Korting", "bedrag_cent": -6000 }, { "pagina": 2, "tekst": "5% korting op alle werken", "bedrag_cent": -20000 },
    { "pagina": 2, "tekst": "Raam  dubbel glas", "bedrag_cent": 30000 }, { "pagina": 2, "tekst": "Dakgoot", "bedrag_cent": 40000 }'
    '6' = '{ "pagina": 2, "tekst": "Dakgoot", "bedrag_cent": 40000 }'
}
function Save-VorderingD([string]$nr, [string]$regels) {
    $r = Save-Lezing "{ `"vingerafdruk`": `"$($fdd[$nr])`", `"vordering`": { `"project`": `"$pd`", `"nummer`": `"$nr`", `"datum`": `"2026-12-15`", `"regels`": [ $regels ] } }" @('-TeltNietOp')
    if ($r.code -ne 0) { "FAIL  setup D Vordering ${nr}: $(Show $r)"; $script:fail++ }
}
foreach ($nr in @('5.1', '5.2', '6')) {
    [void](Invoke-Werkmap 'document' @('-Project', $pd, '-Vingerafdruk', $fdd[$nr], '-Kopie', "Vorderingen\d-vordering-$nr.pdf", '-Datum', '2026-12-15'))
    Save-VorderingD $nr $linesD[$nr]
}
function Add-FoutD([string]$nr, [string]$text, [string]$amount, [string]$page = '2', [string]$ask = 'Klopt dit?') {
    $a = @('-Vingerafdruk', $fdd[$nr], '-WatErStaat', $text, '-Waarom', "reden $text", '-Bedrag', $amount)
    if ($page) { $a += @('-Pagina', $page) }
    if ($ask) { $a += @('-Zekerheid', 'vermoeden', '-Tekst', $ask) }
    $r = Invoke-Werkmap 'fout' $a
    return [regex]::Match($r.out, 'Fout (\d+)').Groups[1].Value
}
$d1 = Add-FoutD '5.2' 'Plint eik 50,00 is meerwerk' '5000' '2' 'Is de plint meerwerk?'
[void](Invoke-Werkmap 'bevestig' @('-Fout', $d1, '-Antwoord', 'ja, meerwerk'))
$d2 = Add-FoutD '5.2' 'Plint eik zonder offerte' '5000' '2' 'Was de plint besteld?'
# Another amount than the open Vermoeden d2 on this page: TASK-80 refuses a Zeker with the same amount there.
$d10 = Add-FoutD '5.2' 'Plint eik dubbel aangerekend' '7000' '2' ''
$d3 = Add-FoutD '5.2' 'Stelpost 100,00 zonder Post' '10000'
$t4 = Add-FoutD '5.1' 'Dakgoot 400,00 dubbel' '40000' '3'
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $t4, '-Afhandeling', 'geen fout', '-Door', 'gebruiker'))
$d4 = Add-FoutD '5.2' 'Dakgoot 400,00 dubbel' '40000' '2'
[void](Add-FoutD '5.1' 'Gyproc Verdieping 1 te hoog' '100')
$d5 = Add-FoutD '5.2' 'Gyproc Verdieping 1 te hoog' '200'
$d6 = Add-FoutD '5.2' 'Dakgoot staat er twee keer' '40000' ''
$d7 = Add-FoutD '5.2' 'Korting ontbreekt; 5% korting op alle werken klopt' '1000'
$d8 = Add-FoutD '5.2' 'Raam dubbel glas te duur' '3000'
$d9 = Add-FoutD '6' 'Dakgoot van Vordering 6' '40000'
Test-That 'TASK-87 fix1 setup: every Fout of project D is stored' (@($d1, $d2, $d3, $d4, $d5, $d6, $d7, $d8, $d9, $d10, $t4 | Where-Object { -not $_ }).Count -eq 0) "$d1 $d2 $d3 $d4 $d5 $d6 $d7 $d8 $d9 $d10 $t4"
$rd = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fdd['5.2'], '-Nieuw', $fdd['5.1'])
$fd1 = @(Get-Fouten $pd)
function Get-FD([string]$id) { return @($fd1 | Where-Object { "$($_.id)" -eq $id })[0] }
$x = Get-FD $d1
Test-That 'TASK-87 fix1 #1 DB-09: an answered row that cannot move keeps its level, answer and question; its waarom names 5.1 and the difference' (
    $rd.code -eq 0 -and -not $x.afhandeling -and $x.zekerheid -eq 'zeker' -and $x.antwoord -eq 'ja, meerwerk' -and $x.vraag -eq 'Is de plint meerwerk?' -and
    $x.waarom -match "^reden Plint eik 50,00 is meerwerk Vordering 5\.2 is vervangen door Vordering 5\.1, die geldt: De regel 'Plint eik' \(50,00\) staat niet op Vordering 5\.1\.$") "$(Show $rd) $($x | ConvertTo-Json -Compress)"
$x = Get-FD $d2
Test-That 'TASK-87 fix1 #3 #5: line missing on 5.1: a question that sends a yes to -Door gebruiker and keeps the earlier question' (
    -not $x.afhandeling -and $x.vraag -match "'Plint eik' \(50,00\) staat niet op Vordering 5\.1\." -and $x.vraag -match "-Door 'gebruiker'" -and $x.vraag -notmatch "'Vervangen door Fout" -and
    $x.vraag -match 'Eerdere vraag: Was de plint besteld\?$') ($x | ConvertTo-Json -Compress)
$x = Get-FD $d3
Test-That 'TASK-87 fix1 #5: a line named twice on 5.2 asks' (-not $x.afhandeling -and $x.vraag -match "'Stelpost' staat meer dan eens op Vordering 5\.2") ($x | ConvertTo-Json -Compress)
$x = Get-FD $d4; $y = Get-FD $d5
Test-That 'TASK-87 fix1 #5: a closed twin or a twin with another amount on 5.1 asks; no row is added there' (
    -not $x.afhandeling -and $x.vraag -match 'al een Fout met deze tekst' -and -not $y.afhandeling -and $y.vraag -match 'al een Fout met deze tekst' -and
    @($fd1 | Where-Object { $_.wat_er_staat -eq 'Dakgoot 400,00 dubbel' }).Count -eq 2 -and @($fd1 | Where-Object { $_.wat_er_staat -eq 'Gyproc Verdieping 1 te hoog' }).Count -eq 2) (($x, $y) | ConvertTo-Json -Compress)
$x = Get-FD $d6; $m6 = @($fd1 | Where-Object { $_.wat_er_staat -eq 'Dakgoot staat er twee keer' -and $_.document -eq $fdd['5.1'] })
Test-That 'TASK-87 fix1 #5: a Fout with no page moves to the page of its line on 5.1 (3)' ($x.afhandeling -match '^Vervangen door Fout' -and $m6.Count -eq 1 -and $m6[0].pagina -eq 3) ($fd1 | ConvertTo-Json -Compress)
$x = Get-FD $d7
Test-That 'TASK-87 fix1 #4: a short name the text names on its own (Korting) is checked, not dropped for the longer one' (-not $x.afhandeling -and $x.vraag -match "'Korting' is -60,00 op Vordering 5\.2 en -50,00 op Vordering 5\.1") ($x | ConvertTo-Json -Compress)
$x = Get-FD $d8
Test-That 'TASK-87 fix1 #4: a name with two spaces matches the text with one' ($x.afhandeling -match '^Vervangen door Fout') ($x | ConvertTo-Json -Compress)
# Run 2: 5.1 read again, now with the Plint eik line: the rows that waited move, without the script's question or note.
Save-VorderingD '5.1' ($linesD['5.1'] + ', { "pagina": 2, "tekst": "Plint eik", "bedrag_cent": 5000 }')
$rd2 = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fdd['5.2'], '-Nieuw', $fdd['5.1'])
$fd2 = @(Get-Fouten $pd)
$on51 = { param($t) @($fd2 | Where-Object { $_.wat_er_staat -eq $t -and $_.document -eq $fdd['5.1'] }) }
$m2 = @(& $on51 'Plint eik zonder offerte'); $m1 = @(& $on51 'Plint eik 50,00 is meerwerk'); $m10 = @(& $on51 'Plint eik dubbel aangerekend')
Test-That 'TASK-87 fix1 #2: after a re-read the waiting Vermoeden moves with its own question back, no stale head' (
    $rd2.code -eq 0 -and $m2.Count -eq 1 -and $m2[0].vraag -eq 'Was de plint besteld?' -and $m2[0].zekerheid -eq 'vermoeden' -and $m2[0].waarom -notmatch 'is vervangen door') "$(Show $rd2) $($m2 | ConvertTo-Json -Compress)"
Test-That 'TASK-87 fix1 #1 #2: the answered row moves with its answer and level, without the note; the Zeker one the script asked about is Zeker again' (
    $m1.Count -eq 1 -and $m1[0].antwoord -eq 'ja, meerwerk' -and $m1[0].zekerheid -eq 'zeker' -and $m1[0].waarom -notmatch 'is vervangen door' -and
    $m10.Count -eq 1 -and $m10[0].zekerheid -eq 'zeker' -and -not $m10[0].vraag) ((@($m1) + @($m10)) | ConvertTo-Json -Compress)
$r6 = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fdd['6'], '-Nieuw', $fdd['5.1'])
$x = @(Get-Fouten $pd | Where-Object { "$($_.id)" -eq $d9 })[0]
Test-That 'TASK-87 fix1 #5: Vordering 6 replaced by 5.1 (another whole number) moves nothing and asks nothing' (
    $r6.code -eq 0 -and $r6.out -notmatch 'Fout\(en\)' -and -not $x.afhandeling -and $x.vraag -eq 'Klopt dit?' -and
    @(Get-Fouten $pd | Where-Object { $_.wat_er_staat -eq 'Dakgoot van Vordering 6' }).Count -eq 1) "$(Show $r6) $($x | ConvertTo-Json -Compress)"

# ---- TASK-110.11 (DB-02, DB-08, EXP-19): a new version that prints the same number as an earlier copy
# The paper of the file 'Vordering 7.1' prints 7, like the paper of 'Vordering 7'. The store may not refuse it and leave the
# Document empty, a refusal shows as not checked, and an older copy is never replaced by a Document without lines.
$pe = 'TS110-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Versie', '-Code', $pe))
function Save-VorderingE([string]$fp, [string]$kopie, [string]$bedrag) {
    [void](Invoke-Werkmap 'document' @('-Project', $pe, '-Vingerafdruk', $fp, '-Kopie', $kopie, '-Datum', '2026-03-01'))
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"vordering`": { `"project`": `"$pe`", `"nummer`": 7, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 10000, `"bedrag_cent`": $bedrag, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
}
function Get-DocE([string]$fp) { return @(((Invoke-Werkmap 'waarden' @('-Project', $pe)).out | ConvertFrom-Json).documenten | Where-Object { $_.vingerafdruk -eq $fp })[0] }
$fe7 = 'e7' * 32; $fe71 = 'e8' * 32; $fe9 = 'e9' * 32
$r7 = Save-VorderingE $fe7 'Vorderingen\2026-12-09 - Vordering 7.pdf' '50000'
$r71 = Save-VorderingE $fe71 'Vorderingen\2026-12-15 - Vordering 7.1.pdf' '60000'
$d71 = Get-DocE $fe71
Test-That 'TASK-110.11 AC1 DB-08: the version whose paper prints 7 again is stored, as 7.1 (its file name), with its line' (
    $r7.code -eq 0 -and $r71.code -eq 0 -and $d71.vordering.nummer -eq '7.1' -and @($d71.vordering.regels).Count -eq 1 -and $d71.leesstaat -ne 'niet gelezen' -and (Get-DocE $fe7).vordering.nummer -eq '7') "$(Show $r71) $($d71 | ConvertTo-Json -Depth 5 -Compress)"
# A copy whose file name gives no free number: the store still refuses, and the Document stays not read.
$rn = Save-VorderingE $fe9 'Vorderingen\Scan 9.pdf' '70000'
Test-That 'TASK-110.11 AC3 DB-02: a refused store leaves the Document not read, and the Excel answer says NIET VOLLEDIG NAGEKEKEN' (
    $rn.code -eq 1 -and $rn.out -match 'Vordering met dit nummer' -and (Get-DocE $fe9).leesstaat -eq 'niet gelezen' -and (Invoke-Excel $pe).out -match '^NIET VOLLEDIG NAGEKEKEN: [1-9]') (Show $rn)
# Fix round 1: only the sub-number of the same whole number is taken from the file name; another whole number is refused.
$fe8 = 'ea' * 32
$r8 = Save-VorderingE $fe8 'Vorderingen\2026-12-16 - Vordering 8.pdf' '80000'
Test-That 'TASK-110.11 fix1 #1: a copy named Vordering 8 whose paper prints 7 is refused, not stored as 8' (
    $r8.code -eq 1 -and $r8.out -match 'Vordering met dit nummer' -and $null -eq (Get-DocE $fe8).vordering) (Show $r8)
# Fix round 1 #2: the reading order does not matter (7.1 read before 7).
$pf = 'TS110-ORD'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Volgorde', '-Code', $pf))
$ff71 = 'c1' * 32; $ff7 = 'c2' * 32
foreach ($x in @(@($ff71, 'Vordering 7.1.pdf'), @($ff7, 'Vordering 7.pdf'))) { [void](Invoke-Werkmap 'document' @('-Project', $pf, '-Vingerafdruk', $x[0], '-Kopie', "Vorderingen\$($x[1])")) }
$lez = { param($fp) Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"vordering`": { `"project`": `"$pf`", `"nummer`": 7, `"regels`": [ { `"pagina`": 1, `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 10000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp') }
$ra = & $lez $ff71; $rb = & $lez $ff7
$wr = Invoke-Werkmap 'waarden' @('-Project', $pf)
$wf = @(($wr.out | ConvertFrom-Json).documenten)
Test-That 'TASK-110.11 fix1 #2: 7.1 read before 7 is stored as 7.1, and 7 as 7' (
    $ra.code -eq 0 -and $rb.code -eq 0 -and @($wf | Where-Object { $_.vingerafdruk -eq $ff71 })[0].vordering.nummer -eq '7.1' -and @($wf | Where-Object { $_.vingerafdruk -eq $ff7 })[0].vordering.nummer -eq '7') "$(Show $ra) $(Show $rb) $($wf | ConvertTo-Json -Depth 4 -Compress)"
# AC2: the unread Document is no reason to mark the older copy replaced.
$rv = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fe7, '-Nieuw', $fe9)
Test-That 'TASK-110.11 AC2 DB-05: a Vordering is never replaced by a Document without Vordering lines' (
    $rv.code -eq 1 -and $rv.out -match 'geen Vordering met regels' -and (Get-DocE $fe7).staat -eq 'actief') (Show $rv)
$rv = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fe7, '-Nieuw', $fe71)
Test-That 'TASK-110.11 AC2 DB-05: replacing by a copy that has its lines still works' ($rv.code -eq 0 -and (Get-DocE $fe7).staat -eq 'vervangen') (Show $rv)

Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
if ($fail -gt 0) { "$fail test(s) failed"; exit 1 }
"all tests passed"
exit 0
