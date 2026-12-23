# Tests the level of a Fout (EXP-16, TASK-31) in scripts\assistent.ps1 of the expertise plugin at seam S2: a Fout is
# Zeker (the Documents prove it) or a Vermoeden (likely, with one question for the user); the answer of the user turns
# a Vermoeden into Zeker (bevestig) or closes it with an Afhandeling; a Post never charged is stored as a Vermoeden
# with its amount (EXP-14); the Excel file shows the level and the question and counts the two apart (XLS-01); the
# Expert text carries the lessons without a fixed rule list. Every value here is made up; no dossier data.
# The tests of the older database (DB-11, layout 5) are in test-assistent.ps1.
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
# The long form of the temp folder: an 8.3 name (with ~) is no full path for the script, so it would refuse it.
Add-Type -Namespace TestFouten -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestFouten.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('fouten-test-' + [guid]::NewGuid().ToString('N'))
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
function Get-Json([hashtable]$r) { if ($r.code -ne 0) { return $null }; try { return $r.out | ConvertFrom-Json } catch { return $null } }
$n = 0
function Save-Lezing([string]$json) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' @('-Bestand', $path)
}
function Get-Fouten { return @((Get-Json (Invoke-Werkmap 'fouten' @('-Project', 'TS31-PRO'))) | Where-Object { $_ }) }
function Get-Fout([string]$id) { return @(Get-Fouten | Where-Object { [string]$_.id -eq $id })[0] }
function Get-FoutId([hashtable]$r) { return [regex]::Match($r.out, 'Fout (\d+)').Groups[1].Value }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', 'TS31-PRO'))
$fpO = 'a1' * 32; $fpV = 'b1' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS31-PRO', '-Vingerafdruk', $fpO, '-Kopie', 'Offertes\offerte-a.pdf', '-Datum', '2026-01-10'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS31-PRO', '-Vingerafdruk', $fpV, '-Kopie', 'Vorderingen\vordering-1.pdf', '-Datum', '2026-03-01'))

# ---- EXP-16: one Fout with a level; Zeker is the default
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '1', '-WatErStaat', 'totaal laat een regel weg', '-Juist', '8.000,00', '-Bedrag', '150000', '-Waarom', 'het totaal telt een regel niet mee')
$zeker = Get-FoutId $r
$f = Get-Fout $zeker
Test-That 'EXP-16 a Fout without a level is Zeker, with no question' ($r.code -eq 0 -and $f.zekerheid -eq 'zeker' -and $null -eq $f.vraag -and $null -eq $f.antwoord) (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '2', '-WatErStaat', 'btw 21% op de afvoer', '-Bedrag', '4750', '-Waarom', 'de Offerte rekent 6%', '-Zekerheid', 'vermoeden', '-Tekst', 'Geldt voor de afvoer 21% btw?')
$verm = Get-FoutId $r
$f = Get-Fout $verm
Test-That 'EXP-16 a Vermoeden is stored with its question and its amount' ($r.code -eq 0 -and $f.zekerheid -eq 'vermoeden' -and $f.vraag -eq 'Geldt voor de afvoer 21% btw?' -and $f.bedrag_cent -eq 4750 -and $null -eq $f.antwoord) (Show $r)
$before = @(Get-Fouten).Count
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '3', '-WatErStaat', 'x', '-Waarom', 'y', '-Zekerheid', 'vermoeden')
Test-That 'EXP-16 a Vermoeden without a question is refused, nothing stored' ($r.code -eq 1 -and $r.out -match 'vraag' -and @(Get-Fouten).Count -eq $before) (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '3', '-WatErStaat', 'x', '-Waarom', 'y', '-Tekst', 'een vraag')
Test-That 'EXP-16 a Zeker Fout with a question is refused, nothing stored' ($r.code -eq 1 -and @(Get-Fouten).Count -eq $before) (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '3', '-WatErStaat', 'x', '-Waarom', 'y', '-Zekerheid', 'misschien')
Test-That 'EXP-16 another level than zeker or vermoeden is refused, nothing stored' ($r.code -eq 1 -and $r.out -match 'zeker of vermoeden' -and @(Get-Fouten).Count -eq $before) (Show $r)

# The same Fout found again updates the old one; a re-read never lowers Zeker, a Zeker finding raises a Vermoeden.
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '2', '-WatErStaat', 'btw 21% op de afvoer', '-Bedrag', '4750', '-Waarom', 'de Offerte rekent 6%', '-Zekerheid', 'vermoeden', '-Tekst', 'Is 21% btw hier afgesproken?')
$f = Get-Fout $verm
Test-That 'EXP-16 the same Vermoeden found again updates it: one Fout, the question renewed' ($r.code -eq 0 -and (Get-FoutId $r) -eq $verm -and @(Get-Fouten).Count -eq $before -and $f.zekerheid -eq 'vermoeden' -and $f.vraag -eq 'Is 21% btw hier afgesproken?') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '1', '-WatErStaat', 'totaal laat een regel weg', '-Bedrag', '150000', '-Waarom', 'nog onzeker', '-Zekerheid', 'vermoeden', '-Tekst', 'Is de regel een optie?')
$f = Get-Fout $zeker
Test-That 'EXP-16 a re-read never lowers a Zeker Fout to a Vermoeden' ($r.code -eq 0 -and $f.zekerheid -eq 'zeker' -and $null -eq $f.vraag) (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '2', '-WatErStaat', 'btw 21% op de afvoer', '-Bedrag', '4750', '-Waarom', 'de Offerte rekent 6%')
Test-That 'EXP-16 a Zeker finding of the same Fout raises the Vermoeden to Zeker' ($r.code -eq 0 -and (Get-Fout $verm).zekerheid -eq 'zeker') (Show $r)

# ---- EXP-16: the answer of the user turns a Vermoeden into Zeker, or closes it with an Afhandeling
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '4', '-WatErStaat', 'meer aangerekend dan de Post', '-Bedrag', '31250', '-Waarom', 'meer dan de Post', '-Zekerheid', 'vermoeden', '-Tekst', 'Is er een meerhoeveelheid afgesproken?')
$a = Get-FoutId $r
$r = Invoke-Werkmap 'bevestig' @('-Fout', $a, '-Antwoord', 'Nee, niets afgesproken', '-Bedrag', '60000')
$f = Get-Fout $a
Test-That 'EXP-16 bevestig: the answer of the user turns a Vermoeden into Zeker, with his answer and amount kept' ($r.code -eq 0 -and $f.zekerheid -eq 'zeker' -and $f.antwoord -eq 'Nee, niets afgesproken' -and $f.bedrag_cent -eq 60000 -and $f.vraag -eq 'Is er een meerhoeveelheid afgesproken?') (Show $r)
$r = Invoke-Werkmap 'bevestig' @('-Fout', $a, '-Antwoord', 'nog een keer')
Test-That 'EXP-16 bevestig on a Fout that is already Zeker is refused' ($r.code -eq 1 -and $r.out -match 'al Zeker' -and (Get-Fout $a).antwoord -eq 'Nee, niets afgesproken') (Show $r)
$r = Invoke-Werkmap 'bevestig' @('-Fout', '9999', '-Antwoord', 'ja')
Test-That 'EXP-16 bevestig on a Fout that does not exist is refused' ($r.code -eq 1 -and $r.out -match 'geen Fout') (Show $r)
# DB-09: a re-read never removes the answer of the user: his value and amount stay when the same Fout is found again.
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '7', '-WatErStaat', 'meer aangerekend dan de Post (2)', '-Bedrag', '31250', '-Waarom', 'meer dan de Post', '-Zekerheid', 'vermoeden', '-Tekst', 'Is er een meerhoeveelheid afgesproken?')
$c = Get-FoutId $r
[void](Invoke-Werkmap 'bevestig' @('-Fout', $c, '-Antwoord', 'Ja, 10 m2 minder', '-Juist', '10 m2', '-Bedrag', '30000'))
$r1 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '7', '-WatErStaat', 'meer aangerekend dan de Post (2)', '-Bedrag', '31250', '-Waarom', 'meer dan de Post', '-Zekerheid', 'vermoeden', '-Tekst', 'Nog een keer?')
$r2 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '7', '-WatErStaat', 'meer aangerekend dan de Post (2)', '-Bedrag', '99999', '-Juist', 'iets anders', '-Waarom', 'meer dan de Post')
$f = Get-Fout $c
Test-That 'DB-09 EXP-16 fout found again keeps the value and amount the user gave with bevestig, and his answer' ($r1.code -eq 0 -and $r2.code -eq 0 -and $f.juiste_waarde -eq '10 m2' -and $f.bedrag_cent -eq 30000 -and $f.antwoord -eq 'Ja, 10 m2 minder' -and $f.zekerheid -eq 'zeker') "$(Show $r1) $($f | ConvertTo-Json -Compress)"
Test-That 'EXP-16 a Vermoeden that a Zeker finding raised has no open question left; an answered one keeps its question as history' ($null -eq (Get-Fout $verm).vraag -and (Get-Fout $c).vraag -eq 'Is er een meerhoeveelheid afgesproken?') ''
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '5', '-WatErStaat', 'korting twee keer', '-Bedrag', '8800', '-Waarom', 'de Offerte geeft de korting al', '-Zekerheid', 'vermoeden', '-Tekst', 'Zit de korting al in de Offerteprijs?')
$b = Get-FoutId $r
$r = Invoke-Werkmap 'bevestig' @('-Fout', $b, '-Antwoord', '   ')
Test-That 'EXP-16 bevestig without an answer is refused, the Vermoeden stays' ($r.code -eq 1 -and (Get-Fout $b).zekerheid -eq 'vermoeden') (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'geen Fout: de korting zit al in de Offerteprijs (antwoord van de gebruiker)')
$f = Get-Fout $b
Test-That 'EXP-16 afhandeling closes a Vermoeden: it keeps its level, question and the Afhandeling' ($r.code -eq 0 -and $f.zekerheid -eq 'vermoeden' -and $f.afhandeling -match 'geen Fout' -and $f.vraag -match 'korting') (Show $r)

# ---- EXP-14, EXP-16: nooitbewaar stores each Post that was never charged as a Vermoeden with its amount
$offerte = @"
{ "vingerafdruk": "$fpO",
  "posten": [
    { "pagina": 1, "nummer": "4.1", "tekst": "Dakrand", "prijs_cent": 135000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "4.2", "tekst": "Dakraam", "prijs_cent": 80000, "btw_bp": 600 },
    { "pagina": 2, "nummer": "4.3", "tekst": "Optie zonnepaneel", "prijs_cent": 90000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optie" } ] }
"@
$vordering = @"
{ "vingerafdruk": "$fpV", "vordering": { "project": "TS31-PRO", "nummer": 1, "datum": "2026-03-01", "regels": [
    { "pagina": 1, "nummer": "4.2", "tekst": "Dakraam", "aandeel_bp": 5000, "bedrag_cent": 40000, "btw_bp": 600 } ] } }
"@
$ro = Save-Lezing $offerte
$rv = Save-Lezing $vordering
Test-That 'setup: the signed Offerte and its Vordering are stored' (($ro.code + $rv.code) -eq 0) "$(Show $ro) $(Show $rv)"
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS31-PRO'))
function Get-Id([string]$fp, [string]$nummer) {
    $doc = @($wv.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0]
    $lines = if ($doc.vordering) { @($doc.vordering.regels) } else { @($doc.posten) }
    return [string]@($lines | Where-Object { $_.nummer -eq $nummer })[0].id
}
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpV '4.2'), '-Post', (Get-Id $fpO '4.2'), '-Door', 'Claude'))
$signed = (Get-Date).AddMonths(-13).ToString('yyyy-MM-dd')
$countBefore = @(Get-Fouten).Count
$r = Invoke-Werkmap 'nooitaangerekend' @('-Vingerafdruk', $fpO, '-Datum', $signed)
Test-That 'EXP-14 nooitaangerekend only lists: it stores no Fout' ($r.code -eq 0 -and @(Get-Fouten).Count -eq $countBefore) (Show $r)
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', $signed)
$list = @((Get-Json $r).posten | Where-Object { $_ })
$kroon = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' })
Test-That 'EXP-14 EXP-16 nooitbewaar stores the never-charged Post as a Vermoeden with its amount and a question, once' (
    $r.code -eq 0 -and $list.Count -eq 1 -and $list[0].nummer -eq '4.1' -and $kroon.Count -eq 1 -and $kroon[0].zekerheid -eq 'vermoeden' -and
    $kroon[0].bedrag_cent -eq 135000 -and $kroon[0].vraag -match 'Dakrand' -and $kroon[0].pagina -eq 1 -and $list[0].fout -eq $kroon[0].id) "$(Show $r) $($kroon | ConvertTo-Json -Compress)"
Test-That 'EXP-14 nooitbewaar leaves a charged Post and a Niet meegeteld Post out' (@(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakraam|zonnepaneel' }).Count -eq 0) ($list | ConvertTo-Json -Compress)
[void](Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', $signed))
Test-That 'EXP-14 nooitbewaar run again stores no second Fout' (@(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' }).Count -eq 1) ''
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $kroon[0].id, '-Afhandeling', 'Wordt nog aangerekend'))
[void](Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', $signed))
$kroon = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' })
Test-That 'EXP-14 DB-09 nooitbewaar run again keeps the Afhandeling of the user' ($kroon.Count -eq 1 -and $kroon[0].afhandeling -eq 'Wordt nog aangerekend') ($kroon | ConvertTo-Json -Compress)
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', (Get-Date).ToString('yyyy-MM-dd'))
Test-That 'EXP-14 nooitbewaar less than 12 months after the signature stores nothing and says from when' ($r.code -eq 0 -and (Get-Json $r).bericht -match 'Nog geen 12 maanden' -and @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' }).Count -eq 1) (Show $r)

# ---- XLS-01, EXP-16: the Excel file shows the level and the question; the report counts the two apart
$xlsx = Join-Path $w 'rapport.xlsx'
$r = Invoke-Werkmap 'excel' @('-Project', 'TS31-PRO', '-Bestand', $xlsx)
Test-That 'XLS-01 excel writes the report' ($r.code -eq 0 -and [IO.File]::Exists($xlsx)) (Show $r)
$cellsJson = Invoke-Ps $Lees @($xlsx, '-Json')
$cells = @{}
$cellList = $cellsJson.out | ConvertFrom-Json
foreach ($c in $cellList) { $cells["$($c.blad)!$($c.cel)"] = $c }
$byRow = @{}
foreach ($key in $cells.Keys) {
    if (-not $key.StartsWith('Fouten!')) { continue }
    $null = $cells[$key].cel -match '^([A-Z]+)([0-9]+)$'
    if (-not $byRow.ContainsKey([int]$Matches[2])) { $byRow[[int]$Matches[2]] = @{} }
    $byRow[[int]$Matches[2]][$Matches[1]] = $cells[$key].waarde
}
$header = @($byRow.Keys | Where-Object { $byRow[$_]['A'] -eq 'Nr' } | Sort-Object)[0]
$rows = @()
foreach ($row in @($byRow.Keys | Where-Object { $_ -gt $header } | Sort-Object)) {
    $named = @{}
    foreach ($col in $byRow[$header].Keys) { $named[$byRow[$header][$col]] = $byRow[$row][$col] }
    $rows += $named
}
$certainRow = @($rows | Where-Object { $_['Nr'] -eq $zeker })[0]
$suspectRow = @($rows | Where-Object { $_['Nr'] -eq $b })[0]
Test-That 'XLS-01 EXP-16 Fouten shows the level and the question of each Fout, and the answer of the user' (
    $certainRow['Zekerheid'] -eq 'Zeker' -and -not $certainRow['Vraag'] -and $suspectRow['Zekerheid'] -eq 'Vermoeden' -and $suspectRow['Vraag'] -eq 'Zit de korting al in de Offerteprijs?' -and
    (@($rows | Where-Object { $_['Nr'] -eq $a })[0])['Antwoord'] -eq 'Nee, niets afgesproken') ($rows | ConvertTo-Json -Compress)
$overzicht = @{}
foreach ($key in $cells.Keys) { if ($key.StartsWith('Overzicht!')) { $overzicht[$key.Substring(10)] = $cells[$key] } }
$zekerLine = @($overzicht.Keys | Where-Object { $_ -match '^A' -and $overzicht[$_].waarde -match '^Fouten Zeker: ' })[0]
$vermLine = @($overzicht.Keys | Where-Object { $_ -match '^A' -and $overzicht[$_].waarde -match '^Fouten Vermoeden: ' })[0]
# Zeker: the first Fout (1.500,00), the raised btw Fout (47,50), the confirmed one (600,00) + the answered one (300,00) = 2.447,50, 4 Fouten, none
# with an Afhandeling. Vermoeden: 2 Fouten, both closed with an Afhandeling: they stay in the count, their amounts (88,00 and
# 1.350,00) are not in the Vermoeden amount, so it is 0,00.
Test-That 'XLS-01 EXP-16 Overzicht counts Zeker and Vermoeden apart; a Vermoeden closed with an Afhandeling adds no amount' (
    $zekerLine -and $vermLine -and $overzicht[$zekerLine].waarde -eq 'Fouten Zeker: 4, waarvan 4 zonder Afhandeling (zie Fouten)' -and $overzicht["B$($zekerLine.Substring(1))"].waarde -eq '2447.50' -and
    $overzicht[$vermLine].waarde -match '^Fouten Vermoeden: 2, waarvan 0 open en 2 gesloten met Afhandeling' -and $overzicht["B$($vermLine.Substring(1))"].waarde -eq '0.00') "$($overzicht[$zekerLine].waarde) | $($overzicht[$vermLine].waarde)"
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '6', '-WatErStaat', 'open vraag aan de gebruiker', '-Bedrag', '5000', '-Waarom', 'weinig zeker', '-Zekerheid', 'vermoeden', '-Tekst', 'Hoort deze regel bij Post 4.2?'))
[void](Invoke-Werkmap 'excel' @('-Project', 'TS31-PRO', '-Bestand', $xlsx))
$cellList = (Invoke-Ps $Lees @($xlsx, '-Json')).out | ConvertFrom-Json
$vermCell = @($cellList | Where-Object { $_.blad -eq 'Overzicht' -and $_.waarde -match '^Fouten Vermoeden: ' })[0]
$vermAmount = @($cellList | Where-Object { $_.blad -eq 'Overzicht' -and $_.cel -eq ('B' + $vermCell.cel.Substring(1)) })[0]
$text = (Invoke-Ps $Lees @($xlsx, '-MaxTekens', '200000')).out
Test-That 'XLS-01 EXP-16 Overzicht lists the question of an open Vermoeden with its amount' ($vermCell.waarde -match '^Fouten Vermoeden: 3, waarvan 1 open en 2 gesloten' -and $vermAmount.waarde -eq '50.00' -and $text -match 'Hoort deze regel bij Post 4\.2\?') $text

# ---- EXP-14: a Post that is charged later closes its open never-charged Vermoeden at the next nooitbewaar run
$fpO2 = 'a2' * 32; $fpV2 = 'b2' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS31-PRO', '-Vingerafdruk', $fpO2, '-Kopie', 'Offertes\offerte-b.pdf', '-Datum', '2026-01-11'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS31-PRO', '-Vingerafdruk', $fpV2, '-Kopie', 'Vorderingen\vordering-2.pdf', '-Datum', '2026-04-01'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpO2`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Dakgoot`", `"prijs_cent`": 90000, `"btw_bp`": 600 } ] }")
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO2, '-Datum', $signed)
$goot = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakgoot' })
Test-That 'EXP-14 nooitbewaar stores an open Vermoeden for a Post never charged' ($r.code -eq 0 -and $goot.Count -eq 1 -and $goot[0].zekerheid -eq 'vermoeden' -and -not $goot[0].afhandeling -and -not $goot[0].antwoord) (Show $r)
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV2`", `"vordering`": { `"project`": `"TS31-PRO`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Dakgoot`", `"aandeel_bp`": 10000, `"bedrag_cent`": 90000, `"btw_bp`": 600 } ] } }")
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS31-PRO'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpV2 '7.1'), '-Post', (Get-Id $fpO2 '7.1'), '-Door', 'Claude'))
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO2, '-Datum', $signed)
$goot = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakgoot' })
$rand = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' })
Test-That 'EXP-14 nooitbewaar: a Post charged since closes its open Vermoeden with a reason; the row stays' ($r.code -eq 0 -and (Get-Json $r).gesloten -eq 1 -and $goot.Count -eq 1 -and $goot[0].afhandeling -match 'gesloten door het script') "$(Show $r) $($goot | ConvertTo-Json -Compress)"
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', $signed)
$rand = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' })
Test-That 'EXP-14 nooitbewaar never touches a Vermoeden the user already decided' ($rand.Count -eq 1 -and $rand[0].afhandeling -eq 'Wordt nog aangerekend') ($rand | ConvertTo-Json -Compress)

# ---- EXP-14 (TASK-35): the report (excel) stores the never-billed Posten itself; the Expert calls no verb for it.
# Made-up Project: Offerte A (24 months old) has a charged Post, a never-charged Post and a Niet meegeteld Post; Offerte B (24
# months old) is charged by no Vordering at all; Offerte C is 3 months old; Offerte D has a month as its date.
$p35 = 'TS35-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Dakwerken', '-Code', $p35))
$d24 = (Get-Date).AddMonths(-24).ToString('yyyy-MM-dd'); $d13 = (Get-Date).AddMonths(-13).ToString('yyyy-MM-dd'); $d3 = (Get-Date).AddMonths(-3).ToString('yyyy-MM-dd')
$fpA = 'c1' * 32; $fpB = 'c2' * 32; $fpC = 'c3' * 32; $fpD = 'c4' * 32; $fpVA = 'c5' * 32
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpA, '-Kopie', 'Offertes\offerte-dak.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpB, '-Kopie', 'Offertes\offerte-tuin.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpC, '-Kopie', 'Offertes\offerte-recent.pdf', '-Datum', $d3))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpD, '-Kopie', 'Offertes\offerte-maand.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpVA, '-Kopie', 'Vorderingen\vordering-dak.pdf', '-Datum', $d13))
function Get-Posten35([string]$fp, [string]$text) { return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"$text`", `"prijs_cent`": 70000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Dakgoot`", `"prijs_cent`": 135000, `"btw_bp`": 600 }, { `"pagina`": 2, `"nummer`": `"3`", `"tekst`": `"Optie zonnewering`", `"prijs_cent`": 90000, `"btw_bp`": 600, `"meegeteld`": false, `"waarom_niet`": `"optie`" } ] }" }
[void](Save-Lezing (Get-Posten35 $fpA 'Kelderdeur'))
[void](Save-Lezing (Get-Posten35 $fpB 'Tuinhuis'))
[void](Save-Lezing (Get-Posten35 $fpC 'Dakraam'))
[void](Save-Lezing (Get-Posten35 $fpD 'Veranda'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpVA`", `"vordering`": { `"project`": `"$p35`", `"nummer`": 1, `"datum`": `"$d13`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Dakgoot`", `"aandeel_bp`": 5000, `"bedrag_cent`": 67500, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"9`", `"tekst`": `"Dakgoot veranda`", `"aandeel_bp`": 5000, `"bedrag_cent`": 67500, `"btw_bp`": 600 } ] } }")
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $p35))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVA '2'), '-Post', (Get-Id $fpA '2'), '-Door', 'Claude'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVA '9'), '-Post', (Get-Id $fpD '2'), '-Door', 'Claude'))
function Get-Fouten35 { return @((Get-Json (Invoke-Werkmap 'fouten' @('-Project', $p35))) | Where-Object { $_ }) }
function Get-Nooit35 { return @(Get-Fouten35 | Where-Object { $_.wat_er_staat -match '^Nooit aangerekend' }) }
$sqlite = $env:ASSISTENT_SQLITE3
[void](& $sqlite (Join-Path $w 'assistent.db') "UPDATE documenten SET datum = '$((Get-Date).AddMonths(-24).ToString('yyyy-MM'))' WHERE vingerafdruk = '$fpD';")
$xlsx35 = Join-Path $w 'rapport35.xlsx'
Test-That 'EXP-14 setup: before the report nothing is stored' (@(Get-Nooit35).Count -eq 0) ''
$r = Invoke-Werkmap 'controle' @('-Project', $p35)
Test-That 'EXP-14 a reading verb (controle) stores nothing' (@(Get-Nooit35).Count -eq 0) (Show $r)
$r = Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35)
$nooit = @(Get-Nooit35)
$kelder = @($nooit | Where-Object { $_.wat_er_staat -match 'Kelderdeur' })
Test-That 'EXP-14 excel stores the never-charged Post of a charged Offerte as a Vermoeden with amount and question, no verb called' (
    $r.code -eq 0 -and $kelder.Count -eq 1 -and $kelder[0].zekerheid -eq 'vermoeden' -and $kelder[0].bedrag_cent -eq 70000 -and $kelder[0].vraag -match 'Kelderdeur' -and $kelder[0].pagina -eq 1) "$(Show $r) $($nooit | ConvertTo-Json -Compress)"
Test-That 'EXP-14 excel says how many it stored' ($r.out -match 'Nooit aangerekend: \d+ Post' -and $r.out -match 'Vermoeden') (Show $r)
Test-That 'EXP-14 excel stores no charged Post and no Niet meegeteld Post: only the Kelderdeur and the Veranda' (@($nooit | Where-Object { $_.wat_er_staat -match 'Dakgoot|zonnewering' }).Count -eq 0 -and $nooit.Count -eq 2) ($nooit | ConvertTo-Json -Compress)
Test-That 'EXP-14 excel stores nothing for an Offerte no Vordering charges at all (nothing says it was signed)' (@($nooit | Where-Object { $_.wat_er_staat -match 'Tuinhuis' }).Count -eq 0) ($nooit | ConvertTo-Json -Compress)
Test-That 'EXP-14 excel stores nothing less than 12 months after the Document date' (@($nooit | Where-Object { $_.wat_er_staat -match 'Dakraam' }).Count -eq 0) ($nooit | ConvertTo-Json -Compress)
$veranda = @($nooit | Where-Object { $_.wat_er_staat -match 'Veranda' })
Test-That 'EXP-14 a month as Document date is read as its last day: that Offerte is checked' ($veranda.Count -eq 1 -and $veranda[0].bedrag_cent -eq 70000) ($nooit | ConvertTo-Json -Compress)
$text35 = (Invoke-Ps $Lees @($xlsx35, '-MaxTekens', '200000')).out
Test-That 'EXP-14 the stored Vermoeden is in the Excel file with its question' ($text35 -match 'Nooit aangerekend: 1 Kelderdeur' -and $text35 -match "Is '1 Kelderdeur' vervallen of vergeten aan te rekenen\?") $text35
[void](Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35))
Test-That 'EXP-14 excel run again stores no second Fout' (@(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Kelderdeur' }).Count -eq 1) ''
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $kelder[0].id, '-Afhandeling', 'Wordt nog aangerekend'))
[void](Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35))
$kelder = @(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Kelderdeur' })
Test-That 'EXP-14 DB-09 excel run again keeps the Afhandeling of the user' ($kelder.Count -eq 1 -and $kelder[0].afhandeling -eq 'Wordt nog aangerekend') ($kelder | ConvertTo-Json -Compress)

# TASK-35 fix round: two Posten with the same text on one page are two Fouten; only an Offerte is checked (a meetstaat is not);
# an Offerte with no date is named, not skipped. Offerte E: two Balken lines without a number, one charged Dakgoot.
$fpE = 'd1' * 32; $fpF = 'd2' * 32; $fpG = 'd3' * 32; $fpVE = 'd4' * 32
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpE, '-Kopie', 'Offertes\2024-01-05 - Offerte Balken.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpF, '-Kopie', 'Offertes\2024-01-05 - Meetstaat Afwerking.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpG, '-Kopie', 'Offertes\Offerte Zonder Datum.pdf'))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpVE, '-Kopie', 'Vorderingen\vordering-balken.pdf', '-Datum', $d13))
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpE`", `"posten`": [ { `"pagina`": 3, `"tekst`": `"Balken - Profielstaal`", `"prijs_cent`": 436919, `"btw_bp`": 600 }, { `"pagina`": 3, `"tekst`": `"Balken - Profielstaal`", `"prijs_cent`": 109682, `"btw_bp`": 600 }, { `"pagina`": 3, `"nummer`": `"9`", `"tekst`": `"Dakgoot`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpF`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Gyproc`", `"prijs_cent`": 11100, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Stijlwand`", `"prijs_cent`": 22200, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpG`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Pomp`", `"prijs_cent`": 33300, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Put`", `"prijs_cent`": 44400, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpVE`", `"vordering`": { `"project`": `"$p35`", `"nummer`": 2, `"datum`": `"$d13`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"9`", `"tekst`": `"Dakgoot`", `"aandeel_bp`": 10000, `"bedrag_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"11`", `"tekst`": `"Gyproc`", `"aandeel_bp`": 10000, `"bedrag_cent`": 11100, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"12`", `"tekst`": `"Pomp`", `"aandeel_bp`": 10000, `"bedrag_cent`": 33300, `"btw_bp`": 600 } ] } }")
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $p35))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVE '9'), '-Post', (Get-Id $fpE '9'), '-Door', 'Claude'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVE '11'), '-Post', (Get-Id $fpF '1'), '-Door', 'Claude'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVE '12'), '-Post', (Get-Id $fpG '1'), '-Door', 'Claude'))
$r = Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35)
$balken = @(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Balken' })
Test-That 'EXP-14 two Posten with the same text on one page are two Fouten, each with its own amount' ($r.code -eq 0 -and $balken.Count -eq 2 -and (@($balken | ForEach-Object { $_.bedrag_cent } | Sort-Object) -join ',') -eq '109682,436919') "$(Show $r) $($balken | ConvertTo-Json -Compress)"
[void](Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35))
Test-That 'EXP-14 the two same-text Fouten stay two when the report runs again' (@(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Balken' }).Count -eq 2) ''
Test-That 'EXP-14 excel says it stored 4 (Kelderdeur, Veranda, 2 Balken)' ($r.out -match 'Nooit aangerekend: (\d+) Post' -and [int]$Matches[1] -eq 4) (Show $r)
Test-That 'EXP-14 a meetstaat is no Offerte: its never-charged Post is not stored' (@(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Stijlwand' }).Count -eq 0) ($r.out)
Test-That 'EXP-14 an Offerte with no date is named in the output, not stored, not skipped silently' ($r.out -match 'zonder datum' -and $r.out -match 'Offerte Zonder Datum' -and @(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Put' }).Count -eq 0) (Show $r)
# A locked report: nothing is stored and nothing is written (the check of the open file comes first).
$lock = [IO.File]::Open($xlsx35, 'Open', 'ReadWrite', 'None')
$before = @(Get-Fouten35).Count
$r = Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35)
$lock.Close()
Test-That 'EXP-14 a locked report file leaves the database as it was' ($r.code -eq 1 -and $r.out -match 'Bezet' -and @(Get-Fouten35).Count -eq $before) (Show $r)

# ---- AC: the texts. In the repository the requirements, glossary and decision are checked too; the public package has only package\.
$repo = Join-Path $PSScriptRoot '..\..'
$skill = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\plugins\assistent-expertise\skills\expert\SKILL.md'), [Text.Encoding]::UTF8)
Test-That 'EXP-16 the Expert text names the two levels and the verbs that store and answer them' ($skill -match 'Zeker' -and $skill -match 'Vermoeden' -and $skill -match '`bevestig ' -and $skill -match '-Zekerheid') ''
Test-That 'EXP-14 one way only: the Expert text names no verb for the never-charged list' ($skill -notmatch 'nooitbewaar' -and $skill -notmatch 'nooitaangerekend') ''
Test-That 'EXP-14 the Expert text says the report script stores the never-charged Posten itself, no verb to call' ($skill -match 'bewaart daarbij zelf de posten die nooit aangerekend werden' -and $skill -match 'jij roept daar geen opdracht voor aan') ''
Test-That 'EXP-16 the Expert text says a Niet meegeteld line only decides the counting, never whether it is a Fout' ($skill -match 'alleen het tellen' -and $skill -match 'nooit of er een fout is') ''
$skillLessons = @(
    @('a meetstaat line left out of a subtotal', 'meetstaat[^.]*subtotaal'),
    @('a double charge over two versions', 'twee versies[^.]*dubbel|dubbel[^.]*twee versies'),
    @('a Vordering total that leaves out lines', 'totaal[^.]*laat[^.]*regels? weg'),
    @('a quantity above a Post is a Vermoeden', 'meerhoeveelheid[^.]*Vermoeden'),
    @('a Korting already in the offer price is not given twice', 'korting[^.]*al in[^.]*(prijs|offerte)'))
foreach ($l in $skillLessons) { Test-That "EXP-16 the Expert text has the lesson: $($l[0])" ($skill -match "(?is)$($l[1])") '' }
Test-That 'EXP-16 the Expert text has no client name or address (public package)' ($skill -notmatch '(?i)\bstraat\b|\blaan\b|[0-9]{4} [A-Z][a-z]+') ''
if ([IO.File]::Exists((Join-Path $repo 'REQUIREMENTS.md'))) {
    $req = [IO.File]::ReadAllText((Join-Path $repo 'REQUIREMENTS.md'), [Text.Encoding]::UTF8)
    $glossary = [IO.File]::ReadAllText((Join-Path $repo 'GLOSSARY.md'), [Text.Encoding]::UTF8)
    function Get-Req([string]$id) { $m = [regex]::Match($req, "(?m)^\| $id \|(.*)$"); if ($m.Success) { return $m.Groups[1].Value } else { return '' } }
    $e16 = Get-Req 'EXP-16'
    Test-That 'EXP-16 is written: a level Zeker or Vermoeden, a question for a Vermoeden, the line between them testable' ($e16 -match 'Zeker' -and $e16 -match 'Vermoeden' -and $e16 -match 'question' -and $e16 -match 'Document' -and $e16 -match 'Afspraak' -and $e16 -match 'script') $e16
    foreach ($id in @('EXP-05', 'EXP-06', 'EXP-07', 'EXP-12', 'EXP-14')) {
        Test-That "$id says no rule makes a finding never a Fout" ((Get-Req $id) -match 'EXP-16') (Get-Req $id)
    }
    Test-That 'EXP-06 says Niet meegeteld is a counting state only, and an offer total that leaves out a line can be a Fout' ((Get-Req 'EXP-06') -match 'telt alleen|counting only|only the counting' -and (Get-Req 'EXP-06') -match 'leaves out a line[^.]*Fout') (Get-Req 'EXP-06')
    Test-That 'EXP-14 says a never-charged Post is stored as a Vermoeden with its amount' ((Get-Req 'EXP-14') -match 'Vermoeden' -and (Get-Req 'EXP-14') -notmatch 'not a Fout') (Get-Req 'EXP-14')
    Test-That 'DB-11 names the level and the question of the fouten table, and that older Fouten become Zeker' ((Get-Req 'DB-11') -match 'Zeker' -and (Get-Req 'DB-11') -match 'fouten') (Get-Req 'DB-11')
    $glFout = [regex]::Match($glossary, '(?ms)^\*\*Fout\*\*:(.*?)\n\n').Groups[1].Value
    $glNiet = [regex]::Match($glossary, '(?ms)^\*\*Niet meegeteld\*\*:(.*?)\n\n').Groups[1].Value
    Test-That 'GLOSSARY: Fout has the two levels' ($glFout -match 'Zeker' -and $glFout -match 'Vermoeden') $glFout
    Test-That 'GLOSSARY: Niet meegeteld is a counting state only, never the reason that something is no Fout' ($glNiet -match 'counting' -and $glNiet -match 'never') $glNiet
    $adr = Get-ChildItem (Join-Path $repo 'docs\adr') -Filter '0018-*.md' | Select-Object -First 1
    Test-That 'ADR 0018 records the decision and why' ($adr -and ([IO.File]::ReadAllText($adr.FullName, [Text.Encoding]::UTF8)) -match 'Zeker' -and ([IO.File]::ReadAllText($adr.FullName, [Text.Encoding]::UTF8)) -match 'Vermoeden' -and ([IO.File]::ReadAllText($adr.FullName, [Text.Encoding]::UTF8)) -match '(?i)why|because|reason') ''
}

if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
