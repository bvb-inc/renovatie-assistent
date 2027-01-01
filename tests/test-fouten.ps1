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
# TASK-80 fix 8: a Zeker finding of the same Fout goes through the bevestig rules: it needs the document fact (bevestig -Waarom).
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '2', '-WatErStaat', 'btw 21% op de afvoer', '-Bedrag', '4750', '-Waarom', 'de Offerte rekent 6%')
Test-That 'EXP-16 TASK-80 a Zeker finding of the same Fout without a fact is refused and points to bevestig -Waarom; the Vermoeden stays' ($r.code -eq 1 -and
    $r.out.Contains("bevestig -Fout '$verm' -Waarom") -and (Get-Fout $verm).zekerheid -eq 'vermoeden') (Show $r)
$r = Invoke-Werkmap 'bevestig' @('-Fout', $verm, '-Waarom', 'de Offerte rekent 6%', '-Vingerafdruk', $fpO, '-Pagina', '2')
Test-That 'EXP-16 TASK-80 with the fact, bevestig -Waarom raises the Vermoeden to Zeker' ($r.code -eq 0 -and (Get-Fout $verm).zekerheid -eq 'zeker') (Show $r)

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
# TASK-79 (EXP-18, RPL-02): the Expert's own close of a Fout (no -Door, or -Door Claude) needs a document fact, the
# Document and its page, whatever its words; the user's close (-Door gebruiker) is his decision and always passes.
# t67-r3 Fout 38 went the user's way: the Expert recommended its guess "rechtstreeks besteld", the user took it, and the
# Expert stored his answer. The script cannot tell who really answered, so on that path only the skill text stops a
# guess (a recommendation names its fact). Here the same words as the Expert's own close, without a fact: refused.
# A second Project, for a Document of another Project and for the exempt kind (its own Fouten, so no count here moves).
$k79 = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Andere klant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k79, '-Naam', 'Ander werk', '-Code', 'TS79-PRO'))
$fp79 = 'd7' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS79-PRO', '-Vingerafdruk', $fp79, '-Kopie', 'Offertes\andere.pdf', '-Datum', '2026-02-01'))
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'Rechtstreeks besteld')
$f = Get-Fout $b
Test-That 'TASK-79 EXP-18 an Expert close without a Document and page is refused, whatever its words; the Fout stays open as Vermoeden, and the refusal names the ways on' (
    $r.code -eq 1 -and $null -eq $f.afhandeling -and $f.zekerheid -eq 'vermoeden' -and $r.out -match '-Vingerafdruk' -and $r.out -match '-Pagina' -and
    $r.out -match "-Door 'gebruiker'" -and $r.out -match "blijft Fout $b open als Vermoeden met zijn vraag" -and $r.out -notmatch "noem 'Fout") (Show $r)
foreach ($t in @(@('Geen fout: de korting zit al in de prijs'), @('Geen gat: lege btw-kolom'), @('Klopt', '-Door', 'Claude'))) {
    $r = Invoke-Werkmap 'afhandeling' (@('-Fout', $b, '-Afhandeling') + $t)
    Test-That "TASK-79 EXP-18 an Expert close '$($t -join ' ')' without a document fact is refused, the Fout stays open" ($r.code -eq 1 -and $null -eq (Get-Fout $b).afhandeling) (Show $r)
}
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'Geen fout: de korting zit al in de prijs', '-Vingerafdruk', $fpO)
Test-That 'TASK-79 EXP-18 an Expert close with a Document but no page is refused, the Fout stays open' ($r.code -eq 1 -and $null -eq (Get-Fout $b).afhandeling -and $r.out -match '-Pagina') (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'Geen fout: de korting zit al in de prijs', '-Vingerafdruk', $fp79, '-Pagina', '2')
Test-That 'TASK-79 EXP-18 an Expert close with a Document of another Project is refused, the Fout stays open' ($r.code -eq 1 -and $null -eq (Get-Fout $b).afhandeling -and $r.out -match 'geen Document van het Project') (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', ' antwoord van de gebruiker: geen fout', '-Vingerafdruk', $fpO, '-Pagina', '2')
Test-That 'TASK-79 an Expert close whose text starts like the mark of a user answer (any case) is refused, also with a fact; the Fout stays open' ($r.code -eq 1 -and $null -eq (Get-Fout $b).afhandeling -and $r.out -match "-Door 'gebruiker'") (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'Geen fout: de korting zit al in de prijs', '-Vingerafdruk', $fpO, '-Pagina', '0')
Test-That 'TASK-79 EXP-18 an Expert close with page 0 is refused, the Fout stays open' ($r.code -eq 1 -and $null -eq (Get-Fout $b).afhandeling) (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'ok', '-Door', 'iemand')
Test-That 'TASK-79 -Door other than Claude or gebruiker is refused, the Fout stays open' ($r.code -eq 1 -and $null -eq (Get-Fout $b).afhandeling -and $r.out -match 'Claude of gebruiker') (Show $r)
# Exempt kind: a close that starts with Vervangen door, Kopie, Dubbel or Zelfde and names another open Fout of the Project
# with the same amount: the money stays raised there. In the second Project: X (123,00), Y (123,00), Z (999,00).
$add79 = { param($p, $amount, $level) $extra = if ($level -eq 'vermoeden') { @('-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het?') } else { @() }
    Get-FoutId (Invoke-Werkmap 'fout' (@('-Vingerafdruk', $fp79, '-Pagina', $p, '-WatErStaat', "regel op pagina $p", '-Bedrag', $amount, '-Waarom', 'te veel') + $extra)) }
$x79 = & $add79 '1' '12300' 'vermoeden'; $y79 = & $add79 '2' '12300' 'zeker'; $z79 = & $add79 '3' '99900' 'zeker'
Test-That 'setup: three Fouten in the second Project' ($x79 -and $y79 -and $z79 -and $x79 -ne $y79) "$x79 $y79 $z79"
function Get-Fout79([string]$id) { return @(@((Get-Json (Invoke-Werkmap 'fouten' @('-Project', 'TS79-PRO')))) | Where-Object { $_ -and [string]$_.id -eq $id })[0] }
foreach ($t in @("Dubbel: zelfde bevinding als Fout $z79", "zie Fout $y79", "Geen nieuw gat: btw-fout in Fout $y79", "Dubbel: zelfde als Fout $x79", 'Dubbel: zelfde als Fout 9999', "Dubbel: zelfde als Fout $b")) {
    $r = Invoke-Werkmap 'afhandeling' @('-Fout', $x79, '-Afhandeling', $t)
    Test-That "TASK-79 EXP-18 an Expert close '$t' (another amount, no kind word first, itself, none, another Project) is refused without a fact" ($r.code -eq 1 -and $null -eq (Get-Fout79 $x79).afhandeling) (Show $r)
}
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $x79, '-Afhandeling', "Vervangen door zekere Fout ${y79}: dezelfde regel")
Test-That 'TASK-79 EXP-18 an Expert close "Vervangen door" another open Fout with the same amount passes without a document fact' ($r.code -eq 0 -and
    (Get-Fout79 $x79).afhandeling -ceq "Vervangen door zekere Fout ${y79}: dezelfde regel") (Show $r)
# The user decides: his "geen fout" passes without a document fact, and the Afhandeling says it was his answer.
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'Geen fout', '-Door', 'gebruiker', '-Vingerafdruk', $fp79, '-Pagina', '2')
Test-That 'TASK-79 a user close with a Document of another Project is refused: a source given is checked, never dropped' ($r.code -eq 1 -and $null -eq (Get-Fout $b).afhandeling) (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b, '-Afhandeling', 'Geen fout', '-Door', 'gebruiker', '-Vingerafdruk', $fpO, '-Pagina', '1')
Test-That 'TASK-79 a user close with a source stores it: his answer and the Document and page' ($r.code -eq 0 -and
    (Get-Fout $b).afhandeling -ceq 'Antwoord van de gebruiker: Geen fout (bron: offerte-a.pdf, pagina 1)') (Show $r)
# TASK-89: a close never overwrites an earlier one, so each of the next two closes has its own open Vermoeden.
$b2 = Get-FoutId (Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '6', '-WatErStaat', 'korting twee keer op pagina 6', '-Bedrag', '8800', '-Waarom', 'de Offerte geeft de korting al', '-Zekerheid', 'vermoeden', '-Tekst', 'Zit de korting al in de Offerteprijs?'))
$b3 = Get-FoutId (Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '7', '-WatErStaat', 'korting twee keer op pagina 7', '-Bedrag', '8800', '-Waarom', 'de Offerte geeft de korting al', '-Zekerheid', 'vermoeden', '-Tekst', 'Zit de korting al in de Offerteprijs?'))
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b2, '-Afhandeling', 'Geen fout: rechtstreeks besteld', '-Door', 'gebruiker')
Test-That 'TASK-79 RPL-02 the user close (-Door gebruiker) passes without a document fact; the Afhandeling says it was his answer' ($r.code -eq 0 -and
    (Get-Fout $b2).afhandeling -ceq 'Antwoord van de gebruiker: Geen fout: rechtstreeks besteld') (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $b3, '-Afhandeling', 'geen Fout: de korting zit al in de Offerteprijs', '-Vingerafdruk', $fpO.ToUpperInvariant(), '-Pagina', '2')
$f = Get-Fout $b3
Test-That 'EXP-16 TASK-79 an Expert close on a document fact closes a Vermoeden: it keeps its level and question, and the Afhandeling names the Document and page' (
    $r.code -eq 0 -and $f.zekerheid -eq 'vermoeden' -and $f.vraag -match 'korting' -and
    $f.afhandeling -ceq 'geen Fout: de korting zit al in de Offerteprijs (bron: offerte-a.pdf, pagina 2)') "$(Show $r) $($f.afhandeling)"
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $zeker, '-Afhandeling', 'Geen fout')
Test-That 'TASK-79 EXP-18 an Expert close of a Zeker Fout without a document fact is refused: it stays open as Zeker' ($r.code -eq 1 -and $null -eq (Get-Fout $zeker).afhandeling -and
    (Get-Fout $zeker).zekerheid -eq 'zeker' -and $r.out -match "blijft Fout $zeker open als Zeker;") (Show $r)

# TASK-80 (EXP-10, EXP-18): a Vermoeden the Expert proves on a document fact becomes Zeker in place with bevestig -Waarom and the
# Document and page (one verb makes a Vermoeden Zeker: -Antwoord for the user's answer, -Waarom for the Expert's proof). t67-r3
# stored 10 new Zeker rows and closed the Vermoeden "Vervangen door zekere Fout N"; the scorer and the Excel kept the Vermoeden.
# In the second Project (TS79-PRO), pages 60 and up, so no count above moves. Made-up texts.
$add80 = { param($p, $amount) Get-FoutId (Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', $p, '-WatErStaat', "groep op pagina $p telt een regel twee keer",
    '-Bedrag', $amount, '-Waarom', 'het groepstotaal is hoger dan zijn regels', '-Zekerheid', 'vermoeden', '-Tekst', 'Telt de groep de regel twee keer?')) }
$v80 = & $add80 '60' '22000'
$count80 = @(@((Get-Json (Invoke-Werkmap 'fouten' @('-Project', 'TS79-PRO')))) | Where-Object { $_ }).Count
# AC3: a Zeker on the same Document, page and amount (either sign) as an open Vermoeden is no new row: it points to bevestig.
foreach ($amount in @('22000', '-22000')) {
    $r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '60', '-WatErStaat', 'Stelling 220,00 telt twee keer', '-Juist', '200,00', '-Bedrag', $amount, '-Waarom', 'de regel staat er twee keer')
    Test-That "TASK-80 AC3 a Zeker on the Document, page and amount ($amount) of open Vermoeden $v80 is refused and points to bevestig with that Fout; no new row" ($r.code -eq 1 -and
        $r.out -match "Vermoeden $v80 " -and $r.out.Contains("bevestig -Fout '$v80' -Waarom") -and $r.out -match 'andere bevinding: bewaar ze als vermoeden met haar vraag' -and @(@((Get-Json (Invoke-Werkmap 'fouten' @('-Project', 'TS79-PRO')))) | Where-Object { $_ }).Count -eq $count80) (Show $r)
}
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '60', '-WatErStaat', 'een andere regel', '-Bedrag', '22100', '-Waarom', 'ander bedrag')
Test-That 'TASK-80 AC3 a Zeker with another amount on that page is stored as before' ($r.code -eq 0 -and (Get-Fout79 (Get-FoutId $r)).zekerheid -eq 'zeker') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '61', '-WatErStaat', 'een regel op een andere pagina', '-Bedrag', '22000', '-Waarom', 'andere pagina')
Test-That 'TASK-80 AC3 a Zeker with that amount on another page is stored as before' ($r.code -eq 0 -and (Get-Fout79 (Get-FoutId $r)).zekerheid -eq 'zeker') (Show $r)
$count80 = @(@((Get-Json (Invoke-Werkmap 'fouten' @('-Project', 'TS79-PRO')))) | Where-Object { $_ }).Count
# The Expert's proof needs its document fact, and is one way or the other: never with the user's answer at once.
foreach ($t in @(@('-Waarom', 'de regel staat er twee keer'), @('-Waarom', 'x', '-Vingerafdruk', $fp79), @('-Waarom', 'x', '-Vingerafdruk', $fpO, '-Pagina', '1'),
        @('-Waarom', 'x', '-Vingerafdruk', $fp79, '-Pagina', '0'), @('-Waarom', 'x', '-Antwoord', 'ja', '-Vingerafdruk', $fp79, '-Pagina', '60'), @('-Waarom', '  ', '-Vingerafdruk', $fp79, '-Pagina', '60'))) {
    $r = Invoke-Werkmap 'bevestig' (@('-Fout', $v80) + $t)
    Test-That "TASK-80 AC1 bevestig $($t -join ' ') (no fact, no page, another Project, page 0, with an answer, no reason) is refused; the Vermoeden stays" ($r.code -eq 1 -and
        (Get-Fout79 $v80).zekerheid -eq 'vermoeden' -and $null -eq (Get-Fout79 $v80).antwoord) (Show $r)
}
# AC1: in place, with its reason and its source; the question goes (nobody needs to answer it), the user's answer stays empty.
$r = Invoke-Werkmap 'bevestig' @('-Fout', $v80, '-Waarom', 'de stelling staat twee keer in de groep', '-Vingerafdruk', $fp79.ToUpperInvariant(), '-Pagina', '60', '-Juist', '200,00')
$f = Get-Fout79 $v80
Test-That 'TASK-80 AC1 bevestig -Waarom with the Document and page makes the Vermoeden Zeker in place, with its reason and source; no new row, no question, no user answer' ($r.code -eq 0 -and
    $f.zekerheid -eq 'zeker' -and $f.waarom -ceq 'de stelling staat twee keer in de groep (bron: andere.pdf, pagina 60)' -and $f.juiste_waarde -eq '200,00' -and [long]$f.bedrag_cent -eq 22000 -and
    $null -eq $f.vraag -and $null -eq $f.antwoord -and $null -eq $f.afhandeling -and $f.wat_er_staat -ceq 'groep op pagina 60 telt een regel twee keer' -and
    @(@((Get-Json (Invoke-Werkmap 'fouten' @('-Project', 'TS79-PRO')))) | Where-Object { $_ }).Count -eq $count80 -and $r.out -match "Fout $v80 is nu Zeker") "$(Show $r) $($f | ConvertTo-Json -Compress)"
# The same finding stored again as a Vermoeden (as the script does on each run) keeps the Zeker with the Expert's reason and value.
$r = & $add80 '60' '22000'
$f = Get-Fout79 $v80
Test-That 'TASK-80 AC1 the same Vermoeden found again keeps the Zeker, its reason, value and amount' ($r -eq $v80 -and $f.zekerheid -eq 'zeker' -and $null -eq $f.vraag -and
    $f.waarom -ceq 'de stelling staat twee keer in de groep (bron: andere.pdf, pagina 60)' -and $f.juiste_waarde -eq '200,00' -and [long]$f.bedrag_cent -eq 22000) ($f | ConvertTo-Json -Compress)
$r = Invoke-Werkmap 'bevestig' @('-Fout', $v80, '-Waarom', 'nog eens', '-Vingerafdruk', $fp79, '-Pagina', '60')
Test-That 'TASK-80 AC1 bevestig -Waarom on a Fout that is already Zeker is refused, its reason stays' ($r.code -eq 1 -and $r.out -match 'al Zeker' -and (Get-Fout79 $v80).waarom -match '^de stelling') (Show $r)
# AC2: the Expert's proof never overrides the user: a row with his answer or his close is refused, and so is any closed row.
$u80 = & $add80 '62' '33000'
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $u80, '-Afhandeling', 'geen fout, zo afgesproken', '-Door', 'gebruiker'))
$r = Invoke-Werkmap 'bevestig' @('-Fout', $u80, '-Waarom', 'toch twee keer', '-Vingerafdruk', $fp79, '-Pagina', '62')
$f = Get-Fout79 $u80
Test-That 'TASK-80 AC2 bevestig -Waarom on a Vermoeden the user closed is refused: it stays a closed Vermoeden, his decision stands' ($r.code -eq 1 -and $f.zekerheid -eq 'vermoeden' -and
    $f.afhandeling -ceq 'Antwoord van de gebruiker: geen fout, zo afgesproken' -and $f.waarom -eq 'het groepstotaal is hoger dan zijn regels' -and $r.out -match 'gebruiker') (Show $r)
$e80 = & $add80 '63' '44000'
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $e80, '-Afhandeling', 'geen fout: de regel staat er een keer', '-Vingerafdruk', $fp79, '-Pagina', '63'))
$r = Invoke-Werkmap 'bevestig' @('-Fout', $e80, '-Waarom', 'toch twee keer', '-Vingerafdruk', $fp79, '-Pagina', '63')
Test-That 'TASK-80 AC2 bevestig -Waarom on a closed Vermoeden (closed by the Expert) is refused, it stays as it is' ($r.code -eq 1 -and (Get-Fout79 $e80).zekerheid -eq 'vermoeden' -and
    (Get-Fout79 $e80).afhandeling -match '^geen fout') (Show $r)
$a80 = & $add80 '64' '55000'
[void](& $env:ASSISTENT_SQLITE3 (Join-Path $w 'assistent.db') "UPDATE fouten SET antwoord = 'ja, maar alleen de helft' WHERE id = $a80;")
$r = Invoke-Werkmap 'bevestig' @('-Fout', $a80, '-Waarom', 'twee keer', '-Vingerafdruk', $fp79, '-Pagina', '64')
$f = Get-Fout79 $a80
Test-That 'TASK-80 AC2 bevestig -Waarom on a Vermoeden with an answer of the user is refused: his answer and the Vermoeden stay' ($r.code -eq 1 -and $f.zekerheid -eq 'vermoeden' -and
    $f.antwoord -ceq 'ja, maar alleen de helft' -and $r.out -match 'antwoord van de gebruiker') (Show $r)
$b80 = & $add80 '65' '66000'
[void](Invoke-Werkmap 'bevestig' @('-Fout', $b80, '-Antwoord', 'ja, het is een fout'))
$r = Invoke-Werkmap 'bevestig' @('-Fout', $b80, '-Waarom', 'mijn bewijs', '-Vingerafdruk', $fp79, '-Pagina', '65')
$f = Get-Fout79 $b80
Test-That 'TASK-80 AC2 bevestig -Waarom after the user answered (already Zeker) is refused: his answer and the reason stay' ($r.code -eq 1 -and $f.antwoord -ceq 'ja, het is een fout' -and
    $f.waarom -eq 'het groepstotaal is hoger dan zijn regels') (Show $r)
# Fix 1: a row bevestig refuses (here a re-read row) is no twin: the Zeker on its page and amount is stored, never a dead end.
$db80 = Join-Path $w 'assistent.db'
$fpH80 = 'e8' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS79-PRO', '-Vingerafdruk', $fpH80, '-Kopie', 'Offertes\herlezen.pdf', '-Datum', '2026-02-01'))
[void](& $env:ASSISTENT_SQLITE3 $db80 ("INSERT INTO fouten (document_id, pagina, wat_er_staat, bedrag_cent, waarom, zekerheid, vraag) SELECT id, 1, 'Herlezing: regel gewijzigd: 2 Dorpel', 5000, " +
    "'de herlezing heeft de regel anders', 'vermoeden', 'Welke lezing klopt?' FROM documenten WHERE vingerafdruk = '$fpH80';"))
$h80 = (& $env:ASSISTENT_SQLITE3 $db80 "SELECT max(id) FROM fouten WHERE wat_er_staat = 'Herlezing: regel gewijzigd: 2 Dorpel';").Trim()
$r = Invoke-Werkmap 'bevestig' @('-Fout', $h80, '-Waarom', 'de Dorpel staat er twee keer', '-Vingerafdruk', $fpH80, '-Pagina', '1')
$r2 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpH80, '-Pagina', '1', '-WatErStaat', 'Dorpel 50,00 twee keer aangerekend', '-Bedrag', '5000', '-Waarom', 'de Dorpel staat er twee keer')
Test-That 'TASK-80 fix 1 a re-read row (Herlezing:, page 1, 50,00) that bevestig refuses does not block a Zeker on its page and amount' ($h80 -and $r.code -eq 1 -and $r2.code -eq 0 -and
    (Get-Fout79 (Get-FoutId $r2)).zekerheid -eq 'zeker' -and (Get-Fout79 $h80).zekerheid -eq 'vermoeden') "$(Show $r) $(Show $r2)"
# Fix 6: without a page there is no same place: a Zeker with the amount of a Vermoeden without a page is stored.
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-WatErStaat', 'zonder pagina vermoeden', '-Bedrag', '7700', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het?'))
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-WatErStaat', 'zonder pagina zeker', '-Bedrag', '7700', '-Waarom', 'y')
Test-That 'TASK-80 fix 6 the same-place check runs only with a page: a Zeker without a page is stored' ($r.code -eq 0 -and (Get-Fout79 (Get-FoutId $r)).zekerheid -eq 'zeker') (Show $r)
# Fix 3: the Expert's own Zeker found again with another amount takes it, also when another Fout on its page is closed.
$x3 = Get-FoutId (Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '71', '-WatErStaat', 'Kozijn 100,00 te veel', '-Bedrag', '10000', '-Waarom', 'te veel'))
$o3 = Get-FoutId (Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '71', '-WatErStaat', 'iets anders', '-Bedrag', '999', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het?'))
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $o3, '-Afhandeling', 'geen fout', '-Door', 'gebruiker'))
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '71', '-WatErStaat', 'Kozijn 100,00 te veel', '-Bedrag', '12000', '-Waarom', 'te veel, nagerekend')
$f = Get-Fout79 $x3
Test-That 'TASK-80 fix 3 the Expert stores its Zeker again at 120,00 with a closed Fout on the page: the row takes 120,00 and the new reason' ($r.code -eq 0 -and (Get-FoutId $r) -eq $x3 -and
    $f.zekerheid -eq 'zeker' -and [long]$f.bedrag_cent -eq 12000 -and $f.waarom -eq 'te veel, nagerekend') "$(Show $r) $($f | ConvertTo-Json -Compress)"
# Fix 8: a Zeker with the exact text of a Vermoeden goes through the bevestig rules: a closed or answered row is refused with the way on.
$c8 = & $add80 '73' '12100'
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $c8, '-Afhandeling', 'geen fout', '-Door', 'gebruiker'))
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '73', '-WatErStaat', 'groep op pagina 73 telt een regel twee keer', '-Bedrag', '12100', '-Waarom', 'toch')
Test-That 'TASK-80 fix 8 a Zeker with the text of a Vermoeden the user closed is refused: it stays a closed Vermoeden' ($r.code -eq 1 -and (Get-Fout79 $c8).zekerheid -eq 'vermoeden' -and
    (Get-Fout79 $c8).afhandeling -match '^Antwoord van de gebruiker' -and $r.out -match 'gebruiker') (Show $r)
$a8 = & $add80 '74' '12200'
[void](& $env:ASSISTENT_SQLITE3 $db80 "UPDATE fouten SET antwoord = 'nee' WHERE id = $a8;")
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '74', '-WatErStaat', 'groep op pagina 74 telt een regel twee keer', '-Bedrag', '12200', '-Waarom', 'toch')
Test-That 'TASK-80 fix 8 a Zeker with the text of a Vermoeden the user answered is refused: his answer and the Vermoeden stay' ($r.code -eq 1 -and (Get-Fout79 $a8).zekerheid -eq 'vermoeden' -and
    (Get-Fout79 $a8).antwoord -eq 'nee') (Show $r)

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
    $r.code -eq 0 -and $list.Count -eq 1 -and $list[0].nummer -eq '4.1' -and $kroon.Count -eq 1 -and $kroon[0].zekerheid -eq 'vraag' -and
    $kroon[0].bedrag_cent -eq 135000 -and $kroon[0].vraag -match 'Dakrand' -and $kroon[0].pagina -eq 1 -and $list[0].fout -eq $kroon[0].id) "$(Show $r) $($kroon | ConvertTo-Json -Compress)"
Test-That 'EXP-14 nooitbewaar leaves a charged Post and a Niet meegeteld Post out' (@(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakraam|zonnepaneel' }).Count -eq 0) ($list | ConvertTo-Json -Compress)
[void](Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', $signed))
Test-That 'EXP-14 nooitbewaar run again stores no second Fout' (@(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' }).Count -eq 1) ''
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $kroon[0].id, '-Afhandeling', 'Wordt nog aangerekend', '-Door', 'gebruiker'))
[void](Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', $signed))
$kroon = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' })
Test-That 'EXP-14 DB-09 nooitbewaar run again keeps the Afhandeling of the user' ($kroon.Count -eq 1 -and $kroon[0].afhandeling -eq 'Antwoord van de gebruiker: Wordt nog aangerekend') ($kroon | ConvertTo-Json -Compress)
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
    $overzicht[$vermLine].waarde -match '^Fouten Vermoeden: 3, waarvan 0 open en 3 gesloten met Afhandeling' -and $overzicht["B$($vermLine.Substring(1))"].waarde -eq '0.00') "$($overzicht[$zekerLine].waarde) | $($overzicht[$vermLine].waarde)"
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '6', '-WatErStaat', 'open vraag aan de gebruiker', '-Bedrag', '5000', '-Waarom', 'weinig zeker', '-Zekerheid', 'vermoeden', '-Tekst', 'Hoort deze regel bij Post 4.2?'))
[void](Invoke-Werkmap 'excel' @('-Project', 'TS31-PRO', '-Bestand', $xlsx))
$cellList = (Invoke-Ps $Lees @($xlsx, '-Json')).out | ConvertFrom-Json
$vermCell = @($cellList | Where-Object { $_.blad -eq 'Overzicht' -and $_.waarde -match '^Fouten Vermoeden: ' })[0]
$vermAmount = @($cellList | Where-Object { $_.blad -eq 'Overzicht' -and $_.cel -eq ('B' + $vermCell.cel.Substring(1)) })[0]
$text = (Invoke-Ps $Lees @($xlsx, '-MaxTekens', '200000')).out
Test-That 'XLS-01 EXP-16 Overzicht lists the question of an open Vermoeden with its amount' ($vermCell.waarde -match '^Fouten Vermoeden: 4, waarvan 1 open en 3 gesloten' -and $vermAmount.waarde -eq '50.00' -and $text -match 'Hoort deze regel bij Post 4\.2\?') $text

# ---- EXP-14: a Post that is charged later closes its open never-charged Vermoeden at the next nooitbewaar run
$fpO2 = 'a2' * 32; $fpV2 = 'b2' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS31-PRO', '-Vingerafdruk', $fpO2, '-Kopie', 'Offertes\offerte-b.pdf', '-Datum', '2026-01-11'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS31-PRO', '-Vingerafdruk', $fpV2, '-Kopie', 'Vorderingen\vordering-2.pdf', '-Datum', '2026-04-01'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpO2`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Dakgoot`", `"prijs_cent`": 90000, `"btw_bp`": 600 } ] }")
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO2, '-Datum', $signed)
$goot = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakgoot' })
Test-That 'EXP-14 nooitbewaar stores an open Vermoeden for a Post never charged' ($r.code -eq 0 -and $goot.Count -eq 1 -and $goot[0].zekerheid -eq 'vraag' -and -not $goot[0].afhandeling -and -not $goot[0].antwoord) (Show $r)
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV2`", `"vordering`": { `"project`": `"TS31-PRO`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Dakgoot`", `"aandeel_bp`": 10000, `"bedrag_cent`": 90000, `"btw_bp`": 600 } ] } }")
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', 'TS31-PRO'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpV2 '7.1'), '-Post', (Get-Id $fpO2 '7.1'), '-Door', 'Claude'))
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO2, '-Datum', $signed)
$goot = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakgoot' })
$rand = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' })
Test-That 'EXP-14 nooitbewaar: a Post charged since closes its open Vermoeden with a reason; the row stays' ($r.code -eq 0 -and (Get-Json $r).gesloten -eq 1 -and $goot.Count -eq 1 -and $goot[0].afhandeling -match 'gesloten door het script') "$(Show $r) $($goot | ConvertTo-Json -Compress)"
$r = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpO, '-Datum', $signed)
$rand = @(Get-Fouten | Where-Object { $_.wat_er_staat -match 'Dakrand' })
Test-That 'EXP-14 nooitbewaar never touches a Vermoeden the user already decided' ($rand.Count -eq 1 -and $rand[0].afhandeling -eq 'Antwoord van de gebruiker: Wordt nog aangerekend') ($rand | ConvertTo-Json -Compress)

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
    $r.code -eq 0 -and $kelder.Count -eq 1 -and $kelder[0].zekerheid -eq 'vraag' -and $kelder[0].bedrag_cent -eq 70000 -and $kelder[0].vraag -match 'Kelderdeur' -and $kelder[0].pagina -eq 1) "$(Show $r) $($nooit | ConvertTo-Json -Compress)"
Test-That 'EXP-14 TASK-100 excel says how many it stored, as questions to the user' ($r.out -match 'Nooit aangerekend: \d+ Post' -and $r.out -match 'als vraag aan de gebruiker') (Show $r)
Test-That 'EXP-14 excel stores no charged Post and no Niet meegeteld Post: only the Kelderdeur and the Veranda' (@($nooit | Where-Object { $_.wat_er_staat -match 'Dakgoot|zonnewering' }).Count -eq 0 -and $nooit.Count -eq 2) ($nooit | ConvertTo-Json -Compress)
Test-That 'EXP-14 excel stores nothing for an Offerte no Vordering charges at all (nothing says it was signed)' (@($nooit | Where-Object { $_.wat_er_staat -match 'Tuinhuis' }).Count -eq 0) ($nooit | ConvertTo-Json -Compress)
Test-That 'EXP-14 excel stores nothing less than 12 months after the Document date' (@($nooit | Where-Object { $_.wat_er_staat -match 'Dakraam' }).Count -eq 0) ($nooit | ConvertTo-Json -Compress)
$veranda = @($nooit | Where-Object { $_.wat_er_staat -match 'Veranda' })
Test-That 'EXP-14 a month as Document date is read as its last day: that Offerte is checked' ($veranda.Count -eq 1 -and $veranda[0].bedrag_cent -eq 70000) ($nooit | ConvertTo-Json -Compress)
$text35 = (Invoke-Ps $Lees @($xlsx35, '-MaxTekens', '200000')).out
Test-That 'EXP-14 the stored Vermoeden is in the Excel file with its question' ($text35 -match 'Nooit aangerekend: 1 Kelderdeur' -and $text35 -match "Moet '1 Kelderdeur' nog aangerekend worden \(vergeten\)\?") $text35
[void](Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35))
Test-That 'EXP-14 excel run again stores no second Fout' (@(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Kelderdeur' }).Count -eq 1) ''
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $kelder[0].id, '-Afhandeling', 'Wordt nog aangerekend', '-Door', 'gebruiker'))
[void](Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35))
$kelder = @(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Kelderdeur' })
Test-That 'EXP-14 DB-09 excel run again keeps the Afhandeling of the user' ($kelder.Count -eq 1 -and $kelder[0].afhandeling -eq 'Antwoord van de gebruiker: Wordt nog aangerekend') ($kelder | ConvertTo-Json -Compress)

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
Test-That 'EXP-14 TASK-100 excel says it holds 3 open questions (Veranda, 2 Balken; the Kelderdeur is decided by the user and is not counted)' ($r.out -match 'Nooit aangerekend: (\d+) Post' -and [int]$Matches[1] -eq 3) (Show $r)
Test-That 'EXP-14 a meetstaat is no Offerte: its never-charged Post is not stored' (@(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Stijlwand' }).Count -eq 0) ($r.out)
Test-That 'EXP-14 an Offerte with no date is named in the output, not stored, not skipped silently' ($r.out -match 'zonder datum' -and $r.out -match 'Offerte Zonder Datum' -and @(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Put' }).Count -eq 0) (Show $r)
# A locked report: nothing is stored and nothing is written (the check of the open file comes first).
$lock = [IO.File]::Open($xlsx35, 'Open', 'ReadWrite', 'None')
$before = @(Get-Fouten35).Count
$r = Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35)
$lock.Close()
Test-That 'EXP-14 a locked report file leaves the database as it was' ($r.code -eq 1 -and $r.out -match 'Bezet' -and @(Get-Fouten35).Count -eq $before) (Show $r)

# TASK-37: Offerte M (dated 24 months ago) is charged as one lump line: a summary offer has "Installatie" 1.200,00 = the 300,00 + 700,00
# + 200,00 of M, and Vordering 3 charges that line (and Pomp, the one Post it also charges by itself). The report stores no never-charged Vermoeden for the Posten of M, and does not call M undated.
$fpM = 'e1' * 32; $fpSum = 'e2' * 32; $fpVM = 'e3' * 32
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpM, '-Kopie', 'Offertes\2024-01-05 - Offerte Installatie.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpSum, '-Kopie', 'Offertes\2024-01-05 - Samenvattende offerte.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpVM, '-Kopie', 'Vorderingen\vordering-installatie.pdf', '-Datum', $d13))
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpM`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"M1`", `"tekst`": `"Boiler`", `"prijs_cent`": 30000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"M2`", `"tekst`": `"Radiator`", `"prijs_cent`": 70000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"M3`", `"tekst`": `"Pomp`", `"prijs_cent`": 20000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpSum`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Installatie`", `"prijs_cent`": 120000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpVM`", `"vordering`": { `"project`": `"$p35`", `"nummer`": 3, `"datum`": `"$d13`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Installatie`", `"aandeel_bp`": 5000, `"bedrag_cent`": 60000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Pomp`", `"aandeel_bp`": 10000, `"bedrag_cent`": 20000, `"btw_bp`": 600 } ] } }")
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $p35))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVM '1'), '-Post', (Get-Id $fpSum '1'), '-Door', 'Claude'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVM '2'), '-Post', (Get-Id $fpM 'M3'), '-Door', 'Claude'))
$r = Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35)
Test-That 'EXP-14 excel stores no Vermoeden for the Posten of an Offerte that a Vordering charges as one lump line' ($r.code -eq 0 -and @(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Boiler|Radiator' }).Count -eq 0 -and $r.out -notmatch 'Offerte Installatie') (Show $r)
Test-That 'EXP-14 excel still stores the other never-charged Posten (the lump hides only its own Offerte)' (@(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Kelderdeur' }).Count -eq 1) ''
# An Offerte with no date that a lump covers is still named as undated (the date is the one thing the script cannot find).
$fpU = 'e4' * 32; $fpSu = 'e5' * 32; $fpVU = 'e6' * 32
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpU, '-Kopie', 'Offertes\Offerte Verwarming.pdf'))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpSu, '-Kopie', 'Offertes\2024-01-05 - Samenvattende offerte 2.pdf', '-Datum', $d24))
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpVU, '-Kopie', 'Vorderingen\vordering-verwarming.pdf', '-Datum', $d13))
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpU`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"U1`", `"tekst`": `"Radiator`", `"prijs_cent`": 31000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"U2`", `"tekst`": `"Leiding`", `"prijs_cent`": 20000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpSu`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Verwarming`", `"prijs_cent`": 51000, `"btw_bp`": 600 } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpVU`", `"vordering`": { `"project`": `"$p35`", `"nummer`": 4, `"datum`": `"$d13`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Verwarming`", `"aandeel_bp`": 5000, `"bedrag_cent`": 25500, `"btw_bp`": 600 } ] } }")
$wv = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $p35))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Id $fpVU '1'), '-Post', (Get-Id $fpSu '1'), '-Door', 'Claude'))
$r = Invoke-Werkmap 'excel' @('-Project', $p35, '-Bestand', $xlsx35)
Test-That 'EXP-14 an undated Offerte that a lump covers is still named as undated, and stores nothing' ($r.code -eq 0 -and $r.out -match 'zonder datum' -and $r.out -match 'Offerte Verwarming' -and @(Get-Nooit35 | Where-Object { $_.wat_er_staat -match 'Radiator|Leiding' }).Count -eq 0) (Show $r)

# ---- TASK-89 (EXP-18, DB-09): a close never overwrites an earlier Afhandeling. The user's decision stays whoever closes next
# (the Expert, the user again, a duplicate close, a page answer); a close of the script itself reopens through fout, as before.
$add89 = { param($p, $amount) Get-FoutId (Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', $p, '-WatErStaat', "regel op pagina $p dubbel", '-Bedrag', $amount, '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het?')) }
$d89 = Join-Path $w 'assistent.db'
$u89 = & $add89 '91' '5100'
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $u89, '-Afhandeling', 'geen fout, zo afgesproken', '-Door', 'gebruiker'))
$user89 = 'Antwoord van de gebruiker: geen fout, zo afgesproken'
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $u89, '-Afhandeling', 'toch een fout: dubbel', '-Vingerafdruk', $fp79, '-Pagina', '91')
Test-That 'TASK-89 AC1 AC2 an Expert close of a Fout the user closed is refused; his decision stays; the way on is the user with afhandeling -Door gebruiker, no hint to fout' ($r.code -eq 1 -and (Get-Fout79 $u89).afhandeling -ceq $user89 -and $r.out -match 'Niet gedaan' -and $r.out -match 'besliste' -and $r.out -match "afhandeling -Fout $u89 -Afhandeling '<zijn woorden>' -Door 'gebruiker'" -and $r.out -notmatch 'bewaar je met fout') (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $u89, '-Afhandeling', 'geen fout, zo afgesproken', '-Vingerafdruk', $fp79, '-Pagina', '91')
Test-That 'TASK-89 AC1 a duplicate close by the Expert (the same words again) is refused too' ($r.code -eq 1 -and (Get-Fout79 $u89).afhandeling -ceq $user89) (Show $r)
$e89 = & $add89 '92' '5200'
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $e89, '-Afhandeling', 'geen fout: de regel staat er een keer', '-Vingerafdruk', $fp79, '-Pagina', '92'))
$exp89 = (Get-Fout79 $e89).afhandeling
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $e89, '-Afhandeling', 'een andere sluiting', '-Vingerafdruk', $fp79, '-Pagina', '92')
Test-That 'TASK-89 AC1 a second Expert close is refused: the first stays, and the message names it' ($r.code -eq 1 -and $exp89 -match '^geen fout' -and (Get-Fout79 $e89).afhandeling -ceq $exp89 -and $r.out -match 'al gesloten') (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $e89, '-Afhandeling', 'Nee, ik wil het toch anders', '-Door', 'gebruiker')
Test-That 'TASK-89 the user decides: his close replaces an Expert close, and the earlier text stays visible in his Afhandeling' ($r.code -eq 0 -and (Get-Fout79 $e89).afhandeling -ceq "Antwoord van de gebruiker: Nee, ik wil het toch anders (eerdere sluiting: $exp89)") (Show $r)
# A page answer "nee" on a row that is closed already changes nothing (the page check and the verb guard agree).
$r = Invoke-Werkmap 'vragen-lezen' @('-Project', 'TS79-PRO', '-Tekst', "F$u89 nee, toch niet")
Test-That 'TASK-89 AC2 a page answer on a Fout the user closed does not overwrite it' ((Get-Fout79 $u89).afhandeling -ceq $user89 -and $r.out -match 'al beantwoord of gesloten') (Show $r)
# A question to the user (vraag) that he answered nee: a later Expert close or answer does not replace it.
$v89 = Get-FoutId (Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '93', '-WatErStaat', 'korting dubbel op pagina 93', '-Bedrag', '5300', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Zit de korting erin?'))
[void](& $env:ASSISTENT_SQLITE3 $d89 "UPDATE fouten SET zekerheid = 'vraag' WHERE id = $v89;")
[void](Invoke-Werkmap 'beantwoord' @('-Fout', $v89, '-Antwoord', 'nee, zit erin'))
$ans89 = (Get-Fout79 $v89).afhandeling
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $v89, '-Afhandeling', 'wel een fout', '-Vingerafdruk', $fp79, '-Pagina', '93')
$r2 = Invoke-Werkmap 'beantwoord' @('-Fout', $v89, '-Antwoord', 'ja')
Test-That 'TASK-89 AC2 a Fout the user answered nee with beantwoord is neither closed again by the Expert nor answered again' ($ans89 -ceq 'Antwoord van de gebruiker: nee, zit erin' -and $r.code -eq 1 -and $r2.code -eq 1 -and (Get-Fout79 $v89).afhandeling -ceq $ans89 -and (Get-Fout79 $v89).zekerheid -eq 'vraag') "$(Show $r) $(Show $r2)"
# The script's own close is no decision: found again, the row opens (as before), and then a close works (reopen first, then close).
$s89 = & $add89 '94' '5400'
[void](& $env:ASSISTENT_SQLITE3 $d89 "UPDATE fouten SET afhandeling = 'gesloten door het script: test' WHERE id = $s89;")
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $s89, '-Afhandeling', 'geen fout: de regel staat er een keer', '-Vingerafdruk', $fp79, '-Pagina', '94')
Test-That 'TASK-89 AC1 a close of a Fout that the script closed is refused too, with the way on (the script reopens it itself)' ($r.code -eq 1 -and (Get-Fout79 $s89).afhandeling -ceq 'gesloten door het script: test' -and $r.out -match 'gesloten door het script') (Show $r)
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '94', '-WatErStaat', "regel op pagina 94 dubbel", '-Bedrag', '5400', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het?'))
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $s89, '-Afhandeling', 'geen fout: de regel staat er een keer', '-Vingerafdruk', $fp79, '-Pagina', '94')
Test-That 'TASK-89 a legit reopen (the Fout found again) and then a close still works' ($r.code -eq 0 -and (Get-Fout79 $s89).afhandeling -match '^geen fout: de regel staat er een keer') (Show $r)
# The learning step: his decision stays through a re-read of the same Fout; found again it is not reopened.
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp79, '-Pagina', '91', '-WatErStaat', "regel op pagina 91 dubbel", '-Bedrag', '5100', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het?'))
Test-That 'TASK-89 DB-09 the Fout found again keeps the decision of the user' ((Get-Fout79 $u89).afhandeling -ceq $user89) ''
$r = Invoke-Werkmap 'bevestig' @('-Fout', $u89, '-Antwoord', 'ja, toch een fout')
Test-That 'TASK-89 AC2 bevestig on a Vermoeden the user closed is refused: it stays closed and not Zeker' ($r.code -eq 1 -and (Get-Fout79 $u89).afhandeling -ceq $user89 -and (Get-Fout79 $u89).zekerheid -eq 'vermoeden' -and $null -eq (Get-Fout79 $u89).antwoord -and $r.out -match 'gesloten') (Show $r)
Test-That 'TASK-89 bevestig on a closed Vermoeden names the way on: the user with afhandeling -Door gebruiker, not "open again"' ($r.out -match "afhandeling -Fout $u89 -Afhandeling '<zijn woorden>' -Door 'gebruiker'" -and $r.out -notmatch 'open moet') (Show $r)
# The user decides: his second close (also the same words) replaces his earlier one, which stays visible.
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $u89, '-Afhandeling', 'iets anders', '-Door', 'gebruiker')
Test-That 'TASK-89 the user close replaces his own earlier close; the earlier text stays in the Afhandeling' ($r.code -eq 0 -and (Get-Fout79 $u89).afhandeling -ceq "Antwoord van de gebruiker: iets anders (eerdere sluiting: $user89)") (Show $r)
# A Zeker Fout that holds the answer of the user (antwoord, no close): an Expert close is refused; the user's own close works.
$z89 = & $add89 '96' '5600'
[void](Invoke-Werkmap 'bevestig' @('-Fout', $z89, '-Antwoord', 'ja, het klopt'))
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $z89, '-Afhandeling', 'geen fout: de regel staat er een keer', '-Vingerafdruk', $fp79, '-Pagina', '96')
Test-That 'TASK-89 an Expert close of a Zeker Fout that holds the answer of the user is refused with the way on; his answer stays' ($r.code -eq 1 -and $null -eq (Get-Fout79 $z89).afhandeling -and (Get-Fout79 $z89).antwoord -ceq 'ja, het klopt' -and $r.out -match 'antwoord van de gebruiker' -and $r.out -match "-Door 'gebruiker'") (Show $r)
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $z89, '-Afhandeling', 'toch geen fout', '-Door', 'gebruiker')
Test-That 'TASK-89 the user may close a Fout he answered himself' ($r.code -eq 0 -and (Get-Fout79 $z89).afhandeling -ceq 'Antwoord van de gebruiker: toch geen fout') (Show $r)
# bevestig on a Zeker Fout with a close still says "al Zeker" (the closed check is for Vermoeden rows only).
$r = Invoke-Werkmap 'bevestig' @('-Fout', $z89, '-Antwoord', 'nog eens')
Test-That 'TASK-89 bevestig on a Zeker Fout that has a close still says it is already Zeker' ($r.code -eq 1 -and $r.out -match 'al Zeker') (Show $r)
$n89 = & $add89 '95' '5500'
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $n89, '-Afhandeling', 'geen fout: eerste keer', '-Door', 'gebruiker')
Test-That 'TASK-89 a first close of an open Fout still works' ($r.code -eq 0 -and (Get-Fout79 $n89).afhandeling -ceq 'Antwoord van de gebruiker: geen fout: eerste keer') (Show $r)

# ---- AC: the texts. In the repository the requirements, glossary and decision are checked too; the public package has only package\.
$repo = Join-Path $PSScriptRoot '..\..'
$skill = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\plugins\assistent-expertise\skills\expert\SKILL.md'), [Text.Encoding]::UTF8)
Test-That 'EXP-16 the Expert text names the two levels and the verbs that store and answer them' ($skill -match 'Zeker' -and $skill -match 'Vermoeden' -and $skill -match '`bevestig ' -and $skill -match '-Zekerheid') ''
Test-That 'EXP-14 one way only: the Expert text names no verb for the never-charged list' ($skill -notmatch 'nooitbewaar' -and $skill -notmatch 'nooitaangerekend') ''
Test-That 'EXP-14 the Expert text says the report script stores the never-charged Posten itself, no verb to call' ($skill -match 'bewaart daarbij zelf de posten die nooit aangerekend werden' -and $skill -match 'jij roept daar geen opdracht voor aan') ''
Test-That 'EXP-16 the Expert text says a Niet meegeteld line only decides the counting, never whether it is a Fout' ($skill -match 'alleen het tellen' -and $skill -match 'nooit of er een fout is') ''
$skillLessons = @(
    @('a double charge over two versions', 'twee versies[^.]*dubbel|dubbel[^.]*twee versies'),
    @('a Korting that seems to be in the offer price is a question when the documents differ, never a silent skip', 'korting[^.]*al in[^.]*(prijs|offerte)[^.]*(verschillen|anders)[^.]*vraag[^.]*gebruiker'))
foreach ($l in $skillLessons) { Test-That "EXP-16 the Expert text has the lesson: $($l[0])" ($skill -match "(?is)$($l[1])") '' }
# TASK-110.14 (decision of 29 Dec): one home per rule. A rule the script already applies is not repeated in the Expert text. Each dropped
# text rule names the script rule that keeps it (docs\review\a1-rules-list.md).
foreach ($d in @(
    @('E26 meetstaat per room (script S1)', 'meetstaat telt per ruimte'),
    @('E29 Vordering total that omits lines (script S1)', 'totaal onderaan een vordering laat'),
    @('E30 Offerte total that omits a line (script S21)', 'totaal van een offerte dat een regel weglaat'),
    @('E31 end total is the sum of the group totals (script S2)', 'som van de gedrukte (groeps|categorie)totalen'),
    @('E33 priced line with no amount in the total column (script S22)', 'eenheidsprijs en hoeveelheid maar zonder bedrag'),
    @('E34 more charged than the Post (script S17, S18)', 'meerhoeveelheid'))) {
    Test-That "TASK-110.14 EXP-18 AC1 the Expert text no longer repeats $($d[0])" ($skill -notmatch "(?i)$($d[1])") ''
}
Test-That 'TASK-110.14 EXP-18 AC2 E12 step 7: what the script stores at excel it does not get stored again, but the Expert raises on his own what the script skipped or missed, as a Vermoeden with its question' ($skill -match '(?im)^7\. [^\r\n]*Jij bewaart ze niet nog eens[^\r\n]*het script[^.\r\n]*over[^\r\n]*meld het zelf[^.\r\n]*vermoeden[^.\r\n]*vraag') ''
Test-That 'TASK-110.14 EXP-18 AC2 E2 two sources differ: a newer Offerte that the client never approved, or documents that differ on which Offerte holds, is a question with its amount, never a silent choice of the newest' ($skill -match '(?is)nieuwste offerte die geen concept is.{0,500}(verschillen|anders)[^.]*vraag[^.]*(bedrag|`vraag`)[^.]*niet stilzwijgend') ''
# TASK-40: three Zeker false alarms of a measured run were Vermoeden of the Expert that a scripted answer made Zeker. The Expert is not
# silenced (EXP-18): a doubtful amount stays a Vermoeden with its question. The texts below are general and name no dossier.
$lezerText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\plugins\assistent-expertise\agents\lezer.md'), [Text.Encoding]::UTF8)
Test-That 'EXP-18 the Expert text says the rule itself: a calculation the documents do not fully explain is marked as a Vermoeden with its question, never dropped, never assumed right' ($skill -match 'Een berekening die de documenten niet volledig verklaren laat je nooit vallen en neem je nooit als goed aan: je vraagt of markeert ze als vermoeden, met zijn vraag\.') ''
Test-That 'EXP-18 the Nooit list names the same rule' ($skill -match '(?s)## Nooit.*- Een berekening die de documenten niet volledig verklaren laten vallen of als goed aannemen\. Bij twijfel vraag of markeer je: een vermoeden met zijn vraag\.') ''
Test-That 'EXP-18 a line left out of a Vordering total counts as first billed later only when the earlier Facturen show it was not billed' ($skill -match 'pas als voor het eerst aangerekend in een latere vordering als de bedragen van de eerdere facturen tonen dat hij toen niet aangerekend werd\. Zo niet: een vermoeden met de vraag') ''
Test-That 'EXP-18 a quantity or note on the Vordering line itself stays a Vermoeden, never Zeker without the answer (afhandeling and bevestig accept any Document, the text is the guard), and the question names both quantities' ($skill -match 'het blijft een vermoeden, nooit zeker en nooit gesloten zonder antwoord van de gebruiker' -and $skill -match 'Noem in de vraag de genoemde hoeveelheid en de hoeveelheid van de post\.' -and $skill -notmatch 'geen fout en geen vermoeden') ''
Test-That 'EXP-18 a part a Vordering does not charge yet stays a Vermoeden with the question whether it still comes (no script rule: S13 sees only Posten at 0% in every Vordering)' ($skill -match 'blijft het een vermoeden met de vraag of het nog komt' -and $skill -match 'dekt alleen posten die in elke vordering op 0% staan') ''
Test-That 'EXP-18 step 7 names the priced Post that its Offerte does not count as a script-stored Vermoeden, with the Vordering that charges it' ($skill -match '(?im)^7\. [^\r\n]*Post met prijs telt niet mee[^\r\n]*vordering die hem aanrekent') ''
Test-That 'EXP-18 E2 names its trigger: Vorderingen bill another version than the newest, or no akkoord covers the newest' ($skill -match '(?is)nieuwste offerte die geen concept is.{0,500}andere versie[^.]*nieuwste[^.]*geen akkoord') ''
Test-That 'EXP-18 a Korting is no question when the printed lines prove it is already subtracted' ($skill -match '(?is)korting.{0,400}bewijzen de gedrukte regels[^.]*afgetrokken[^.]*geen vraag') ''
Test-That 'EXP-18 the Doel keeps both directions equal and the text says a contractor note is no proof' ($skill -match 'Te veel en te weinig aangerekend tellen even zwaar\.' -and $skill -match 'De notitie is de zegswijze van de aannemer, geen bewijs\.') ''
Test-That 'EXP-04 the Lezer stores a printed note under a Vordering line as its own line without amount, Niet meegeteld, the note in waarom_niet, and never in hoeveelheid or tekst of the line' ($lezerText -match 'bewaar ze als een aparte regel, zonder bedrag, met `"meegeteld": false` en de notitie zoals gedrukt in `waarom_niet`' -and $lezerText -match 'Zet ze nooit in `hoeveelheid` of `tekst` van die regel') ''
Test-That 'EXP-04 the Expert and Lezer texts name no dossier (no client, no post of the measured run, no amounts of it)' ($skill -notmatch '(?i)rioolbuis|gyproc|sanitair|potrel|124,50|t36' -and $lezerText -notmatch '(?i)rioolbuis|gyproc|sanitair|potrel|124,50|t36') ''
# The script keeps such a note line: stored, returned by waarden, in no total, and the line it belongs to keeps its own quantity.
$fpN = 'f1' * 32
[void](Invoke-Werkmap 'document' @('-Project', $p35, '-Vingerafdruk', $fpN, '-Kopie', 'Vorderingen\vordering-notitie.pdf', '-Datum', $d3))
$rN = Save-Lezing "{ `"vingerafdruk`": `"$fpN`", `"vordering`": { `"project`": `"$p35`", `"nummer`": 9, `"datum`": `"$d3`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"N1`", `"tekst`": `"Buis`", `"hoeveelheid`": `"10 m`", `"aandeel_bp`": 10000, `"bedrag_cent`": 12000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Notitie bij Buis`", `"meegeteld`": false, `"waarom_niet`": `"12 m gebruikt`" } ] } }"
$wN = Get-Json (Invoke-Werkmap 'waarden' @('-Project', $p35))
$regelsN = @((@($wN.documenten | Where-Object { $_.vingerafdruk -eq $fpN })[0]).vordering.regels)
$buisN = @($regelsN | Where-Object { $_.tekst -eq 'Buis' })[0]; $noteN = @($regelsN | Where-Object { $_.tekst -eq 'Notitie bij Buis' })[0]
Test-That 'EXP-04 a note line without amount is stored as Niet meegeteld with its note, and the line it follows keeps its printed quantity' ($rN.code -eq 0 -and $noteN.meegeteld -eq $false -and $noteN.waarom_niet -eq '12 m gebruikt' -and $buisN.hoeveelheid -eq '10 m' -and $buisN.bedrag_cent -eq 12000) (Show $rN)
# TASK-43 (a measured run missed offer-total Fouten that other runs found). Causes, each general: (1) no step made the Expert
# go through the "telt niet op" lines of `controle` (276 lines, cut in the middle); (2) an offer line with a price but no amount in the
# total column was raised only at the Vordering that charges it, not at the offer that leaves it out; (3) a line without a Post
# was only asked as "new Post", so the old line that runs on next to a newer meetstaat was never tested for a double charge.
Test-That 'EXP-18 EXP-10 the Expert text has a step that goes through every "telt niet op" line of controle one by one; a gap the reading may cause goes back to the Lezer first, a gap that stays becomes a Vermoeden, none dropped; a long output is in the file whose path is printed (TASK-44)' ($skill -match '(?is)loop de totalen na.{0,200}`controle -Project[^`]*`.{0,300}telt niet op.{0,300}document na document.{0,500}terug naar de lezer.{0,300}blijft[^.]*vermoeden.{0,300}laat er geen vallen.{0,100}lange uitvoer[^.]*bestand[^.]*pad[^.]*Read') ''
Test-That 'TASK-44 the Expert text names the lines of controle: eindtotaal klopt niet (stored by the script), telt niet op, leesprobleem (re-read first)' ($skill -match '(?is)loop de totalen na.{0,700}eindtotaal klopt niet met de groepstotalen.{0,300}telt niet op.{0,500}leesprobleem.{0,300}eerst terug naar de lezer') ''
Test-That 'EXP-10 a group total that exceeds its lines by an amount printed elsewhere counts that amount twice: a Fout (too high) with that amount' ($skill -match '(?is)groepstotaal[^.]*groter dan zijn regels[^.]*elders apart gedrukt.{0,200}twee keer.{0,200}fout met dat bedrag') ''
Test-That 'TASK-103 the Expert text says the script stores a btw rate that differs from the Post (Vordering and Factuur lines, linked to their Post) on every excel, the Expert does not, and he links the lines' ($skill -match '(?is)btw-tarief dat afwijkt van de offerte.{0,200}regel van een factuur.{0,200}bewaart het script zelf.{0,200}jij bewaart het niet.{0,40}koppel de regels.{0,100}zonder post.{0,300}samen.{0,200}vermoeden') ''
Test-That 'EXP-18 a Vordering line without a Post that charges part of work a newer meetstaat holds already is a Vermoeden of a double charge, and the answer new Post to the link question does not close it' ($skill -match '(?is)vorderingsregel zonder post[^.]*nieuwere meetstaat[^.]*al bevat.{0,300}vermoeden van dubbel werk.{0,400}nieuwe post.{0,200}blijft dat vermoeden staan') ''
Test-That 'EXP-16 the Expert text has no client name or address (public package)' ($skill -notmatch '(?i)\bstraat\b|\blaan\b|[0-9]{4} [A-Z][a-z]+') ''
# TASK-51 / EXP-19: a full check is the only check. Offers and totals first, never a scope cut, never "complete" when a part is open.
Test-That 'EXP-19 the Expert text says every check is full, and names the order: offers and totals, then invoices, then linking' ($skill -match '(?is)## Altijd een volledige controle.{0,200}elke controle van elk document.{0,100}eerst de offertes en hun totalen.{0,80}dan de facturen en vorderingen.{0,80}dan het koppelen van regels') ''
Test-That 'EXP-19 the Expert never proposes to skip, postpone or limit a part, never recommends it, and never asks how to go on about the scope' ($skill -match '(?is)stel de gebruiker nooit voor om een deel over te slaan, uit te stellen of te beperken.{0,120}raad het nooit aan.{0,40}vraag nooit hoe je verder moet gaan met de omvang') ''
Test-That 'EXP-19 a part that cannot be finished is named as open in the report, and the check is never called complete' ($skill -match '(?is)kun je een deel niet afmaken: noem elk niet nagekeken deel als open in het rapport, en zeg nooit dat de controle compleet is') ''
Test-That 'EXP-19 the Expert closes a Document with nagekeken; the script refuses while a check is open, reopens it on a change, and the Excel names every open part as NIET NAGEKEKEN, on top' ($skill -match '(?s)`nagekeken -Vingerafdruk' -and $skill -match 'Het script weigert zolang er nog iets openstaat \(een lezing die niet optelt zonder dat elk gat in een Fout of Vermoeden staat, een regel zonder post of eigen vraag, een onbeslist paar\), en noemt wat\. Een Fout telt voor .{1,2}n regel of .{1,2}n gat, met zijn pagina en zijn bedrag' -and $skill -match 'Wijzigt er iets onder een afgesloten document, dan opent het script het weer' -and $skill -match '"NIET NAGEKEKEN", bovenaan: neem dat over als open in je rapport') ''
Test-That 'EXP-19 the steps follow the order: 2 offers and totals, 3 invoices and Vorderingen (no link needed), 4 linking, and the section names the same steps' ($skill -match '(?m)^1\. Begin in de database' -and $skill -match '(?m)^2\. Offertes en totalen eerst: loop de totalen na\.' -and $skill -match '(?m)^3\. Dan de facturen en de vorderingen onderling:[^
]*dat vraagt nog geen koppeling' -and $skill -match '(?m)^4\. Koppel dan elke regel' -and $skill -match 'offertes en hun totalen \(stap 2\), dan de facturen en vorderingen \(stap 3\), dan het koppelen van regels \(stap 4\)') ''
Test-That 'EXP-19 a Document with no amounts (a plan, a photo) gets an empty reading from the Lezer, so it is read' ($skill -match 'laat de lezer een lezing zonder regels bewaren, met `-GeenBedragen` en de reden; het script weigert dat voor een document dat al regels heeft' -and $lezerText -match '"posten": \[\]' -and $lezerText -match '-GeenBedragen -Reden' -and $lezerText -match 'weigert het script de lege lezing') ''
Test-That 'TASK-51 the linking lesson is done after the offers, totals and invoices, and is never a reason to ask the user how to go on' ($skill -match 'Doe dit pas n.{1,2} de offertes, de totalen en de facturen' -and $skill -match 'Het aantal regels is nooit een reden om de gebruiker te vragen hoe je verder gaat\.' -and $skill -notmatch 'Doe dit elke run, ook als') ''
Test-That 'EXP-19 the Expert text offers no way to a scope question (no "eerst vorderingen", no "stop hier", no scope menu)' ($skill -notmatch '(?i)stop hier|alles in één keer|aanbevolen\)' -and $skill -notmatch '(?i)eerst vorderingen') ''
Test-That 'EXP-19 the Lezer reads every page and names each page it did not read, never calling a document completely read' ($lezerText -match 'Lees elk document volledig, elke pagina en elke regel; sla niets over en kies niet\.' -and $lezerText -match 'noem elke pagina die je niet las, en zeg nooit dat het document compleet gelezen is') ''
Test-That 'EXP-19 the Expert text stays at 120 lines at most' (@($skill -split "`n").Count -le 120) "$(@($skill -split "`n").Count) lines"
# The plan copy lives in the build repo only (REQUIREMENTS.md marks it); there a missing plan file still fails.
if ([IO.File]::Exists((Join-Path $repo 'REQUIREMENTS.md'))) {
    $planCopy = [IO.File]::ReadAllText((Join-Path $repo 'docs\plan\package-text\2-skill-expert.md'), [Text.Encoding]::UTF8)
    Test-That 'EXP-19 the plan copy of the Expert text has the same section' ($planCopy -match '(?is)## Altijd een volledige controle.{0,200}elke controle van elk document.{0,100}eerst de offertes en hun totalen' -and $planCopy -match 'vraag nooit hoe je verder moet gaan met de omvang' -and $planCopy -match '(?m)^2\. Offertes en totalen eerst' -and $planCopy -match '(?m)^4\. Koppel dan elke regel') ''
}
if ([IO.File]::Exists((Join-Path $repo 'REQUIREMENTS.md'))) {
    $req = [IO.File]::ReadAllText((Join-Path $repo 'REQUIREMENTS.md'), [Text.Encoding]::UTF8)
    $glossary = [IO.File]::ReadAllText((Join-Path $repo 'GLOSSARY.md'), [Text.Encoding]::UTF8)
    function Get-Req([string]$id) { $m = [regex]::Match($req, "(?m)^\| $id \|(.*)$"); if ($m.Success) { return $m.Groups[1].Value } else { return '' } }
    Test-That 'EXP-18 is written: in doubt a Vermoeden with a question, never dropped, never assumed right' ($req -match '(?m)^\| EXP-18 \|[^\r\n]*Vermoeden[^\r\n]*question[^\r\n]*never drops it') ''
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
    Test-That 'GLOSSARY: Fout has the three levels' ($glFout -match 'Zeker' -and $glFout -match 'Vermoeden' -and $glFout -match 'Vraag') $glFout
    Test-That 'GLOSSARY: Niet meegeteld is a counting state only, never the reason that something is no Fout' ($glNiet -match 'counting' -and $glNiet -match 'never') $glNiet
    $adr = Get-ChildItem (Join-Path $repo 'docs\adr') -Filter '0018-*.md' | Select-Object -First 1
    Test-That 'ADR 0018 records the decision and why' ($adr -and ([IO.File]::ReadAllText($adr.FullName, [Text.Encoding]::UTF8)) -match 'Zeker' -and ([IO.File]::ReadAllText($adr.FullName, [Text.Encoding]::UTF8)) -match 'Vermoeden' -and ([IO.File]::ReadAllText($adr.FullName, [Text.Encoding]::UTF8)) -match '(?i)why|because|reason') ''
}

# EXP-17 (TASK-38): an accented Fout text is stored and shown unchanged (ASCII-only file: the accents are made from code points).
$een = 'E' + [char]0xE9 + 'n regel ontbreekt'; $coord = 'co' + [char]0xF6 + 'rdinatie telt niet mee'
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '9', '-WatErStaat', $coord, '-Juist', $een, '-Bedrag', '100', '-Waarom', $een, '-Zekerheid', 'vermoeden', '-Tekst', $coord)
Test-That 'EXP-17 an accented Fout is stored' ($r.code -eq 0) (Show $r)
$accFout = Get-Fout (Get-FoutId $r)
Test-That 'EXP-17 waarom comes back as stored (Een with an acute e)' ($accFout.waarom -ceq $een) "got: $(@([int[]][char[]]$accFout.waarom) -join ' ')"
Test-That 'EXP-17 wat_er_staat, juiste_waarde and vraag come back as stored' ($accFout.wat_er_staat -ceq $coord -and $accFout.juiste_waarde -ceq $een -and $accFout.vraag -ceq $coord) (Show $r)

# The fault of TASK-35 (t35-r2): a caller whose command text is a UTF-8 file read as Windows-1252 hands over E + A-tilde + copyright sign (for E + e-acute + n), the
# UTF-8 bytes of the accent read one by one. The script puts the accent back before it stores anything.
$cp = [Text.Encoding]::GetEncoding(1252)
$utf8 = New-Object Text.UTF8Encoding $false
$broken = $cp.GetString($utf8.GetBytes($een)); $brokenCoord = $cp.GetString($utf8.GetBytes($coord))
Test-That 'EXP-17 the test text is really broken (A-tilde in it)' ($broken -ne $een -and $broken.Contains([string][char]0xC3)) ''
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '10', '-WatErStaat', $brokenCoord, '-Juist', $broken, '-Bedrag', '100', '-Waarom', $broken, '-Zekerheid', 'vermoeden', '-Tekst', $brokenCoord)
Test-That 'EXP-17 the call with a broken accent is accepted' ($r.code -eq 0) (Show $r)
$brokenFout = Get-Fout (Get-FoutId $r)
Test-That 'EXP-17 a broken accent from a Windows-1252 caller is stored as Een with an acute e' ($brokenFout.waarom -ceq $een -and $brokenFout.juiste_waarde -ceq $een) "got: $(@([int[]][char[]]$brokenFout.waarom) -join ' ')"
Test-That 'EXP-17 the same for wat_er_staat and the question' ($brokenFout.wat_er_staat -ceq $coord -and $brokenFout.vraag -ceq $coord) (Show $r)
# Correct texts stay as given: capital accents and the curly apostrophe are no double-encoding (no A-tilde or A-circumflex lead).
$cafe = 'CAF' + [char]0xC9 + [char]0x2019 + 'S'; $belgie = 'BELGI' + [char]0xCB + [char]0x2019 + 'S'
$plain = 'Gewone tekst met 5% en een apostrof '' en ' + [char]0xC3 + ' alleen'
$pageNo = 10
foreach ($t in @($cafe, $belgie, $plain)) {
    $pageNo++
    $r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', "$pageNo", '-WatErStaat', 'x', '-Waarom', $t)
    Test-That "EXP-17 a correct text stays as given ($(@([int[]][char[]]$t) -join ' '))" ($r.code -eq 0 -and (Get-Fout (Get-FoutId $r)).waarom -ceq $t) (Show $r)
}

# XLS-01, EXP-17: the report shows the accents as stored.
$r = Invoke-Werkmap 'excel' @('-Project', 'TS31-PRO', '-Bestand', $xlsx)
Test-That 'EXP-17 excel writes the report with the accented Fouten' ($r.code -eq 0) (Show $r)
$fcells = @(((Invoke-Ps $Lees @($xlsx, '-Json')).out | ConvertFrom-Json) | Where-Object { $_.blad -eq 'Fouten' } | ForEach-Object { $_.waarde })
Test-That 'EXP-17 the Fouten sheet shows the accented texts unchanged' (($fcells -ccontains $een) -and ($fcells -ccontains $coord) -and ($fcells -ccontains $cafe) -and ($fcells -ccontains $belgie)) ($fcells -join ' | ')

# TASK-54, EXP-18: a Zeker Fout for a Document and page that hold a Fout closed by an Afhandeling (not the script's own) is stored
# as a Vermoeden whose question names the closed Fout. The t52-r1 shape: closed 4.160,94, then a new Zeker 815,66 on the same page.
# The amounts differ on purpose; the amount and its sign do not matter. Made-up texts.
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '40', '-WatErStaat', 'extra korting op de factuur', '-Bedrag', '416094', '-Waarom', 'het totaal wijkt af', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het totaal?')
$closedId = Get-FoutId $r
$closeText = 'geen geldfout: het totaal is gelijk aan de vordering (bron: vordering-1.pdf, pagina 40)'
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $closedId, '-Afhandeling', 'geen geldfout: het totaal is gelijk aan de vordering', '-Vingerafdruk', $fpV, '-Pagina', '40'))
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '40', '-WatErStaat', 'te weinig extra korting (andere woorden)', '-Juist', '4.976,60', '-Bedrag', '81566', '-Waarom', 'ander bedrag, zelfde pagina')
$again = Get-Fout (Get-FoutId $r)
Test-That 'TASK-54 EXP-18 a Zeker Fout on the page of a closed Fout (another amount) is stored as a Vermoeden, open' ($r.code -eq 0 -and $again.zekerheid -eq 'vermoeden' -and -not $again.afhandeling -and [long]$again.bedrag_cent -eq 81566) (Show $r)
Test-That 'TASK-54 EXP-18 its question names the closed Fout and its Afhandeling, and the output says so' ($again.vraag -ceq "Fout $closedId op deze pagina is gesloten als '$closeText'. Is dit toch een fout?" -and $r.out -match "Fout $closedId " -and $r.out -match 'Vermoeden') "$($again.vraag) | $($r.out)"
$r = Invoke-Werkmap 'bevestig' @('-Fout', [string]$again.id, '-Antwoord', 'ja, het is een fout')
Test-That 'TASK-54 EXP-18 bevestig after his answer makes it Zeker' ($r.code -eq 0 -and (Get-Fout ([string]$again.id)).zekerheid -eq 'zeker') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '40', '-WatErStaat', 'zonder bedrag', '-Waarom', 'geen bedrag')
Test-That 'TASK-54 EXP-18 an amount of 0 or none does not matter: still a Vermoeden' ($r.code -eq 0 -and (Get-Fout (Get-FoutId $r)).zekerheid -eq 'vermoeden') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '41', '-WatErStaat', 'een andere pagina', '-Bedrag', '416094', '-Waarom', 'zelfde bedrag, andere pagina')
Test-That 'TASK-54 another page is unaffected: Zeker as before' ($r.code -eq 0 -and (Get-Fout (Get-FoutId $r)).zekerheid -eq 'zeker') (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '40', '-WatErStaat', 'extra korting op de factuur', '-Bedrag', '416094', '-Waarom', 'opnieuw gevonden', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het totaal?')
Test-That 'TASK-54 the very same Fout found again keeps its row and Afhandeling' ($r.code -eq 0 -and (Get-Fout $closedId).afhandeling -ceq $closeText) (Show $r)
# A Fout that the script closed itself is no decision: the verb refuses to fake that mark, so the row is closed in the database.
$r = Invoke-Werkmap 'afhandeling' @('-Fout', $closedId, '-Afhandeling', 'Gesloten door het script: nep')
Test-That 'TASK-54 the afhandeling verb refuses a text that starts like the script closing (any case)' ($r.code -eq 1 -and (Get-Fout $closedId).afhandeling -ceq $closeText) (Show $r)
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '43', '-WatErStaat', 'script gesloten', '-Bedrag', '71234', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt het?')
$sc = Get-FoutId $r
[void](& $env:ASSISTENT_SQLITE3 (Join-Path $w 'assistent.db') "UPDATE fouten SET afhandeling = 'gesloten door het script: het totaal klopt inmiddels of staat er niet meer' WHERE id = $sc;")
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV, '-Pagina', '43', '-WatErStaat', 'andere tekst zelfde pagina', '-Bedrag', '71235', '-Waarom', 'x')
Test-That 'TASK-54 a Fout closed by the script itself does not count: a Zeker Fout on its page stays Zeker' ($r.code -eq 0 -and (Get-Fout (Get-FoutId $r)).zekerheid -eq 'zeker') (Show $r)

Test-That 'TASK-54 RPL-02 the Expert text says the first option of every question is the recommendation, marked Aanbevolen, and "geen fout" goes first when that is the recommendation' ($skill -match 'eerste keuze, met het woord Aanbevolen tussen haakjes achter het label' -and $skill -match 'dan staat die eerst, nooit de fout') ''
Test-That 'TASK-54 EXP-18 the Expert text says any closed Fout on the page makes a new Zeker Fout there a Vermoeden with its question' ($skill -match 'bewaar je niet als zeker op dezelfde pagina' -and $skill -match 'het script maakt er een vermoeden van met zijn vraag') ''
Test-That 'TASK-79 RPL-02 EXP-18 the Expert text says a recommended "geen fout" names its document fact (Document and page), and a guess is never the recommended option' (
    $skill -match 'noemt ze het feit dat het bewijst: Document en pagina' -and $skill -match 'Een gok is nooit de aanbevolen keuze' -and
    $skill -match 'beveel je aan dat de fout open blijft') ''
Test-That 'TASK-79 EXP-18 RPL-02 the Expert text shows the user close with -Door gebruiker and its own close with the Document and page, and says that without a fact its close is refused' (
    $skill.Contains("afhandeling -Fout '<nummer>' -Afhandeling '<wat hij besliste>' -Door 'gebruiker'") -and
    $skill.Contains("afhandeling -Fout '<nummer>' -Afhandeling '<het feit>' -Vingerafdruk '<document>' -Pagina '<p>'") -and
    $skill -match 'Sluit jij zelf een fout, met welke woorden ook' -and $skill -match 'zonder zo een feit blijft de fout open') ''
Test-That 'TASK-80 EXP-18 the Expert text makes a Vermoeden it proves Zeker in place with bevestig -Waarom and the Document and page, never a new row, and keeps bevestig -Antwoord for the user' (
    $skill.Contains("bevestig -Fout '<nummer>' -Waarom '<het feit>' -Vingerafdruk '<document>' -Pagina '<p>'") -and $skill.Contains("bevestig -Fout '<nummer>' -Antwoord '<zijn antwoord>'") -and
    $skill -match 'nooit een nieuwe Zekere fout ernaast' -and $skill -match 'Bevestigt de gebruiker een vermoeden, bewaar zijn antwoord met `bevestig`') ''
Test-That 'TASK-54 the Expert text stays within 120 lines' (($skill -split "`n").Count -le 121) ''
if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
