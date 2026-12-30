# Tests TASK-110.13 (EXP-18, EXP-10, EXP-14, XLS-01, XLS-04): one rule, a skip is always shown. Every place where the excel step of
# scripts\assistent.ps1 (expertise plugin) leaves a Post, a line or a Document out of a check gives a question to the user (money can
# hide behind it: stored as a Fout of the level vraag) or one line on the sheet Niet nagekeken. Every value is made up; no dossier data.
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
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -Namespace TestOverslag -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestOverslag.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('overslag-test-' + [guid]::NewGuid().ToString('N'))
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
function Get-Fouten([string]$code) {
    $out = (Invoke-Werkmap 'fouten' @('-Project', $code)).out
    $spill = [regex]::Match($out, "volledige uitvoer staat in '([^']+)'")
    if ($spill.Success) { $out = [IO.File]::ReadAllText($spill.Groups[1].Value, [Text.Encoding]::UTF8) }
    return @(@($out | ConvertFrom-Json) | ForEach-Object { $_ } | Where-Object { $_.wat_er_staat -notlike 'Herlezing:*' })
}
function Invoke-Excel { return Invoke-Werkmap 'excel' @('-Project', $pc, '-Bestand', (Join-Path $w 'Rapport.xlsx')) }
function Get-Overgeslagen([string]$fp) { return @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Overgeslagen:*' -and $_.document -eq $fp }) }
# The text of the whole report (every sheet), XML-decoded: the lines are looked up as plain text.
function Read-Rapport {
    $zip = [IO.Compression.ZipFile]::OpenRead((Join-Path $w 'Rapport.xlsx'))
    try {
        $all = ''
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notlike 'xl/*.xml') { continue }
            $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
            try { $all += $sr.ReadToEnd() + "`n" } finally { $sr.Dispose() }
        }
        return [Net.WebUtility]::HtmlDecode($all)
    } finally { $zip.Dispose() }
}
# Only the part Bewust overgeslagen of the sheet Niet nagekeken (from its heading on), decoded.
function Read-Overslagdeel {
    $zip = [IO.Compression.ZipFile]::OpenRead((Join-Path $w 'Rapport.xlsx'))
    try {
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notlike 'xl/worksheets/*.xml') { continue }
            $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
            try { $t = [Net.WebUtility]::HtmlDecode($sr.ReadToEnd()) } finally { $sr.Dispose() }
            $i = $t.IndexOf('het script kijkt dit met opzet')
            if ($i -ge 0) { return $t.Substring($i) }
        }
        return ''
    } finally { $zip.Dispose() }
}
function Get-PostId([string]$fp, [string]$tekst) {
    $text = (Invoke-Werkmap 'waarden' @('-Project', $pc)).out
    $m = [regex]::Match($text, "staat in '([^']+)'")
    if ($m.Success) { $text = [IO.File]::ReadAllText($m.Groups[1].Value, [Text.Encoding]::UTF8) }
    return [string]@(@(($text | ConvertFrom-Json).documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].posten | Where-Object { $_.tekst -eq $tekst })[0].id
}
function Get-RegelId([string]$fp, [string]$tekst) {
    $text = (Invoke-Werkmap 'waarden' @('-Project', $pc)).out
    $m = [regex]::Match($text, "staat in '([^']+)'")
    if ($m.Success) { $text = [IO.File]::ReadAllText($m.Groups[1].Value, [Text.Encoding]::UTF8) }
    return [string]@(@(($text | ConvertFrom-Json).documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].vordering.regels | Where-Object { $_.tekst -eq $tekst })[0].id
}
function New-PostJson([string]$tekst, [long]$cent, [string]$extra = '') {
    $x = if ($extra) { ", $extra" } else { '' }
    return "{ `"pagina`": 1, `"tekst`": `"$tekst`", `"prijs_cent`": $cent, `"btw_bp`": 600$x }"
}
function New-Offerte([string]$fp, [string]$kopie, [string]$datum, [string[]]$posts) {
    $a = @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', $kopie); if ($datum) { $a += @('-Datum', $datum) }
    [void](Invoke-Werkmap 'document' $a)
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($posts -join ', ') ] }"
}
function New-Vordering([string]$fp, [long]$nummer, [string[]]$lines) {
    [void](Invoke-Werkmap 'document' @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', "Vorderingen\vordering-$nummer.pdf", '-Datum', '2026-03-01'))
    $regels = @($lines | ForEach-Object { $p = $_ -split '\|'; "{ `"pagina`": 1, `"tekst`": `"$($p[0])`", `"aandeel_bp`": 10000, `"bedrag_cent`": $($p[1]), `"btw_bp`": 600 }" }) -join ', '
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"vordering`": { `"project`": `"$pc`", `"nummer`": $nummer, `"datum`": `"2026-03-01`", `"regels`": [ $regels ] } }"
}

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
$pc = 'TS113-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Overslag', '-Code', $pc))

# ---- The dossier. Every Offerte below is checked by the excel step; each one hits one skip.
# A  offerte-hvac-samen: one Post HVAC 1.000,00; Vordering 1 charges it by name (S14: a charge by name, no link).
# B  offerte-hvac: Leiding 400,00 + Ketel 600,00 = 1.000,00 = the price of the Post HVAC that a Vordering charges, and its file name has
#    the word hvac: the one line HVAC is taken for the whole Offerte (S13 lump), so no Post of B is checked.
# oud / X / Y: three versions of one Offerte (2024-01-10, 02-10, 03-10); X and Y continue oud; oud is Vervangen by X; Vordering 2 charges
#    Afw een through the chain. X Post "Afw twee x" is never charged and Y holds the newer version of it: skipped as the older version (S13).
# R  offerte-recent: signed 2 months ago: not asked yet (S13 12 months). D  offerte-dateloos: no date (S13). Z  offerte-alleen: no Vordering
#    charges any Post of it (S13).
# F  factuur-1, P  prijsvergelijking-keuken, M  meetstaat-dak: the type comes from the copy name (S4, S29, A3): not checked as an Offerte.
# O  offerte-opties: an option Post "Plinten" 320,00, not counted, no Vordering bills it (S22).
# K  offerte-korting: a Post with a korting (S34), and a Post with no number in its quantity (S34).
$fpA = 'a1' * 32; $fpB = 'a2' * 32; $fpO0 = 'a3' * 32; $fpX = 'a4' * 32; $fpY = 'a5' * 32
$fpR = 'a6' * 32; $fpD = 'a7' * 32; $fpZ = 'a8' * 32; $fpF = 'a9' * 32; $fpP = 'aa' * 32; $fpM = 'ab' * 32; $fpOp = 'ac' * 32; $fpK = 'ad' * 32
$fpF2 = 'ae' * 32; $fpF3 = 'af' * 32; $fpMo = 'b3' * 32
$fpV1 = 'b1' * 32; $fpV2 = 'b2' * 32
$recent = (Get-Date).AddMonths(-2).ToString('yyyy-MM-dd')
$setup = @()
$setup += New-Offerte $fpA 'Offertes\offerte-hvac-samen.pdf' '2020-01-10' @((New-PostJson 'HVAC' 100000))
$setup += New-Offerte $fpB 'Offertes\offerte-hvac.pdf' '2020-01-10' @((New-PostJson 'Leiding' 40000), (New-PostJson 'Ketel' 60000))
$setup += New-Offerte $fpO0 'Offertes\offerte-afw-oud.pdf' '2024-01-10' @((New-PostJson 'Afw een' 10000), (New-PostJson 'Afw twee' 20000))
$setup += New-Offerte $fpX 'Offertes\offerte-afw-x.pdf' '2024-02-10' @((New-PostJson 'Afw een x' 10000), (New-PostJson 'Afw twee x' 20000))
$setup += New-Offerte $fpY 'Offertes\offerte-afw-y.pdf' '2024-03-10' @((New-PostJson 'Afw een y' 10000), (New-PostJson 'Afw twee y' 20000))
$setup += New-Offerte $fpR 'Offertes\offerte-recent.pdf' $recent @((New-PostJson 'Recent werk' 5000))
$setup += New-Offerte $fpD 'Offertes\offerte-dateloos.pdf' '' @((New-PostJson 'Dateloos werk' 7000))
$setup += New-Offerte $fpZ 'Offertes\offerte-alleen.pdf' '2024-01-10' @((New-PostJson 'Alleen werk' 9000))
$setup += New-Offerte $fpF 'Offertes\factuur-1.pdf' '2025-01-10' @((New-PostJson 'Factuurwerk' 11000))
$setup += New-Offerte $fpMo 'Offertes\meetstaat-oud.pdf' '2024-01-10' @((New-PostJson 'Oude meet' 1000))
$setup += New-Offerte $fpF2 'Offertes\factuur-2.pdf' '2025-01-10' @((New-PostJson 'Factuurwerk twee' 12000))
$setup += New-Offerte $fpF3 'Offertes\factuur-3.pdf' '2025-01-10' @((New-PostJson 'Factuurwerk drie' 13000))
$setup += New-Offerte $fpP 'Offertes\prijsvergelijking-keuken.pdf' '2024-01-10' @((New-PostJson 'Keuken a' 20000))
$setup += New-Offerte $fpM 'Offertes\meetstaat-dak.pdf' '2024-01-10' @((New-PostJson 'Dak meet' 3000))
$setup += New-Offerte $fpOp 'Offertes\offerte-opties.pdf' '2024-01-10' @((New-PostJson 'Hoofdwerk' 100000), (New-PostJson 'Plinten' 32000 '"meegeteld": false, "waarom_niet": "optie"'))
$setup += New-Offerte $fpK 'Offertes\offerte-korting.pdf' '2024-01-10' @(
    (New-PostJson 'Dakwerk' 40000 '"hoeveelheid": "10 m2", "eenheidsprijs_cent": 4500, "korting_bp": 1000'),
    (New-PostJson 'Forfaitwerk' 8000 '"hoeveelheid": "forfait", "eenheidsprijs_cent": 8000'),
    (New-PostJson 'Aftrekwerk' 5000 '"hoeveelheid": "-1,00 SOG", "eenheidsprijs_cent": 5000'))
$setup += New-Vordering $fpV1 1 @('HVAC|100000', 'Recent werk|5000', 'Dateloos werk|7000')
$setup += New-Vordering $fpV2 2 @('Afw lijn|10000')
Test-That 'setup: every Document is stored' (@($setup | Where-Object { $_.code -ne 0 }).Count -eq 0) (($setup | Where-Object { $_.code -ne 0 } | ForEach-Object { Show $_ }) -join ' | ')
$rl = @(
    (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpX 'Afw een x'), '-Post', (Get-PostId $fpO0 'Afw een'), '-Door', 'Claude')),
    (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpX 'Afw twee x'), '-Post', (Get-PostId $fpO0 'Afw twee'), '-Door', 'Claude')),
    (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpY 'Afw een y'), '-Post', (Get-PostId $fpO0 'Afw een'), '-Door', 'Claude')),
    (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpY 'Afw twee y'), '-Post', (Get-PostId $fpO0 'Afw twee'), '-Door', 'Claude')),
    (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-RegelId $fpV2 'Afw lijn'), '-Post', (Get-PostId $fpO0 'Afw een'), '-Door', 'Claude')),
    (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpO0, '-Nieuw', $fpX)),
    (Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpMo, '-Nieuw', $fpM)))
Test-That 'setup: the links and the Vervangen mark are stored' (@($rl | Where-Object { $_.code -ne 0 }).Count -eq 0) (($rl | Where-Object { $_.code -ne 0 } | ForEach-Object { Show $_ }) -join ' | ')

$r = Invoke-Excel
Test-That 'setup: excel runs' ($r.code -eq 0) (Show $r)
$text = Read-Rapport
$skip = Read-Overslagdeel

# ---- AC1, row 9: a skip where money can hide is a question to the user (the list of questions), one per Document and kind
$lump = @(Get-Overgeslagen $fpB | Where-Object { $_.wat_er_staat -like 'Overgeslagen: samenvattende regel*' })
Test-That 'TASK-110.13 AC1 S13 lump: the Offerte taken for one lump line is a question of the level vraag, with no amount (the money stands in the text)' (
    $lump.Count -eq 1 -and $lump[0].zekerheid -eq 'vraag' -and $null -eq $lump[0].bedrag_cent -and $lump[0].vraag -match 'HVAC' -and $lump[0].vraag -match 'beantwoord') ($lump | ConvertTo-Json -Compress)
$name = @(Get-Overgeslagen $fpA | Where-Object { $_.wat_er_staat -like 'Overgeslagen: aanrekening op naam*' })
Test-That 'TASK-110.13 AC1 S14 name charge: a Post charged by its name alone is a question of the level vraag, with no amount, and its text names the price (1000,00)' (
    $name.Count -eq 1 -and $name[0].zekerheid -eq 'vraag' -and $null -eq $name[0].bedrag_cent -and $name[0].vraag -match 'HVAC' -and $name[0].vraag -match '1000,00') ($name | ConvertTo-Json -Compress)
Test-That 'TASK-110.13 AC1 the excel answer names the questions' ($r.out -match 'Overgeslagen: \d+ vragen? aan de gebruiker') (Show $r)

# ---- AC1, rows 9, 10, 13: a skip where no money is named is one line on the sheet Niet nagekeken (the sheet of XLS-01)
Test-That 'TASK-110.13 XLS-01 the sheet Niet nagekeken exists and holds a part Bewust overgeslagen' ($text -match 'Niet nagekeken' -and $text -match 'Bewust overgeslagen') ''
Test-That 'TASK-110.13 AC1 S13 older version: the older Post of an Offerte version is a line (Afw twee x)' ($skip -match 'Afw twee x \(200,00\): niet aangerekend, de nieuwere versie staat in ''offerte-afw-y\.pdf''') ''
Test-That 'TASK-110.13 AC1 S13 12 months: an Offerte that is not 12 months old is a line' ($text -match 'nog geen 12 maanden' -and $text -match 'offerte-recent') ''
Test-That 'TASK-110.13 AC1 S13 no date: an Offerte with no date that a Vordering charges is a line' ($text -match 'zonder datum' -and $text -match 'offerte-dateloos') ''
Test-That 'TASK-110.13 AC1 S13 no charge: an Offerte that no Vordering charges is a line' ($text -match 'geen Vordering rekent' -and $text -match 'offerte-alleen') ''
Test-That 'TASK-110.13 AC1 S4, S29, A3 type by copy name: a Factuur, a price comparison and a meetstaat are a line each' (
    $text -match 'type naar bestandsnaam' -and $text -match 'factuur-1' -and $text -match 'prijsvergelijking-keuken' -and $text -match 'meetstaat-dak') ''
# TASK-110.20 (EXP-10, EXP-18, EXP-21): S22 and S34 are no skip any more: a question or a Vermoeden with its amount.
$plin = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*Plinten*' })
Test-That 'TASK-110.20 AC1 S22 option words: an option Post that no Vordering bills is a question (vraag) with its price (Plinten 320,00) and no skip line' (
    $plin.Count -eq 1 -and $plin[0].zekerheid -eq 'vraag' -and $plin[0].bedrag_cent -eq 32000 -and $skip -notmatch 'Plinten') ($plin | ConvertTo-Json -Compress)
$dak = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Hoeveelheid maal eenheidsprijs wijkt af:*Dakwerk*' })
Test-That 'TASK-110.20 AC3 S34 korting: a Post with a korting is checked, no skip line: Dakwerk 10 m2 x 45,00 printed 400,00 at 10% korting is a Vermoeden of 5,00' (
    $dak.Count -eq 1 -and $dak[0].zekerheid -eq 'vermoeden' -and $dak[0].bedrag_cent -eq 500 -and $text -notmatch 'met korting, hoeveelheid maal eenheidsprijs niet nagekeken') ($dak | ConvertTo-Json -Compress)
Test-That 'TASK-110.13 AC1 S34 quantity: a Post with no number in its quantity is a line (Forfaitwerk)' ($skip -match 'Forfaitwerk \(80,00\): hoeveelheid ''forfait'' heeft geen getal of is 0, hoeveelheid maal eenheidsprijs niet nagekeken') ''
Test-That 'TASK-110.13 AC1 L6, L7, S31 not counted: the Niet meegeteld lines have their line in Overzicht (XLS-04)' ($text -match 'regels niet meegeteld, zie Posten') ''
Test-That 'TASK-110.13 AC1 the excel answer names the skip lines' ($r.out -match 'Bewust overgeslagen: \d+ regel') (Show $r)

# ---- Round 1 of the review: grouped lines, no Vervangen Document, a negative quantity, and name questions only where the check looks
Test-That 'TASK-110.13 identical lines are ONE line with a count: three Facturen are one line naming all three' (
    ([regex]::Matches($skip, 'naar de naam van de kopie een Factuur')).Count -eq 1 -and $skip -match '3 Documenten: factuur-1\.pdf, factuur-2\.pdf, factuur-3\.pdf') ''
Test-That 'TASK-110.13 a Vervangen Document (meetstaat-oud) gets no type line' ($skip -notmatch 'meetstaat-oud') ''
Test-That 'TASK-110.13 a negative quantity has its own reason, not "geen getal of is 0"' ($skip -match 'Aftrekwerk \(50,00\): hoeveelheid ''-1,00 SOG'' is negatief \(een aftrek of terugname\)') ''
Test-That 'TASK-110.13 a name charge is no question on an Offerte under 12 months, one with no date, a Factuur or a meetstaat' (
    @(Get-Overgeslagen $fpR).Count -eq 0 -and @(Get-Overgeslagen $fpD).Count -eq 0 -and @(Get-Overgeslagen $fpF).Count -eq 0 -and @(Get-Overgeslagen $fpM).Count -eq 0) ((Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Overgeslagen:*' } | ForEach-Object { $_.wat_er_staat }) -join ' | ')

# ---- Run again: no second question; the question closes when the skip is gone
$r2 = Invoke-Excel
Test-That 'TASK-110.13 run again stores no second question for the same skip' ($r2.code -eq 0 -and @(Get-Overgeslagen $fpB).Count -eq 1 -and @(Get-Overgeslagen $fpA).Count -eq 1) "$(Show $r2) $(Get-Overgeslagen $fpB | ConvertTo-Json -Compress)"
# ---- A yes leaves the amount alone and a Post that joins the skip later is asked again
# The user says ja to the name question of A: the row becomes Zeker but takes no amount (the Expert stores the real Fout with its own amount).
$qa = @(Get-Overgeslagen $fpA)[0]
$ra = Invoke-Werkmap 'beantwoord' @('-Fout', [string]$qa.id, '-Antwoord', 'ja')
$qa2 = @(Get-Overgeslagen $fpA)[0]
Test-That 'TASK-110.13 a ja on a skip question stores no amount: the whole price is never made a Zeker Fout' ($ra.code -eq 0 -and $qa2.zekerheid -eq 'zeker' -and $null -eq $qa2.bedrag_cent) "$(Show $ra) $($qa2 | ConvertTo-Json -Compress)"
# A second Post of A is charged by name too: a new item list, so a new question; the answered row stays.
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpA`", `"posten`": [ $(New-PostJson 'HVAC' 100000), $(New-PostJson 'Isolatie' 25000) ] }")
[void](New-Vordering $fpV1 1 @('HVAC|100000', 'Recent werk|5000', 'Dateloos werk|7000', 'Isolatie|25000'))
$rk = Invoke-Excel
$rows = @(Get-Overgeslagen $fpA | Where-Object { $_.wat_er_staat -like 'Overgeslagen: aanrekening op naam*' })
$fresh = @($rows | Where-Object { $_.vraag -match 'Isolatie' -and -not $_.antwoord })
Test-That 'TASK-110.13 a Post that joins the skip later is asked again: a new open question next to the answered one' (
    $rk.code -eq 0 -and $rows.Count -eq 2 -and $fresh.Count -eq 1 -and $null -eq $fresh[0].bedrag_cent -and @($rows | Where-Object { $_.antwoord }).Count -eq 1) "$(Show $rk) $($rows | ConvertTo-Json -Compress)"

$rv = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpB, '-Nieuw', $fpA)
$r3 = Invoke-Excel
$gone = @(Get-Overgeslagen $fpB)
Test-That 'TASK-110.13 a question whose skip is gone (the Offerte is Vervangen) is closed by the script, the row stays' (
    $rv.code -eq 0 -and $r3.code -eq 0 -and $gone.Count -eq 1 -and $gone[0].afhandeling -match '^gesloten door het script') "$(Show $rv) $($gone | ConvertTo-Json -Compress)"

# ---- AC2: no skip path left without a row. The skip points are listed here; each must call Add-Overslag, and each kind must be known.
$src = [IO.File]::ReadAllText($Script, [Text.Encoding]::UTF8)
function Get-Body([string]$fn) {
    $m = [regex]::Match($src, "(?ms)^function $([regex]::Escape($fn))\b.*?(?=^function |\z)")
    return $m.Value
}
$skipFunctions = @{
    'Get-NooitLijst' = @('samenvattende regel', 'oudere versie')
    'Save-NooitAangerekendProject' = @('nog geen 12 maanden', 'zonder datum', 'geen Vordering rekent')
    'Add-NaamAanrekeningen' = @('aanrekening op naam')
    'Get-NooitOffertes' = @('type naar bestandsnaam')
    'Get-DocChecks' = @('type naar bestandsnaam')
    'Get-AantalPrijsAfwijkingen' = @('hoeveelheid')
}
foreach ($fn in $skipFunctions.Keys) {
    $body = Get-Body $fn
    foreach ($soort in $skipFunctions[$fn]) {
        Test-That "TASK-110.13 AC2 $fn records the skip '$soort'" ($body.Length -gt 0 -and $body -match "Add-Overslag '$([regex]::Escape($soort))'") ''
    }
}
$known = @($skipFunctions.Values | ForEach-Object { $_ }) | Sort-Object -Unique
$used = @([regex]::Matches($src, "Add-Overslag '([^']+)'") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
Test-That 'TASK-110.13 AC2 every kind of skip that the script records is in the list above (a new skip needs a line here)' (@($used | Where-Object { $known -notcontains $_ }).Count -eq 0) ($used -join ', ')

Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
"----"
if ($fail -gt 0) { "$fail FAILED"; exit 1 }
"all passed"
exit 0
