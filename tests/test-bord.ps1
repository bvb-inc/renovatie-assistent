# Tests the Bord of a Project (TAK-01 to TAK-03, STA-04) and the Expert's open questions (EXP-02, EXP-12) at seam S2:
# scripts\assistent.ps1 of the expertise plugin on a made-up work folder, and the write script of the basis plugin for
# the move of a Klaar Taak. Every value here is made up; no dossier data. Windows PowerShell 5.1 compatible; ASCII only.
# sqlite3.exe: the pinned official tool, found through ASSISTENT_SQLITE3 (default: the test data tools folder).
param([string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1'),
      [string]$Schrijf = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\scripts\schrijf.ps1'))
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) {
    "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3 to the pinned sqlite3.exe (see plugins\assistent-expertise\sqlite3.json)"
    exit 1
}
Add-Type -Namespace TestBord -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestBord.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('bord-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
[void][IO.Directory]::CreateDirectory($w)

function Invoke-File([string]$file, [string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$file`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode }
}
function Invoke-Werkmap([string]$verb, [string[]]$rest = @()) { return Invoke-File $Script (@($verb, '-Werkmap', $w) + $rest) }
function Show([hashtable]$r) { return "code=$($r.code) out=$($r.out) err=$($r.err)" }
function Read-Json([hashtable]$r) { try { return @(($r.out | ConvertFrom-Json) | ForEach-Object { $_ }) } catch { return @() } }
$utf8 = New-Object Text.UTF8Encoding $false
$today = (Get-Date).Date
function Get-Day([int]$daysAgo) { return $today.AddDays(-$daysAgo).ToString('yyyy-MM-dd') }

# A Taak file as the project rules describe it: Backlog.md front matter, then Eisen, Notities and Resultaat.
function New-Taak([string]$folder, [string]$file, [string]$title, [string]$status, [string]$sinds, [string[]]$eisen = @('- [ ] #1 Elke regel heeft een Post')) {
    [void][IO.Directory]::CreateDirectory($folder)
    $text = "---`r`nid: $($file.Split(' ')[0])`r`ntitle: $title`r`nstatus: $status`r`nsinds: '$sinds'`r`n---`r`n`r`n## Eisen`r`n" +
        (($eisen) -join "`r`n") + "`r`n`r`n## Notities`r`n- $sinds gestart`r`n`r`n## Resultaat`r`n"
    [IO.File]::WriteAllText((Join-Path $folder $file), $text, $utf8)
}

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant Bord')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing Proefhoek', '-Code', 'PH7-TES'))
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Tuinhuis Proefveld', '-Code', 'PV2-TES'))
$map = Join-Path $w 'klanten\Testklant Bord\Verbouwing Proefhoek'
$map2 = Join-Path $w 'klanten\Testklant Bord\Tuinhuis Proefveld'

# ---- TAK-01: the Bord is backlog\ in the project folder; projectgegevens names that folder
$g = (Invoke-Werkmap 'projectgegevens' @('-Code', 'PH7-TES')).out | ConvertFrom-Json
Test-That 'TAK-01 projectgegevens gives the project folder and its Bord folder' ($g.map -eq $map -and $g.bord -eq (Join-Path $map 'backlog')) "$($g | ConvertTo-Json -Compress)"

# ---- TAK-01, STA-04: taken reads each Taak file: title, Taakstatus, Sinds and Eisen; Klaar ones in completed\ are not open
$bord = Join-Path $map 'backlog'
New-Taak $bord 'taak-1 - Vordering-3-nakijken.md' 'Vordering 3 nakijken' 'Open' (Get-Day 1) @('- [x] #1 Elke regel heeft een Post', '- [ ] #2 Het Excel is nieuw')
New-Taak $bord 'taak-2 - Antwoord-op-koppeling.md' 'Antwoord op een koppeling' 'Wacht op de gebruiker' (Get-Day 3)
New-Taak $bord 'taak-3 - Meetstaat-van-de-aannemer.md' 'Meetstaat van de aannemer' 'Wacht op Testbouw Vermeulen' (Get-Day 20)
New-Taak $bord 'taak-4 - Offerte-van-de-schilder.md' 'Offerte van de schilder' 'Wacht op Testverf Claes' (Get-Day 14)
New-Taak $bord 'taak-5 - Tuinpad-later.md' 'Tuinpad later' 'Geparkeerd' (Get-Day 40)
New-Taak (Join-Path $bord 'completed') 'taak-6 - Offerte-nakijken.md' 'Offerte nakijken' 'Klaar' (Get-Day 9)
[IO.File]::WriteAllText((Join-Path $bord 'notitie.txt'), 'geen taak', $utf8)
$r = Invoke-Werkmap 'taken' @('-Project', 'PH7-TES')
$t = Read-Json $r
function Get-Taak($list, [string]$title) { return @($list | Where-Object { $_.titel -eq $title })[0] }
Test-That 'STA-04 taken lists the open Taken of the Project, not the Klaar ones in completed\ nor other files' ($r.code -eq 0 -and $t.Count -eq 5 -and -not (Get-Taak $t 'Offerte nakijken')) (Show $r)
$one = Get-Taak $t 'Vordering 3 nakijken'
Test-That 'TAK-01 each Taak: its Taakstatus, Sinds and file' ($one.status -eq 'Open' -and $one.sinds -eq (Get-Day 1) -and $one.bestand -eq (Join-Path $bord 'taak-1 - Vordering-3-nakijken.md')) (Show $r)
Test-That 'TAK-01 each Taakstatus is read as written' ((Get-Taak $t 'Antwoord op een koppeling').status -eq 'Wacht op de gebruiker' -and
    (Get-Taak $t 'Meetstaat van de aannemer').status -eq 'Wacht op Testbouw Vermeulen' -and (Get-Taak $t 'Tuinpad later').status -eq 'Geparkeerd') (Show $r)
Test-That 'TAK-03 taken gives the Eisen with met or not met, so Klaar waits for all of them' (@($one.eisen).Count -eq 2 -and @($one.eisen)[0].gehaald -eq $true -and
    @($one.eisen)[1].gehaald -eq $false -and $one.eisen_gehaald -eq $false) (Show $r)
Test-That 'TAK-01 the sections Eisen, Notities and Resultaat are found' ($one.secties -contains 'Eisen' -and $one.secties -contains 'Notities' -and $one.secties -contains 'Resultaat') (Show $r)
$r = Invoke-Werkmap 'taken' @('-Project', 'PV2-TES')
Test-That 'STA-04 a Project without a Bord has no open Taken (an empty list)' ($r.code -eq 0 -and $r.out.Trim() -eq '[]') (Show $r)
$r = Invoke-Werkmap 'taken' @('-Project', 'GEEN-TES')
Test-That 'STA-04 taken of an unknown Project is refused with one Dutch line' ($r.code -eq 1 -and $r.out -match '^Niet gedaan') (Show $r)

# A Taak file the user broke by hand (no front matter): still listed, with status onbekend, so no work is lost.
[IO.File]::WriteAllText((Join-Path $bord 'taak-7 - Kapot.md'), "Iets zonder kop`r`n", $utf8)
$t = Read-Json (Invoke-Werkmap 'taken' @('-Project', 'PH7-TES'))
$broken = @($t | Where-Object { $_.bestand -like '*taak-7*' })[0]
Test-That 'TAK-01 a Taak file without front matter is listed as onbekend, with its file name as title' ($broken.status -eq 'onbekend' -and $broken.titel -eq 'taak-7 - Kapot') "$($t | ConvertTo-Json -Compress -Depth 4)"

# ---- TAK-02: Vandaag, computed from the files only when asked: Wacht op de gebruiker, plus a wait on someone else
# older than 14 days; never Geparkeerd, Open or Klaar; across every Project, or one Project
New-Taak (Join-Path $map2 'backlog') 'taak-1 - Prijs-tuinhuis.md' 'Prijs tuinhuis kiezen' 'Wacht op de gebruiker' (Get-Day 2)
$r = Invoke-Werkmap 'vandaag'
$v = Read-Json $r
$titles = @($v | ForEach-Object { $_.titel })
Test-That 'TAK-02 vandaag: every Wacht op de gebruiker, of every Project' ($r.code -eq 0 -and $titles -contains 'Antwoord op een koppeling' -and $titles -contains 'Prijs tuinhuis kiezen') (Show $r)
Test-That 'TAK-02 vandaag: a wait on someone else of 20 days is in' ($titles -contains 'Meetstaat van de aannemer') (Show $r)
Test-That 'TAK-02 vandaag: a wait on someone else of exactly 14 days is not' ($titles -notcontains 'Offerte van de schilder') (Show $r)
Test-That 'TAK-02 vandaag: no Geparkeerd, no Open, no Klaar' ($titles -notcontains 'Tuinpad later' -and $titles -notcontains 'Vordering 3 nakijken' -and $titles -notcontains 'Offerte nakijken') (Show $r)
Test-That 'TAK-02 vandaag: each line names its Project and the days it waits' ((@($v | Where-Object { $_.titel -eq 'Meetstaat van de aannemer' })[0].project -eq 'PH7-TES') -and
    (@($v | Where-Object { $_.titel -eq 'Meetstaat van de aannemer' })[0].dagen -eq 20)) (Show $r)
$r = Invoke-Werkmap 'vandaag' @('-Project', 'PV2-TES')
Test-That 'TAK-02 vandaag -Project: only that Project' ($r.code -eq 0 -and @(Read-Json $r).Count -eq 1 -and @(Read-Json $r)[0].titel -eq 'Prijs tuinhuis kiezen') (Show $r)
$broken = @($v | Where-Object { $_.status -eq 'onbekend' })
Test-That 'TAK-02 vandaag lists a Taak whose status cannot be read (onbekend), so no work is lost' ($broken.Count -eq 1 -and $broken[0].titel -eq 'taak-7 - Kapot') (Show $r)

# Review 1: one Bord that cannot be read (a link) skips only that Project, with one line about it; the rest is listed.
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Kapot Bord', '-Code', 'KB3-TES'))
$elders = Join-Path $base 'elders'
[void][IO.Directory]::CreateDirectory($elders)
New-Item -ItemType Junction -Path (Join-Path $w 'klanten\Testklant Bord\Kapot Bord\backlog') -Value $elders | Out-Null
$r = Invoke-Werkmap 'vandaag'
$v = Read-Json $r
$skip = @($v | Where-Object { $_.project -eq 'KB3-TES' })
Test-That 'TAK-02 vandaag: a Bord through a link is skipped with one line; the other Projects are still listed' ($r.code -eq 0 -and $skip.Count -eq 1 -and
    $skip[0].probleem -match 'Bord' -and @($v | Where-Object { $_.titel -eq 'Prijs tuinhuis kiezen' }).Count -eq 1) (Show $r)
$r = Invoke-Werkmap 'taken' @('-Project', 'KB3-TES')
Test-That 'STA-04 taken of that one Project is refused with one Dutch line' ($r.code -eq 1 -and $r.out -match '^Niet gedaan') (Show $r)
[IO.Directory]::Delete((Join-Path $w 'klanten\Testklant Bord\Kapot Bord\backlog'))

# Review 1: Taken in natural order (taak-2 before taak-10); a quoted title as YAML reads it ('' is one ').
New-Taak $bord 'taak-10 - Tien.md' "'Taak van de vennoot''s werf'" 'Open' (Get-Day 1)
[IO.File]::WriteAllText((Join-Path $bord 'taak-11 - Elf.md'), "---`r`ntitle: Dak' goot`r`nstatus: `"Open`"`r`n---`r`n", $utf8)
$t = Read-Json (Invoke-Werkmap 'taken' @('-Project', 'PH7-TES'))
$names = @($t | ForEach-Object { [IO.Path]::GetFileName($_.bestand) })
Test-That 'STA-04 taken in natural order: taak-2 before taak-10' ([array]::IndexOf($names, 'taak-2 - Antwoord-op-koppeling.md') -lt [array]::IndexOf($names, 'taak-10 - Tien.md') -and
    [array]::IndexOf($names, 'taak-10 - Tien.md') -lt [array]::IndexOf($names, 'taak-11 - Elf.md')) ($names -join ', ')
Test-That "TAK-01 a single-quoted title keeps its doubled quote as one; an unquoted ' stays" ((Get-Taak $t "Taak van de vennoot's werf") -and (Get-Taak $t "Dak' goot").status -eq 'Open') "$($t | ConvertTo-Json -Compress -Depth 4)"
foreach ($n in @('taak-10 - Tien.md', 'taak-11 - Elf.md')) { [IO.File]::Delete((Join-Path $bord $n)) }
# Every file and folder of the work folder with the fingerprint of each file (a folder's own time changes when
# sqlite3 makes and removes its journal for a read, so it does not count).
function Get-State { return @(Get-ChildItem -LiteralPath $w -Recurse -Force | Sort-Object FullName | ForEach-Object {
    $_.FullName + '|' + $(if ($_.PSIsContainer) { 'map' } else { (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash }) }) -join "`n" }
$before = Get-State
[void](Invoke-Werkmap 'vandaag')
$after = Get-State
Test-That 'TAK-02 vandaag is never stored: the work folder is the same after it' ($before -eq $after)
$r = Invoke-Werkmap 'start'
Test-That 'TAK-02 the start check does not compute vandaag' ($r.out -notmatch 'Wacht op|Antwoord op een koppeling') (Show $r)

# ---- TAK-03: a Klaar Taak moves to backlog\completed\ through the write script; then it is no open Taak
$from = Join-Path $bord 'taak-1 - Vordering-3-nakijken.md'
$to = Join-Path $bord 'completed\taak-1 - Vordering-3-nakijken.md'
$r = Invoke-File $Schrijf @('-Werkmap', $w, 'verplaats', $from, $to)
$t = Read-Json (Invoke-Werkmap 'taken' @('-Project', 'PH7-TES'))
Test-That 'TAK-03 the write script moves a Klaar Taak into backlog\completed\' ($r.code -eq 0 -and [IO.File]::Exists($to) -and -not [IO.File]::Exists($from)) (Show $r)
Test-That 'TAK-03 a moved Taak is no longer open' (-not (Get-Taak $t 'Vordering 3 nakijken')) "$($t | ConvertTo-Json -Compress -Depth 4)"

# ---- EXP-02, EXP-12: a question of the Expert is stored, asked once, and shows in the Excel file as "open vraag";
# "weet niet" closes it and the line stays "zonder post". Made up: an Offerte with 2 Posten, a Vordering with 2 lines.
$lees = Join-Path $PSScriptRoot '..\plugins\assistent-basis\scripts\lees.ps1'
$fpO = 'a1' * 32; $fpV = 'b2' * 32
foreach ($fp in @($fpO, $fpV)) { [void](Invoke-Werkmap 'document' @('-Project', 'PH7-TES', '-Vingerafdruk', $fp)) }
function Save-Json([string]$name, [string]$json) {
    $path = Join-Path $base $name
    [IO.File]::WriteAllText($path, $json, $utf8)
    return Invoke-Werkmap 'opslaan' @('-Bestand', $path)
}
[void](Save-Json 'o.json' "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Tegels badkamer`", `"prijs_cent`": 100000 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Tegels keuken`", `"prijs_cent`": 80000 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 180000 } ] }")
[void](Save-Json 'v.json' "{ `"vingerafdruk`": `"$fpV`", `"vordering`": { `"project`": `"PH7-TES`", `"nummer`": 1, `"regels`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Tegels badkamer`", `"aandeel_bp`": 5000, `"bedrag_cent`": 50000 }, { `"pagina`": 2, `"nummer`": `"9`", `"tekst`": `"Tegelwerk`", `"aandeel_bp`": 5000, `"bedrag_cent`": 40000 } ] }, `"totalen`": [ { `"pagina`": 2, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 90000 } ] }")
$waarden = (Invoke-Werkmap 'waarden' @('-Project', 'PH7-TES')).out | ConvertFrom-Json
$regels = @(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fpV })[0].vordering.regels)
$postenO = @(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fpO })[0].posten)
$unclear = @($regels | Where-Object { $_.tekst -eq 'Tegelwerk' })[0].id
$q = 'Regel 9 Tegelwerk (Vordering 1, pagina 2, 400,00): bij welke Post hoort ze? 1 Tegels badkamer / 2 Tegels keuken / nieuwe post / weet niet'
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tabel', 'vorderingsregels', '-Rij', [string]$unclear, '-Bedrag', '40000', '-Tekst', $q)
Test-That 'EXP-12 vraag stores a question of the Expert on a line' ($r.code -eq 0 -and $r.out -match '^Vraag \d+ opgeslagen') (Show $r)
$id = [regex]::Match($r.out, '^Vraag (\d+)').Groups[1].Value
$r2 = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tabel', 'vorderingsregels', '-Rij', [string]$unclear, '-Bedrag', '40000', '-Tekst', $q)
Test-That 'EXP-02 the same question again is not stored twice' ($r2.code -eq 0 -and $r2.out -match "^Vraag $id bestaat al") (Show $r2)
$fpVat = 'c3' * 32
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpO, '-Bedrag', '9000', '-Tekst', 'Welk btw-tarief geldt voor de Offerte? 6% / 21% / weet niet')
Test-That 'EXP-07 a question without a line (a VAT rate) is stored on its Document' ($r.code -eq 0 -and $r.out -match '^Vraag \d+ opgeslagen') (Show $r)
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpVat, '-Tekst', 'Iets?')
Test-That 'EXP-12 a question on an unknown Document is refused with one Dutch line' ($r.code -eq 1 -and $r.out -match '^Niet gedaan') (Show $r)
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpO, '-Tabel', 'vorderingsregels', '-Rij', [string]$unclear, '-Tekst', 'Iets?')
Test-That 'EXP-12 a question on a line of another Document is refused' ($r.code -eq 1 -and $r.out -match '^Niet gedaan') (Show $r)
$list = Read-Json (Invoke-Werkmap 'vragen' @('-Project', 'PH7-TES'))
$mine = @($list | Where-Object { $_.soort -eq 'expert' })
Test-That 'EXP-12 vragen lists the open questions of the Expert, the biggest amount first' ($mine.Count -eq 2 -and $mine[0].vraag -eq $q -and $mine[0].bedrag_cent -eq 40000 -and $mine[1].bedrag_cent -eq 9000) "$($list | ConvertTo-Json -Compress -Depth 5)"

$xlsx = Join-Path $w 'rapport.xlsx'
$r = Invoke-Werkmap 'excel' @('-Project', 'PH7-TES', '-Bestand', $xlsx)
$text = (Invoke-File $lees @($xlsx, '-MaxTekens', '200000')).out
Test-That 'EXP-12 Excel: a line without its Post and with an open question shows "open vraag", not as a Fout' ($r.code -eq 0 -and $text -match '(?m)^.*Tegelwerk.*zonder post.*open vraag.*$' -and $text -notmatch '(?s)Blad 5: Fouten.*Tegelwerk') (Show $r)
Test-That 'EXP-12 Excel: Overzicht names each open question' ($text -match '(?s)Blad 1: Overzicht.*Welk btw-tarief geldt.*Blad 2') (Show $r)
Test-That 'TASK-118 AC2 Overzicht row of the Expert line questions reads "Regelvragen van de Expert (geen Fout): n, waarvan k open"' ($text -match '(?s)Blad 1: Overzicht.*Regelvragen van de Expert \(geen Fout\): 2, waarvan 2 open.*Blad 2' -and $text -notmatch 'open vragen \(geen Fout') (Show $r)
$r = Invoke-Werkmap 'beantwoord' @('-Vraag', $id, '-Antwoord', 'weet niet')
$list = Read-Json (Invoke-Werkmap 'vragen' @('-Project', 'PH7-TES'))
Test-That 'EXP-02 weet niet closes the question' ($r.code -eq 0 -and @($list | Where-Object { $_.soort -eq 'expert' }).Count -eq 1) (Show $r)
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tabel', 'vorderingsregels', '-Rij', [string]$unclear, '-Bedrag', '40000', '-Tekst', $q)
Test-That 'EXP-02 an answered question is never asked again: the script gives the answer' ($r.code -eq 1 -and $r.out -match 'al beantwoord' -and $r.out -match 'weet niet') (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', 'PH7-TES', '-Bestand', $xlsx))
$text = (Invoke-File $lees @($xlsx, '-MaxTekens', '200000')).out
Test-That 'EXP-02 Excel: after weet niet the line shows "zonder post" with the answer' ($text -match '(?m)^.*Tegelwerk.*zonder post.*weet niet.*$' -and $text -notmatch '(?m)^.*Tegelwerk.*open vraag.*$') (Show @{ code = 0; out = $text; err = '' })
Test-That 'TASK-118 AC2 after one answer the row reads "Regelvragen van de Expert (geen Fout): 2, waarvan 1 open"' ($text -match 'Regelvragen van de Expert \(geen Fout\): 2, waarvan 1 open') (Show @{ code = 0; out = $text; err = '' })
$lastQ = @(@($list | Where-Object { $_.soort -eq 'expert' })[0].id)[0]
[void](Invoke-Werkmap 'beantwoord' @('-Vraag', [string]$lastQ, '-Antwoord', 'weet niet'))
[void](Invoke-Werkmap 'excel' @('-Project', 'PH7-TES', '-Bestand', $xlsx))
$text = (Invoke-File $lees @($xlsx, '-MaxTekens', '200000')).out
Test-That 'TASK-118 AC2 when every line question is answered the row stays, like the Zeker row: "waarvan 0 open"' ($text -match 'Regelvragen van de Expert \(geen Fout\): 2, waarvan 0 open') (Show @{ code = 0; out = $text; err = '' })
[void](& $env:ASSISTENT_SQLITE3 (Join-Path $w 'assistent.db') "UPDATE vragen SET antwoord = NULL WHERE id = $lastQ;")
$r = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]@($regels | Where-Object { $_.tekst -eq 'Tegels badkamer' })[0].id, '-Post', [string]$postenO[0].id, '-Door', 'Claude')
[void](Invoke-Werkmap 'excel' @('-Project', 'PH7-TES', '-Bestand', $xlsx))
$text = (Invoke-File $lees @($xlsx, '-MaxTekens', '200000')).out
Test-That 'EXP-02 Excel: a linked line is no "zonder post" line' ($r.code -eq 0 -and $text -notmatch '(?m)^.*Tegels badkamer.*zonder post.*$') (Show $r)

# ---- DB-11: a database of layout 3 (its vragen table takes no expert question) is upgraded at the next verb: every
# question stays with its number and answer, and the next question of the Expert is stored under a new number.
function Invoke-Sqlite([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $env:ASSISTENT_SQLITE3, "-batch -bail `"$w\assistent.db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.WriteLine($sql); $p.StandardInput.Close()
    $o = $p.StandardOutput.ReadToEnd(); $e = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $o.Trim(); err = $e; code = $p.ExitCode }
}
$old = Invoke-Sqlite @"
PRAGMA foreign_keys = OFF;
BEGIN;
CREATE TABLE vragen_oud (id INTEGER PRIMARY KEY AUTOINCREMENT,
  soort TEXT NOT NULL CHECK (soort IN ('correctie', 'koppeling', 'andere waarde', 'verschillend', 'akkoord')),
  document_id INTEGER NOT NULL REFERENCES documenten (id), correctie_id INTEGER REFERENCES correcties (id),
  gegevens TEXT NOT NULL, gesteld_op TEXT NOT NULL, antwoord TEXT, beantwoord_op TEXT) STRICT;
INSERT INTO vragen_oud SELECT id, 'koppeling', document_id, correctie_id, gegevens, gesteld_op, antwoord, beantwoord_op FROM vragen;
DROP TABLE vragen;
ALTER TABLE vragen_oud RENAME TO vragen;
CREATE INDEX vragen_open ON vragen (id) WHERE antwoord IS NULL;
PRAGMA user_version = 3;
COMMIT;
SELECT group_concat(id || ':' || coalesce(antwoord, '-'), ',') FROM vragen;
"@
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpO, '-Tekst', 'Is de Offerte de laatste versie? ja / nee / weet niet')
$after = Invoke-Sqlite "SELECT (SELECT user_version FROM pragma_user_version) || '|' || (SELECT group_concat(id || ':' || coalesce(antwoord, '-'), ',') FROM (SELECT * FROM vragen WHERE id <= 2 ORDER BY id)) || '|' || (SELECT max(id) FROM vragen) || '|' || (SELECT count(*) FROM sqlite_schema WHERE name = 'vragen_open');"
Test-That 'DB-11 a layout 3 database is upgraded at the next verb: every question stays, the new one gets a new number' ($old.code -eq 0 -and $old.out -eq '1:weet niet,2:-' -and $r.code -eq 0 -and $r.out -match '^Vraag 3 opgeslagen' -and $after.out -eq '8|1:weet niet,2:-|3|1') "old=$($old.out) $($old.err) r=$(Show $r) after=$($after.out)"

# Review 1: the same text on the same row number of another table is another question (posten and vorderingsregels
# count their rows apart). A made-up stored question on posten row <unclear> of the same Document, then the same text
# on the Vorderingsregel with that number: stored as a new one.
[void](Invoke-Sqlite "INSERT INTO vragen (soort, document_id, gegevens, gesteld_op) SELECT 'expert', id, json_object('vraag', 'Zelfde tekst?', 'tabel', 'posten', 'rij', $unclear, 'bedrag_cent', NULL), '2026-12-01' FROM documenten WHERE vingerafdruk = '$fpV';")
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tabel', 'vorderingsregels', '-Rij', [string]$unclear, '-Tekst', 'Zelfde tekst?')
Test-That 'EXP-02 the same text on the same row number of another table is a new question' ($r.code -eq 0 -and $r.out -match '^Vraag \d+ opgeslagen') (Show $r)
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tabel', 'vorderingsregels', '-Rij', [string]$unclear, '-Tekst', 'Zelfde tekst?')
Test-That 'EXP-02 ... and asked again on that table it is the same one' ($r.code -eq 0 -and $r.out -match 'bestaat al') (Show $r)

# Review 1: the biggest amount first counts the size: a minwerk of -500,00 comes before 90,00 (and in the Excel file).
[void](Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpO, '-Bedrag', '9000', '-Tekst', 'Klein bedrag: welke post?'))
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpO, '-Bedrag', '-50000', '-Tekst', 'Minwerk keuken: welke post?')
$list = @(Read-Json (Invoke-Werkmap 'vragen' @('-Project', 'PH7-TES')) | Where-Object { $_.soort -eq 'expert' -and $null -ne $_.bedrag_cent })
Test-That 'EXP-12 vragen: the biggest amount by size first (-500,00 before 90,00)' ($r.code -eq 0 -and $list.Count -ge 2 -and $list[0].bedrag_cent -eq -50000) "$($list | ConvertTo-Json -Compress -Depth 4)"
[void](Invoke-Werkmap 'excel' @('-Project', 'PH7-TES', '-Bestand', $xlsx))
$text = (Invoke-File $lees @($xlsx, '-MaxTekens', '200000')).out
Test-That 'EXP-12 Excel: the open questions by size too' ($text.IndexOf('Minwerk keuken') -ge 0 -and $text.IndexOf('Minwerk keuken') -lt $text.IndexOf('Klein bedrag')) (Show @{ code = 0; out = $text; err = '' })

[void][IO.Directory]::Delete($base, $true)
if ($fail -gt 0) { "$fail failed"; exit 1 }
'all passed'
