# Tests what the Lezer helper stores and reads through scripts\assistent.ps1 of the expertise plugin at seam S2
# (LZR-01, LZR-02, LZR-04): the database in a made-up work folder. Every value here is made up; no dossier data.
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
Add-Type -Namespace TestLezer -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestLezer.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('lezer-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
[void][IO.Directory]::CreateDirectory($w)

function Invoke-Werkmap([string]$verb, [string[]]$rest = @()) {
    $quoted = (@($verb, '-Werkmap', $w) + $rest | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Script`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode }
}
function Show([hashtable]$r) { return "code=$($r.code) out=$($r.out) err=$($r.err)" }
$n = 0
function Save-Lezing([string]$json, [string[]]$extra = @()) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' (@('-Bestand', $path) + $extra)
}
function Get-Lezing([string]$fp) { return (Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fp)).out | ConvertFrom-Json }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', 'TS21-PRO'))
$fpF = 'f1' * 32; $fpO = 'e2' * 32; $fpV = 'd3' * 32
foreach ($fp in @($fpF, $fpO, $fpV)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS21-PRO', '-Vingerafdruk', $fp)) }

# ---- LZR-04: a lezing of a photo marks its Document Uit foto, so every number of it is Uit foto
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpF`", `"uit_foto`": true, `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Planken`", `"prijs_cent`": 64000 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal`", `"gedrukt_cent`": 64000 } ] }"
$l = Get-Lezing $fpF
Test-That 'LZR-04 a lezing with uit_foto marks the Document Uit foto' ($r.code -eq 0 -and $l.uit_foto -eq $true) "$(Show $r) $($l | ConvertTo-Json -Compress -Depth 5)"

# ---- LZR-01: quantity and unit price as printed, on a Post and on a Vorderingsregel; the amount is never computed
# Made up: 0,28 m3 at 2.580,00 printed as 722,40; a claim line 10,31 m3 at 268,75 printed as 2.907,88 (not 2.770,81:
# the Lezer copies the print, a wrong product stays as printed).
$offerte = "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"30`", `"tekst`": `"Spanten`", `"hoeveelheid`": `"0,28 m3`", `"eenheidsprijs_cent`": 258000, `"prijs_cent`": 72240, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 72240 } ] }"
$r = Save-Lezing $offerte
$p = @((Get-Lezing $fpO).posten)[0]
Test-That 'LZR-01 a Post keeps its quantity and unit price as printed' ($r.code -eq 0 -and $p.hoeveelheid -ceq '0,28 m3' -and $p.eenheidsprijs_cent -eq 258000 -and $p.prijs_cent -eq 72240) "$(Show $r) $($p | ConvertTo-Json -Compress)"
$r = Save-Lezing ($offerte.Replace('"0,28 m3"', '"0,30 m3"'))
$p = @((Get-Lezing $fpO).posten)[0]
Test-That 'LZR-01 a re-read stores the new quantity on the kept line' ($r.code -eq 0 -and $p.hoeveelheid -ceq '0,30 m3') "$(Show $r) $($p | ConvertTo-Json -Compress)"
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV`", `"vordering`": { `"project`": `"TS21-PRO`", `"nummer`": 3, `"regels`": [ { `"pagina`": 1, `"nummer`": `"13`", `"tekst`": `"Plaatfundering`", `"hoeveelheid`": `"10,31 m3`", `"eenheidsprijs_cent`": 26875, `"bedrag_cent`": 290788, `"btw_bp`": 600 } ] }, `"totalen`": [ { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 290788 } ] }"
$g = @((Get-Lezing $fpV).vordering.regels)[0]
Test-That 'LZR-01 a Vorderingsregel keeps its quantity and unit price as printed' ($r.code -eq 0 -and $g.hoeveelheid -ceq '10,31 m3' -and $g.eenheidsprijs_cent -eq 26875 -and $g.bedrag_cent -eq 290788) "$(Show $r) $($g | ConvertTo-Json -Compress)"
$r = Save-Lezing ($offerte.Replace('258000', '"2.580,00"'))
Test-That 'LZR-01 a unit price that is no whole number of cents is refused' ($r.code -eq 1 -and $r.out -match 'eenheidsprijs_cent') (Show $r)

# ---- LZR-01, LZR-03: a printed total of a Postgroep is copied too, and held against the lines of that Postgroep only
# Made up: group 1 is 100,00 + 50,00 = 150,00; group 2 is 200,00; both on page 1; the Document 350,00 excl. VAT.
$fpG = 'b5' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS21-PRO', '-Vingerafdruk', $fpG))
$groepen = "{ `"vingerafdruk`": `"$fpG`", `"posten`": [ { `"pagina`": 1, `"postgroep`": `"1`", `"nummer`": `"1.1`", `"tekst`": `"Afbraak`", `"prijs_cent`": 10000 }, { `"pagina`": 1, `"postgroep`": `"1`", `"nummer`": `"1.2`", `"tekst`": `"Puin`", `"prijs_cent`": 5000 }, { `"pagina`": 1, `"postgroep`": `"2`", `"nummer`": `"2.1`", `"tekst`": `"Metselwerk`", `"prijs_cent`": 20000 } ], `"totalen`": [ { `"pagina`": 1, `"postgroep`": `"1`", `"label`": `"Totaal afbraak`", `"gedrukt_cent`": GROEP1 }, { `"pagina`": 1, `"postgroep`": `"2`", `"label`": `"Totaal ruwbouw`", `"gedrukt_cent`": 20000 }, { `"pagina`": 1, `"label`": `"Totaal excl. btw`", `"gedrukt_cent`": 35000 } ] }"
$r = Save-Lezing ($groepen.Replace('GROEP1', '15000'))
$l = Get-Lezing $fpG
Test-That 'LZR-03 Postgroep totals that equal their own lines add up' ($r.code -eq 0 -and $r.out -match 'telt op' -and $l.leesstaat -eq 'gelezen') (Show $r)
Test-That 'LZR-01 a Postgroep total and its lines keep their Postgroep' (@($l.totalen)[0].postgroep -ceq '1' -and @($l.posten)[2].postgroep -ceq '2') "$($l | ConvertTo-Json -Compress -Depth 5)"
$r = Invoke-Werkmap 'controle' @('-Project', 'TS21-PRO')
Test-That 'XLS-05 the check before Excel holds a Postgroep total against its own lines' ($r.code -eq 0 -and $r.out -notmatch "Totaal (afbraak|ruwbouw)") (Show $r)
$r = Save-Lezing ($groepen.Replace('GROEP1', '16000'))
Test-That 'LZR-03 a Postgroep total 10,00 over its lines is a gap, named by its label' ($r.code -eq 1 -and $r.out -match "'Totaal afbraak': gedrukt 16000, regels 15000, verschil 1000\b" -and $r.out -notmatch 'Totaal ruwbouw') (Show $r)
$r = Save-Lezing ($groepen.Replace('GROEP1', '15000').Replace('"postgroep": "2", "label"', '"postgroep": 2, "label"'))
Test-That 'LZR-01 a Postgroep written as a number is refused with one Dutch line (the Lezer writes it as text)' ($r.code -eq 1 -and $r.out -match "^Niet gedaan: .*'postgroep'.*geen tekst") (Show $r)
# A Postgroep written once in another case or with spaces around it is the same Postgroep: no false gap.
$named = $groepen.Replace('GROEP1', '15000').Replace('"postgroep": "1", "nummer"', '"postgroep": "a1", "nummer"').Replace('"postgroep": "1", "label"', '"postgroep": " A1 ", "label"')
$r = Save-Lezing $named
Test-That 'LZR-03 a Postgroep in another case or with spaces is held against the same lines' ($r.code -eq 0 -and $r.out -match 'telt op' -and $named.Contains('" A1 "') -and $named.Contains('"a1"')) (Show $r)

# ---- LZR-02: the Documenten of a Project with their read state, so a Document is read once and a new version again
$fpN = 'c4' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS21-PRO', '-Vingerafdruk', $fpN, '-Kopie', (Join-Path $w 'offerte v2.pdf')))
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpO, '-Nieuw', $fpN))
$r = Invoke-Werkmap 'documenten' @('-Project', 'TS21-PRO')
$docs = @()
try { $docs = @(($r.out | ConvertFrom-Json) | ForEach-Object { $_ }) } catch { }
function Get-Doc([string]$fp) { return @($docs | Where-Object { $_.vingerafdruk -eq $fp })[0] }
Test-That 'LZR-02 documenten lists only the active Documenten of the Project' ($r.code -eq 0 -and $docs.Count -eq 4 -and -not (Get-Doc $fpO)) (Show $r)
Test-That 'LZR-02 documenten gives each read state: the new version is niet gelezen' ((Get-Doc $fpN).leesstaat -eq 'niet gelezen' -and (Get-Doc $fpV).leesstaat -eq 'gelezen' -and (Get-Doc $fpN).kopie -eq (Join-Path $w 'offerte v2.pdf')) (Show $r)
Test-That 'LZR-04 documenten gives the mark Uit foto' ((Get-Doc $fpF).uit_foto -eq $true -and (Get-Doc $fpV).uit_foto -eq $false) (Show $r)
$r = Invoke-Werkmap 'documenten' @('-Project', 'GEEN-PRO')
Test-That 'LZR-02 documenten of an unknown Project is refused with one Dutch line' ($r.code -eq 1 -and $r.out -match '^Niet gedaan') (Show $r)

# ---- TASK-98, LZR-01, LZR-03: an option the printed group total does not take is read as not counted
# Made up: group 1 has two alternatives for one job (Merk A 150,00 or Merk B 190,00); the printed group total takes A: 100,00 + 150,00 = 250,00.
# The Lezer stores B with "meegeteld": false and "alternatief" in waarom_niet, so the group adds up and the lines check leaves B alone.
$fpA = 'a6' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS21-PRO', '-Vingerafdruk', $fpA))
$keuze = "{ `"vingerafdruk`": `"$fpA`", `"posten`": [ { `"pagina`": 1, `"postgroep`": `"1`", `"nummer`": `"1.1`", `"tekst`": `"Basis`", `"prijs_cent`": 10000 }, { `"pagina`": 1, `"postgroep`": `"1`", `"nummer`": `"1.2`", `"tekst`": `"Toestel Merk A`", `"prijs_cent`": 15000 }, { `"pagina`": 1, `"postgroep`": `"1`", `"nummer`": `"1.2`", `"tekst`": `"Toestel Merk B`", `"prijs_cent`": 19000MEEGETELD } ], `"totalen`": [ { `"pagina`": 1, `"postgroep`": `"1`", `"label`": `"Totaal groep 1`", `"gedrukt_cent`": 25000 } ] }"
$r = Save-Lezing ($keuze.Replace('MEEGETELD', ''))
Test-That 'LZR-03 TASK-98 an alternative read as counted makes the group total a gap by the price of the alternative' ($r.code -eq 1 -and $r.out -match 'verschil -19000\.') (Show $r)
$r = Save-Lezing ($keuze.Replace('MEEGETELD', ', "meegeteld": false, "waarom_niet": "alternatief: het gedrukte groepstotaal neemt het niet mee"'))
$l = Get-Lezing $fpA
$b = @($l.posten | Where-Object { $_.tekst -eq 'Toestel Merk B' })[0]
Test-That 'TASK-98 AC1 an option line the group total does not take is stored as not counted (meegeteld 0) with its price and reason, and the group adds up' ($r.code -eq 0 -and $l.leesstaat -eq 'gelezen' -and $b.meegeteld -eq $false -and $b.prijs_cent -eq 19000 -and $b.waarom_niet -match 'alternatief') "$(Show $r) $($l | ConvertTo-Json -Compress -Depth 5)"
$r = Invoke-Werkmap 'controle' @('-Project', 'TS21-PRO')
Test-That 'TASK-98 the check names no gap for the group with a not counted alternative' ($r.code -le 1 -and $r.err -eq '' -and $r.out -notmatch 'telt niet op' -and $r.out -notmatch 'Totaal groep 1') (Show $r)
function Get-FoutenLijst {
    $out = (Invoke-Werkmap 'fouten' @('-Project', 'TS21-PRO')).out
    $spill = [regex]::Match($out, "volledige uitvoer staat in '([^']+)'")
    if ($spill.Success) { $out = [IO.File]::ReadAllText($spill.Groups[1].Value, [Text.Encoding]::UTF8) }
    return @($out | ConvertFrom-Json | ForEach-Object { $_ })
}
# TASK-110.20 (EXP-10, EXP-18): a not counted alternative that no Vordering bills is a question to the user, never left alone ...
$rx = Invoke-Werkmap 'excel' @('-Project', 'TS21-PRO', '-Bestand', (Join-Path $w 'Rapport.xlsx'))
$rowsB = @(Get-FoutenLijst | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*Merk B*' })
Test-That 'TASK-110.20 a not counted alternative that no Vordering bills is a question with its amount (optie of vergeten?)' ($rx.code -eq 0 -and $rowsB.Count -eq 1 -and $rowsB[0].zekerheid -eq 'vraag' -and $rowsB[0].bedrag_cent -eq 19000 -and $rowsB[0].wat_er_staat -like '*optie of vergeten?') "$(Show $rx) $($rowsB | ConvertTo-Json -Compress)"
# ... but a Vordering that bills it (190,00) still gets the question: ordered and forgotten in the total, or an option billed too much? (money may be lost)
$fpW = 'b7' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS21-PRO', '-Vingerafdruk', $fpW, '-Kopie', 'Vorderingen\vordering-4.pdf', '-Datum', '2026-04-01'))
$rv = Save-Lezing "{ `"vingerafdruk`": `"$fpW`", `"vordering`": { `"project`": `"TS21-PRO`", `"nummer`": 4, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.2`", `"tekst`": `"Toestel Merk B`", `"aandeel_bp`": 10000, `"bedrag_cent`": 19000, `"btw_bp`": 600 } ] }, `"totalen`": [ { `"pagina`": 1, `"label`": `"Excl. btw`", `"gedrukt_cent`": 19000 } ] }"
$rx = Invoke-Werkmap 'excel' @('-Project', 'TS21-PRO', '-Bestand', (Join-Path $w 'Rapport.xlsx'))
$rowsB = @(Get-FoutenLijst | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*Merk B*' -and $_.zekerheid -eq 'vermoeden' })
Test-That 'TASK-98 an alternative that a Vordering bills still gets the question (besteld en vergeten in het totaal, of een optie die te veel is aangerekend?), for 190,00' ($rv.code -eq 0 -and $rx.code -eq 0 -and $rowsB.Count -eq 1 -and $rowsB[0].bedrag_cent -eq 19000 -and $rowsB[0].zekerheid -eq 'vermoeden' -and $rowsB[0].vraag -match 'een optie die te veel is aangerekend' -and $rowsB[0].vraag -match 'Vordering 4') "$(Show $rv) $(Show $rx) $($rowsB | ConvertTo-Json -Compress)"
# The Lezer text says it: the paper's own group total decides, an alternative is reason "alternatief", and the old rule (never to make totals fit) stays.
$lezerText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\plugins\assistent-expertise\agents\lezer.md'), [Text.Encoding]::UTF8)
Test-That 'TASK-98 AC1 lezer.md: of alternative lines for one job, the one the printed group total does not take is meegeteld false with "alternatief" in waarom_niet' ($lezerText -match '(?i)alternatie[^\r\n]*groepstotaal[^\r\n]*neemt[^\r\n]*"meegeteld": false[^\r\n]*alternatief:') ''
Test-That 'TASK-98 lezer.md step 4 (telt niet op) does not push the Lezer to look for an alternative' (($lezerText -split '(?m)^4\. ',2)[1].Split("`n")[0] -notmatch '(?i)alternatie') ''
Test-That 'TASK-98 lezer.md marks an alternative only when the paper shows choices for one job (same number, "of", variant, optie, another supplier), and leaves equal prices, an end total only, or a plain missing line counted' ($lezerText -match '(?i)alleen als alternatief[^
]*papier zelf toont[^
]*regelnummer[^
]*leverancier' -and $lezerText -match '(?i)alle regels meetellen[^
]*zonder merk' -and $lezerText -match '(?i)verschil is voor het script') ''
Test-That 'TASK-98 lezer.md keeps the rule never to leave a line out just to make totals fit' ($lezerText -match 'Nooit om de totalen te doen kloppen') ''

[void][IO.Directory]::Delete($base, $true)
if ($fail -gt 0) { "$fail failed"; exit 1 }
'all passed'
