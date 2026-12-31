# Tests the never-charged check of the excel step of scripts\assistent.ps1 (expertise plugin) after TASK-56 (EXP-14, EXP-10, EXP-18):
# one Vermoeden per Offerte group (postgroep) with the list of the never-charged Posten and their sum, not one per line; a Post of a
# superseded Offerte version is not listed; two Offertes that look like versions of one another (no Vervangen mark) give one question
# instead of the lines of the older one. Every value is made up; no dossier data. Expected amounts are worked out by hand in the
# comments. Windows PowerShell 5.1 compatible; ASCII only.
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
Add-Type -Namespace TestNooitGroep -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestNooitGroep.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('nooitgroep-test-' + [guid]::NewGuid().ToString('N'))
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
function Invoke-Bulk([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $env:ASSISTENT_SQLITE3, "-batch -bail `"$(Join-Path $w 'assistent.db')`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.Write($sql); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    if ($p.ExitCode -ne 0) { throw "sqlite3: $err" }
    return $out.Trim()
}
function Invoke-Excel { return Invoke-Werkmap 'excel' @('-Project', $pc, '-Bestand', (Join-Path $w 'Rapport.xlsx')) }
function Get-Nooit([string]$fp) { return @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' -and $_.document -eq $fp }) }
function Get-Waarden {
    $text = (Invoke-Werkmap 'waarden' @('-Project', $pc)).out
    $m = [regex]::Match($text, "staat in '([^']+)'")
    if ($m.Success) { $text = [IO.File]::ReadAllText($m.Groups[1].Value, [Text.Encoding]::UTF8) }
    return $text | ConvertFrom-Json
}
function Get-PostId([string]$fp, [string]$tekst) {
    return [string]@(@((Get-Waarden).documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].posten | Where-Object { $_.tekst -eq $tekst })[0].id
}
function Get-RegelId([string]$fp, [string]$tekst) {
    return [string]@(@((Get-Waarden).documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].vordering.regels | Where-Object { $_.tekst -eq $tekst })[0].id
}
function Link-Post([string]$fpFrom, [string]$from, [string]$fpTo, [string]$to) {
    return Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpFrom $from), '-Post', (Get-PostId $fpTo $to), '-Door', 'Claude')
}
function Link-Regel([string]$fpV, [string]$regel, [string]$fpTo, [string]$to) {
    return Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-RegelId $fpV $regel), '-Post', (Get-PostId $fpTo $to), '-Door', 'Claude')
}
function New-PostJson([string]$tekst, [long]$cent, [string]$groep = '') {
    $g = if ($groep) { ", `"postgroep`": `"$groep`"" } else { '' }
    return "{ `"pagina`": 1, `"tekst`": `"$tekst`", `"prijs_cent`": $cent, `"btw_bp`": 600$g }"
}
function New-Offerte([string]$fp, [string]$kopie, [string]$datum, [string[]]$posts) {
    [void](Invoke-Werkmap 'document' @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', $kopie, '-Datum', $datum))
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($posts -join ', ') ] }"
}
function New-Vordering([string]$fp, [long]$nummer, [string]$datum, [string[]]$lines) {
    [void](Invoke-Werkmap 'document' @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', "Vorderingen\vordering-$nummer.pdf", '-Datum', $datum))
    $regels = @($lines | ForEach-Object { "{ `"pagina`": 1, `"tekst`": `"$_`", `"aandeel_bp`": 10000, `"bedrag_cent`": 10000, `"btw_bp`": 600 }" }) -join ', '
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"vordering`": { `"project`": `"$pc`", `"nummer`": $nummer, `"datum`": `"$datum`", `"regels`": [ $regels ] } }"
}

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
$pc = 'TS56-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Nooitgroep', '-Code', $pc))

# ---- EXP-14, EXP-10: one Vermoeden per group, with the list and the sum
# Offerte Groepen (signed 2024-01-10), 12 Posten. Vordering 1 charges six of them by name (half or more, so the check runs):
# Vloer A, Vloer B (group Vloer), Kroon A (Kroon), Dak A, Dak B, Dak C (Dak). Never charged:
#   group Vloer: Vloer C 250,00 + Vloer D 175,50 = 425,50 (two Posten: ONE Vermoeden, amount 42550, the question names both)
#   group Nul: Nul A 111,00 + Nul B 222,00 = 333,00 (nothing in that group is charged at all: it raises)
#   group Kroon: Kroon B 284,60 alone: one Post in its group keeps its own row "Nooit aangerekend: Kroon B" (amount 28460)
#   no group: Los A 50,00: its own row (no group to join)
$fpG = 'a1' * 32
$ro = New-Offerte $fpG 'Offertes\offerte-groepen.pdf' '2024-01-10' @(
    (New-PostJson 'Vloer A' 10000 'Vloer'), (New-PostJson 'Vloer B' 20000 'Vloer'), (New-PostJson 'Vloer C' 25000 'Vloer'), (New-PostJson 'Vloer D' 17550 'Vloer'),
    (New-PostJson 'Kroon A' 30000 'Kroon'), (New-PostJson 'Kroon B' 28460 'Kroon'),
    (New-PostJson 'Nul A' 11100 'Nul'), (New-PostJson 'Nul B' 22200 'Nul'),
    (New-PostJson 'Dak A' 40000 'Dak'), (New-PostJson 'Dak B' 15000 'Dak'), (New-PostJson 'Dak C' 12000 'Dak'),
    (New-PostJson 'Los A' 5000))
$fpV1 = 'b1' * 32
$rv = New-Vordering $fpV1 1 '2026-03-01' @('Vloer A', 'Vloer B', 'Kroon A', 'Dak A', 'Dak B', 'Dak C')
Test-That 'setup: the Offerte and its Vordering are stored' (($ro.code + $rv.code) -eq 0) "$(Show $ro) $(Show $rv)"
$r = Invoke-Excel
Test-That 'setup: excel runs' ($r.code -eq 0) (Show $r)
$g = @(Get-Nooit $fpG)
$names = ($g | ForEach-Object { $_.wat_er_staat }) -join ' | '
Test-That 'EXP-14 TASK-56 the 6 never-charged Posten make 4 questions (level vraag; one per group, a single Post and an ungrouped Post keep their row)' ($g.Count -eq 4 -and @($g | Where-Object { $_.zekerheid -eq 'vraag' }).Count -eq 4) $names
$vloer = @($g | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Vloer' })
Test-That 'EXP-14 TASK-56 a group with two never-charged Posten is one Vermoeden: the sum 425,50 and both Posten in the question' (
    $vloer.Count -eq 1 -and $vloer[0].bedrag_cent -eq 42550 -and $vloer[0].vraag -match 'Vloer C' -and $vloer[0].vraag -match 'Vloer D' -and $vloer[0].vraag -match '425,50' -and $vloer[0].vraag -notmatch 'Vloer A') ($vloer | ConvertTo-Json -Compress)
Test-That 'EXP-14 TASK-56 a group with nothing charged at all still raises, as one Vermoeden of 333,00' (
    @($g | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Nul' -and $_.bedrag_cent -eq 33300 -and $_.vraag -match 'Nul A' -and $_.vraag -match 'Nul B' }).Count -eq 1) $names
Test-That 'EXP-14 TASK-56 a group with one never-charged Post keeps its own row and amount (a real never-charged Post is not lost)' (
    @($g | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Kroon B' -and $_.bedrag_cent -eq 28460 }).Count -eq 1 -and
    @($g | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Los A' -and $_.bedrag_cent -eq 5000 }).Count -eq 1) $names
Test-That 'EXP-14 TASK-56 a charged group (Dak) and the charged Posten raise nothing' (@($g | Where-Object { $_.wat_er_staat -match 'Dak|Vloer A|Vloer B|Kroon A' -and $_.wat_er_staat -notmatch 'groep Vloer' }).Count -eq 0) $names
$idBefore = $vloer[0].id
$r = Invoke-Excel
$g2 = @(Get-Nooit $fpG)
Test-That 'EXP-14 TASK-56 run again stores no second Fout for the group' ($g2.Count -eq 4 -and @($g2 | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Vloer' })[0].id -eq $idBefore) (($g2 | ForEach-Object { $_.wat_er_staat }) -join ' | ')
# Vordering 2 charges Vloer C: the group Vermoeden stays (same Fout) with the smaller sum 175,50 and a question about Vloer D only.
[void](New-Vordering ('b2' * 32) 2 '2026-04-01' @('Vloer C'))
[void](Invoke-Excel)
$v2 = @(Get-Nooit $fpG | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Vloer' })
Test-That 'EXP-14 TASK-56 a Post of the group that is charged since leaves the list and the sum, the Fout is the same' (
    $v2.Count -eq 1 -and $v2[0].id -eq $idBefore -and $v2[0].bedrag_cent -eq 17550 -and $v2[0].vraag -match 'Vloer D' -and $v2[0].vraag -notmatch 'Vloer C' -and -not $v2[0].afhandeling) ($v2 | ConvertTo-Json -Compress)
[void](New-Vordering ('b3' * 32) 3 '2026-05-01' @('Vloer D'))
[void](Invoke-Excel)
$v3 = @(Get-Nooit $fpG | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Vloer' })
Test-That 'EXP-14 TASK-56 when the last Post of the group is charged the Vermoeden is closed by the script, the row stays' (
    $v3.Count -eq 1 -and $v3[0].afhandeling -match '^gesloten door het script') ($v3 | ConvertTo-Json -Compress)
Test-That 'EXP-18 TASK-56 an Offerte that looks like no other gets no version question' (@(Get-Nooit $fpG | Where-Object { $_.wat_er_staat -match 'oudere versie' }).Count -eq 0) ''

# ---- EXP-10, EXP-18: a Post of a superseded Offerte version is not listed
# Keten 1 (Keten A 100,00, Keten B 200,00) is Vervangen by Keten 3. Keten 2 (not marked) and Keten 3 continue both Posten (linked to
# the Posten of Keten 1). Vordering 4 charges Keten B (line linked to it). Keten 3 also has its own Post Keten D 50,00 (never charged).
# Keten A is charged by nobody. The current Post of Keten A is the one of Keten 3 (newest version): listed once, in Keten 3. Keten 2
# holds the older follow-up version of the same Post: nothing is listed there. Keten 1 is Vervangen: nothing.
$fpK1 = 'c1' * 32; $fpK2 = 'c2' * 32; $fpK3 = 'c3' * 32
[void](New-Offerte $fpK1 'Offertes\offerte-keten-1.pdf' '2024-01-10' @((New-PostJson 'Keten A' 10000), (New-PostJson 'Keten B' 20000)))
[void](New-Offerte $fpK2 'Offertes\offerte-keten-2.pdf' '2024-02-10' @((New-PostJson 'Keten A tweede' 10000), (New-PostJson 'Keten B tweede' 20000)))
[void](New-Offerte $fpK3 'Offertes\offerte-keten-3.pdf' '2024-03-10' @((New-PostJson 'Keten A derde' 10000), (New-PostJson 'Keten B derde' 20000), (New-PostJson 'Keten D' 5000)))
$fpV4 = 'b4' * 32
[void](New-Vordering $fpV4 4 '2026-06-01' @('Keten B lijn'))
$rl = @((Link-Post $fpK2 'Keten A tweede' $fpK1 'Keten A'), (Link-Post $fpK2 'Keten B tweede' $fpK1 'Keten B'), (Link-Post $fpK3 'Keten A derde' $fpK1 'Keten A'), (Link-Post $fpK3 'Keten B derde' $fpK1 'Keten B'), (Link-Regel $fpV4 'Keten B lijn' $fpK1 'Keten B'))
$rr = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpK1, '-Nieuw', $fpK3)
Test-That 'setup: the chain is linked and Keten 1 is Vervangen' (@($rl | Where-Object { $_.code -ne 0 }).Count -eq 0 -and $rr.code -eq 0) (($rl | ForEach-Object { Show $_ }) -join ' / ')
[void](Invoke-Excel)
$k1 = @(Get-Nooit $fpK1); $k2 = @(Get-Nooit $fpK2); $k3 = @(Get-Nooit $fpK3)
Test-That 'EXP-10 TASK-56 a Vervangen Offerte lists nothing' ($k1.Count -eq 0) (($k1 | ForEach-Object { $_.wat_er_staat }) -join ' | ')
Test-That 'EXP-10 TASK-56 the older follow-up version of a Post lists nothing (the newest version continues it)' ($k2.Count -eq 0) (($k2 | ForEach-Object { $_.wat_er_staat }) -join ' | ')
$k3n = ($k3 | ForEach-Object { $_.wat_er_staat }) -join ' | '
Test-That 'EXP-10 TASK-56 the newest version lists the never-charged Post once (Keten A derde) and its own new Post (Keten D); the charged one is not listed' (
    $k3.Count -eq 2 -and @($k3 | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Keten A derde' -and $_.bedrag_cent -eq 10000 }).Count -eq 1 -and @($k3 | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Keten D' }).Count -eq 1) $k3n
Test-That 'EXP-18 TASK-56 a chain that a Vervangen top Post ties together gives no version question (the Vervangen mark already says which is newer)' (@(Get-Fouten $pc | Where-Object { $_.wat_er_staat -match 'oudere versie' -and $_.document -in @($fpK1, $fpK2, $fpK3) }).Count -eq 0) ''

# ---- EXP-18: unsure whether an Offerte is an older version: one question per pair instead of the lines of the older one
# Offerte Oud (2024-01-10) and Offerte Nieuw (2024-02-10): same Project, neither Vervangen, the same four Posten (the same texts, one
# priced otherwise). Vordering 5 has one line, linked to Oud.1 (Zink een); Nieuw.1 is linked to Oud.1 too, so both count as charged there.
# Oud.2, Oud.3, Oud.4 are never charged and Nieuw.2 to Nieuw.4 too. Both Offertes have 4 Posten in one group Z.
#   Oud (the older): ONE question "is Oud an older version of Nieuw", no row for its Posten
#   Nieuw: one Vermoeden of the group Z (Nieuw.2 + Nieuw.3 + Nieuw.4)
$fpO = 'd1' * 32; $fpN = 'd2' * 32
[void](New-Offerte $fpO 'Offertes\offerte-oud.pdf' '2024-01-10' @((New-PostJson 'Zink een' 10000 'Z'), (New-PostJson 'Zink twee' 20000 'Z'), (New-PostJson 'Zink drie' 30000 'Z'), (New-PostJson 'Zink vier' 40000 'Z')))
$fpV5 = 'b5' * 32
[void](New-Vordering $fpV5 5 '2026-07-01' @('Zink lijn'))
$rk = Link-Regel $fpV5 'Zink lijn' $fpO 'Zink een'
# First the older Offerte alone: its group row (Zink twee, drie, vier: 900,00) is open. Then Nieuw arrives and the pair question starts.
[void](Invoke-Excel)
$oFirst = @(Get-Nooit $fpO | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Z' })
[void](New-Offerte $fpN 'Offertes\offerte-nieuw.pdf' '2024-02-10' @((New-PostJson 'Zink een' 10000 'Z'), (New-PostJson 'Zink twee' 20000 'Z'), (New-PostJson 'Zink drie' 31000 'Z'), (New-PostJson 'Zink vier' 40000 'Z')))
$rk2 = Link-Post $fpN 'Zink een' $fpO 'Zink een'
[void](Invoke-Excel)
$o = @(Get-Nooit $fpO); $nw = @(Get-Nooit $fpN)
$oq = @($o | Where-Object { $_.wat_er_staat -match 'oudere versie' })
$oGroup = @($o | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Z' })
Test-That 'EXP-18 TASK-56 the older of two look-alike Offertes gets ONE question' (
    $rk.code -eq 0 -and $rk2.code -eq 0 -and $oq.Count -eq 1 -and $oq[0].zekerheid -eq 'vermoeden' -and $oq[0].vraag -match 'offerte-oud\.pdf' -and $oq[0].vraag -match 'offerte-nieuw\.pdf') ($o | ConvertTo-Json -Compress)
Test-That 'EXP-18 TASK-56 fix 4 the question names how to answer: the verb vervangen (yes) and the verb afhandeling (no)' ($oq[0].vraag -match 'vervangen' -and $oq[0].vraag -match 'afhandeling') ($oq | ConvertTo-Json -Compress)
Test-That 'EXP-18 TASK-56 fix 2 the group row that was open before waits: closed with its own reason, not "charged"' (
    $oFirst.Count -eq 1 -and -not $oFirst[0].afhandeling -and $oGroup.Count -eq 1 -and $oGroup[0].id -eq $oFirst[0].id -and $oGroup[0].afhandeling -match '^gesloten door het script: wacht op' -and $oGroup[0].afhandeling -notmatch 'aangerekend') ($o | ConvertTo-Json -Compress)
$nz = @($nw | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Z' })
Test-That 'EXP-18 TASK-56 the newer Offerte still raises its never-charged Posten, as one Vermoeden of its group (Posten two, three, four: 200,00 + 310,00 + 400,00 = 910,00)' (
    $nw.Count -eq 1 -and $nz.Count -eq 1 -and $nz[0].bedrag_cent -eq 91000 -and $nz[0].vraag -match 'Zink twee' -and $nz[0].vraag -match 'Zink vier') ($nw | ConvertTo-Json -Compress)
[void](Invoke-Excel)
Test-That 'EXP-18 TASK-56 run again asks the pair question once' (@(Get-Nooit $fpO | Where-Object { $_.wat_er_staat -match 'oudere versie' }).Count -eq 1 -and @(Get-Nooit $fpO).Count -eq 2) "$(@(Get-Nooit $fpO).Count)"
# fix 4: bevestig would make the question a Zeker Fout without an amount: refused, through the verb.
$rb = Invoke-Werkmap 'bevestig' @('-Fout', [string]$oq[0].id, '-Antwoord', 'ja')
Test-That 'EXP-18 TASK-56 fix 4 bevestig is refused on the version question and says what to use' ($rb.code -ne 0 -and $rb.out -match 'vervangen' -and $rb.out -match 'afhandeling' -and @(Get-Nooit $fpO | Where-Object { $_.wat_er_staat -match 'oudere versie' })[0].zekerheid -eq 'vermoeden') (Show $rb)
# The user says "no, a different Offerte" through the verb afhandeling: the Posten of the older Offerte are checked as before and the group row is open again.
$ra = Invoke-Werkmap 'afhandeling' @('-Fout', [string]$oq[0].id, '-Afhandeling', 'nee, een andere Offerte', '-Door', 'gebruiker')
[void](Invoke-Excel)
$o2 = @(Get-Nooit $fpO)
Test-That 'EXP-18 TASK-56 after the user denied it (afhandeling), the older Offerte is checked as before: its group row is open again, 900,00' (
    $ra.code -eq 0 -and @($o2 | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Z' -and $_.bedrag_cent -eq 90000 -and -not $_.afhandeling -and $_.id -eq $oFirst[0].id }).Count -eq 1 -and @($o2 | Where-Object { $_.wat_er_staat -match 'oudere versie' }).Count -eq 1) (($o2 | ForEach-Object { "$($_.wat_er_staat) $($_.bedrag_cent) $($_.afhandeling)" }) -join ' | ')

# ---- fix 6 and fix 5: after vervangen the question closes by script; nooitbewaar asks the same question as excel
# Pair Beta (oud 2024-01-10, nieuw 2024-02-10, 4 Posten each, Beta een of oud linked to a Vordering line). nooitbewaar on the older
# Offerte stores the question and no Post. Then vervangen: the next report closes the question with the reason that it is Vervangen.
$fpBo = 'e1' * 32; $fpBn = 'e2' * 32; $fpV6 = 'b6' * 32
[void](New-Offerte $fpBo 'Offertes\offerte-beta-oud.pdf' '2024-01-10' @((New-PostJson 'Beta een' 10000 'B'), (New-PostJson 'Beta twee' 20000 'B'), (New-PostJson 'Beta drie' 30000 'B'), (New-PostJson 'Beta vier' 40000 'B')))
[void](New-Offerte $fpBn 'Offertes\offerte-beta-nieuw.pdf' '2024-02-10' @((New-PostJson 'Beta een' 10000 'B'), (New-PostJson 'Beta twee' 20000 'B'), (New-PostJson 'Beta drie' 30000 'B'), (New-PostJson 'Beta vier' 40000 'B')))
[void](New-Vordering $fpV6 6 '2026-08-01' @('Beta lijn'))
[void](Link-Regel $fpV6 'Beta lijn' $fpBo 'Beta een')
[void](Link-Post $fpBn 'Beta een' $fpBo 'Beta een')
$rn = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpBo, '-Datum', '2024-01-10')
$bq = @(Get-Nooit $fpBo)
Test-That 'EXP-18 TASK-56 fix 5 nooitbewaar stores the same version question as excel, and no line of the older Offerte' (
    $rn.code -eq 0 -and $bq.Count -eq 1 -and $bq[0].wat_er_staat -match 'oudere versie' -and @(($rn.out | ConvertFrom-Json).versievragen).Count -eq 1 -and @(($rn.out | ConvertFrom-Json).posten).Count -eq 0) "$(Show $rn) $($bq | ConvertTo-Json -Compress)"
$rv = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpBo, '-Nieuw', $fpBn)
[void](Invoke-Excel)
$bq2 = @(Get-Nooit $fpBo)
Test-That 'EXP-18 TASK-56 fix 6 after vervangen the version question is closed by the script with the reason' (
    $rv.code -eq 0 -and $bq2.Count -eq 1 -and $bq2[0].afhandeling -match '^gesloten door het script: de Offerte is vervangen') ($bq2 | ConvertTo-Json -Compress)

# TASK-83 (t67-r3 Fout 13): only the user's "nee" or "neen" (or vervangen) lifts the skip. The verb afhandeling on a version question
# accepts nothing else: not the Expert's own close, not a "ja", not a no in other words (that would hide the rows silently).
# Pair Eta, same shape as Beta.
$fpEo = 'e3' * 32; $fpEn = 'e4' * 32; $fpV7 = 'b7' * 32
[void](New-Offerte $fpEo 'Offertes\offerte-eta-oud.pdf' '2024-01-10' @((New-PostJson 'Eta een' 10000 'E'), (New-PostJson 'Eta twee' 20000 'E'), (New-PostJson 'Eta drie' 30000 'E'), (New-PostJson 'Eta vier' 40000 'E')))
[void](New-Offerte $fpEn 'Offertes\offerte-eta-nieuw.pdf' '2024-02-10' @((New-PostJson 'Eta een' 10000 'E'), (New-PostJson 'Eta twee' 20000 'E'), (New-PostJson 'Eta drie' 30000 'E'), (New-PostJson 'Eta vier' 40000 'E')))
[void](New-Vordering $fpV7 7 '2026-09-01' @('Eta lijn'))
[void](Link-Regel $fpV7 'Eta lijn' $fpEo 'Eta een')
[void](Link-Post $fpEn 'Eta een' $fpEo 'Eta een')
[void](Invoke-Excel)
$eq = @(Get-Nooit $fpEo | Where-Object { $_.wat_er_staat -match 'oudere versie' })
$eid = [string]$eq[0].id
function Get-EtaState { [void](Invoke-Excel); return @(Get-Nooit $fpEo) }
function Test-EtaSkip($state) { $state = @($state); return (@($state | Where-Object { $_.wat_er_staat -match 'oudere versie' }).Count -eq 1 -and @($state | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep E' -and -not $_.afhandeling }).Count -eq 0) }
function Test-EtaLifted($state) { $state = @($state); return (@($state | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep E' -and -not $_.afhandeling }).Count -eq 1) }
function Reset-Eta { [void](Invoke-Bulk "UPDATE fouten SET afhandeling = NULL, antwoord = NULL WHERE id = $eid;") }

$rj = Invoke-Werkmap 'afhandeling' @('-Fout', $eid, '-Afhandeling', 'Ja, oudere versie', '-Door', 'gebruiker')
$e1 = Get-EtaState
Test-That 'EXP-18 TASK-83 a user "Ja" on the version question is refused and pointed to vervangen; the skip stays' (
    $rj.code -ne 0 -and $rj.out -match 'vervangen' -and (Test-EtaSkip $e1) -and -not $e1[0].afhandeling) "$(($e1 | ForEach-Object { "$($_.wat_er_staat) [$($_.afhandeling)]" }) -join ' | ') $(($rj.out).Substring(0, 60))"
$rw = Invoke-Werkmap 'afhandeling' @('-Fout', $eid, '-Afhandeling', 'aparte offerte, andere werf', '-Door', 'gebruiker')
$e2 = Get-EtaState
Test-That 'EXP-18 TASK-83 a no in other words is refused and the refusal says what to write (nee: ...); the skip stays, no row is hidden' (
    $rw.code -ne 0 -and $rw.out -match 'nee:' -and (Test-EtaSkip $e2) -and -not $e2[0].afhandeling) (Show $rw)
$rc = Invoke-Werkmap 'afhandeling' @('-Fout', $eid, '-Afhandeling', 'nee: een andere Offerte', '-Vingerafdruk', $fpEn, '-Pagina', '1')
$rc2 = Invoke-Werkmap 'afhandeling' @('-Fout', $eid, '-Afhandeling', 'nee: een andere Offerte', '-Door', 'Claude')
$e3 = Get-EtaState
Test-That 'EXP-18 TASK-83 a close by the Expert (no -Door or Claude, even with a document fact) is refused with the way on: ask the user' (
    $rc.code -ne 0 -and $rc2.code -ne 0 -and $rc.out -match 'gebruiker' -and (Test-EtaSkip $e3) -and -not $e3[0].afhandeling) "$(Show $rc) | $(Show $rc2)"

# t67-r3 shape: an Expert text with no prefix and antwoord NULL (as stored before the refusals) keeps the skip.
[void](Invoke-Bulk "UPDATE fouten SET afhandeling = 'Ja, oudere versie: de nieuwe Offerte vervangt haar', antwoord = NULL WHERE id = $eid;")
Test-That 'EXP-18 TASK-83 t67-r3 shape: an Expert "Ja, oudere versie: ..." with no prefix and antwoord NULL keeps the skip' (Test-EtaSkip (Get-EtaState)) ''
Reset-Eta
[void](Invoke-Bulk "UPDATE fouten SET afhandeling = 'Antwoord van de gebruiker: geldt niet' WHERE id = $eid;")
Test-That 'EXP-18 TASK-83 "geldt" no longer lifts the skip ("geldt niet" must not)' (Test-EtaSkip (Get-EtaState)) ''
Reset-Eta

$rn = Invoke-Werkmap 'afhandeling' @('-Fout', $eid, '-Afhandeling', 'nee: een andere Offerte, andere werf', '-Door', 'gebruiker')
$e4 = Get-EtaState
Test-That 'EXP-18 TASK-83 a plain "nee: ..." from the user lifts the skip: the Posten of the older Offerte are checked' (
    $rn.code -eq 0 -and (Test-EtaLifted $e4)) "$(Show $rn) $(($e4 | ForEach-Object { $_.wat_er_staat }) -join ' | ')"
Reset-Eta
$rb2 = Invoke-Werkmap 'afhandeling' @('-Fout', $eid, '-Afhandeling', 'neen, een andere Offerte', '-Door', 'gebruiker')
$e5 = Get-EtaState
Test-That 'EXP-18 TASK-83 "neen" from the user lifts the skip' ($rb2.code -eq 0 -and (Test-EtaLifted $e5)) (Show $rb2)
Reset-Eta
# Older databases: a user "nee" stored before TASK-79 has no prefix; any spaces after the colon of the prefix count.
[void](Invoke-Bulk "UPDATE fouten SET afhandeling = 'nee, geen oudere versie' WHERE id = $eid;")
$e6 = Get-EtaState
Reset-Eta
[void](Invoke-Bulk "UPDATE fouten SET afhandeling = 'Antwoord van de gebruiker:    Neen, aparte Offerte' WHERE id = $eid;")
$e7 = Get-EtaState
Test-That 'EXP-18 TASK-83 an older "nee" with no prefix, and a prefix with extra spaces, still lift the skip' ((Test-EtaLifted $e6) -and (Test-EtaLifted $e7)) ''
Reset-Eta
[void](Invoke-Bulk "UPDATE fouten SET afhandeling = 'Antwoord van de gebruiker: neem aan dat het klopt' WHERE id = $eid;")
Test-That 'EXP-18 TASK-83 a word that only starts with nee ("neem") does not lift the skip' (Test-EtaSkip (Get-EtaState)) ''
Reset-Eta

# TASK-91 (EXP-18): correctie -Fout on the version question would close it with 'gecorrigeerd' (not a nee): refused with the way on, no Correctie stored.
$etaPost = Get-PostId $fpEo 'Eta een'
$rco = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', $etaPost, '-Veld', 'prijs_cent', '-Waarde', '12000', '-Reden', 'de gebruiker zegt 120', '-Fout', $eid)
$e8 = Get-EtaState
$cor = Invoke-Bulk "SELECT count(*) FROM correcties WHERE eigen_waarde = '12000';"
Test-That 'EXP-18 TASK-91 correctie on the version question is refused with the way on (ask the user; nee or vervangen); the question stays open and the skip stays' (
    $rco.code -ne 0 -and $rco.out -match 'gebruiker' -and $rco.out -match 'nee' -and $rco.out -match 'vervangen' -and (Test-EtaSkip $e8) -and -not $e8[0].afhandeling -and $cor -eq '0') "$(Show $rco) cor=$cor skip=$(Test-EtaSkip $e8) afh=$($e8[0].afhandeling)"


# ---- fix 1: a chain whose newest member is a Meetstaat hides nothing
# Offerte Afw-oud (2024-01-10, 4 Posten) is Vervangen by Offerte Afw-nieuw (2024-02-10, 4 Posten). Afw-nieuw.1 and .2 are linked to Afw-oud.1
# and .2; a Meetstaat of 2024-06-10 links its Posten to Afw-oud.2 and .3. A Vordering line linked to Afw-oud.1 charges Afw-nieuw.1. The
# Meetstaat is never checked, so it cannot be "the newest version" that hides a Post: Afw-nieuw lists .2 (Post of the Meetstaat chain) and .3 and .4.
$fpAo = 'f1' * 32; $fpAn = 'f2' * 32; $fpAm = 'f3' * 32; $fpV7 = 'b7' * 32
[void](New-Offerte $fpAo 'Offertes\offerte-afw-oud.pdf' '2024-01-10' @((New-PostJson 'Afw een' 10000), (New-PostJson 'Afw twee' 20000), (New-PostJson 'Afw drie' 30000), (New-PostJson 'Afw vier' 40000)))
[void](New-Offerte $fpAn 'Offertes\offerte-afw-nieuw.pdf' '2024-02-10' @((New-PostJson 'Afw een nieuw' 10000), (New-PostJson 'Afw twee nieuw' 20000), (New-PostJson 'Afw drie nieuw' 30000), (New-PostJson 'Afw vier nieuw' 40000)))
[void](New-Offerte $fpAm 'Offertes\2024-06-10 - Meetstaat Afwerking.pdf' '2024-06-10' @((New-PostJson 'Meet twee' 20000), (New-PostJson 'Meet drie' 30000)))
[void](New-Vordering $fpV7 7 '2026-09-01' @('Afw lijn'))
$rl = @((Link-Post $fpAn 'Afw een nieuw' $fpAo 'Afw een'), (Link-Post $fpAn 'Afw twee nieuw' $fpAo 'Afw twee'), (Link-Post $fpAm 'Meet twee' $fpAo 'Afw twee'), (Link-Post $fpAm 'Meet drie' $fpAo 'Afw drie'), (Link-Regel $fpV7 'Afw lijn' $fpAo 'Afw een'))
$rv = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpAo, '-Nieuw', $fpAn)
[void](Invoke-Excel)
$an = @(Get-Nooit $fpAn | ForEach-Object { $_.wat_er_staat })
Test-That 'EXP-10 TASK-56 fix 1 a Meetstaat that continues Posten hides none of the newest Offerte: its three never-charged Posten are listed (Afw twee nieuw, Afw drie nieuw, Afw vier nieuw)' (
    @($rl | Where-Object { $_.code -ne 0 }).Count -eq 0 -and $rv.code -eq 0 -and $an.Count -eq 3 -and ($an -contains 'Nooit aangerekend: Afw twee nieuw') -and ($an -contains 'Nooit aangerekend: Afw drie nieuw') -and ($an -contains 'Nooit aangerekend: Afw vier nieuw')) ($an -join ' | ')

# ---- fix 2: a small Offerte with a few names in common is no version of a big one, and its arrival closes no row
# Offerte Groot (2024-01-10): 12 Posten, Vordering 8 charges eight by name (Gr 3 to Gr 10). Never charged: Gr 1, Gr 2, Gr 11 and Kroonlijst 2.846,06.
# After a first run, Offerte Herstel (same date, 4 Posten: two names of Groot, two own, no link) arrives: the Kroonlijst row stays open, no question.
$fpGr = 'f4' * 32; $fpHe = 'f5' * 32; $fpV8 = 'b8' * 32
$grPosts = @(1..11 | ForEach-Object { New-PostJson "Gr $_" 10000 }) + @(New-PostJson 'Kroonlijst' 284606)
[void](New-Offerte $fpGr 'Offertes\offerte-groot.pdf' '2024-01-10' $grPosts)
[void](New-Vordering $fpV8 8 '2026-10-01' @(3..10 | ForEach-Object { "Gr $_" }))
[void](Invoke-Excel)
$kr1 = @(Get-Nooit $fpGr | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Kroonlijst' })
[void](New-Offerte $fpHe 'Offertes\offerte-herstel.pdf' '2024-01-10' @((New-PostJson 'Gr 1' 10000), (New-PostJson 'Gr 2' 10000), (New-PostJson 'Herstel goot' 5000), (New-PostJson 'Herstel pijp' 6000)))
[void](Invoke-Excel)
$kr2 = @(Get-Nooit $fpGr | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Kroonlijst' })
Test-That 'EXP-18 TASK-56 fix 2 a small Offerte with two names in common gives no version question and the Kroonlijst row (2.846,06) stays open' (
    $kr1.Count -eq 1 -and $kr2.Count -eq 1 -and $kr2[0].bedrag_cent -eq 284606 -and -not $kr2[0].afhandeling -and @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -match 'oudere versie' -and $_.document -in @($fpGr, $fpHe) }).Count -eq 0) (($kr2 | ConvertTo-Json -Compress))

# ---- fix 3: a row the user handled keeps his decision; a Post that becomes never charged later gets a new row
# Offerte Gamma: group G has G1, G2 (never charged) and G3 to G8 (charged by name). The user handles the group row. Vordering 9 is read
# again without the line of G7: G7 is never charged now. The handled row stays as it is; a new row "groep G (nieuw na Fout N)" names G7 only.
$fpGa = 'f6' * 32; $fpV9 = 'b9' * 32
[void](New-Offerte $fpGa 'Offertes\offerte-gamma.pdf' '2024-01-10' @(1..8 | ForEach-Object { New-PostJson "Gam $_" (10000 * $_) 'G' }))
[void](New-Vordering $fpV9 9 '2026-11-01' @(3..8 | ForEach-Object { "Gam $_" }))
[void](Invoke-Excel)
$gm = @(Get-Nooit $fpGa | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep G' })
[void](Invoke-Werkmap 'afhandeling' @('-Fout', [string]$gm[0].id, '-Afhandeling', 'vervallen, volgens de klant', '-Door', 'gebruiker'))
[void](New-Vordering $fpV9 9 '2026-11-01' @((3..6) + (8) | ForEach-Object { "Gam $_" }))
[void](Invoke-Excel)
[void](Invoke-Excel)
$gm2 = @(Get-Nooit $fpGa)
$gOld = @($gm2 | Where-Object { $_.id -eq $gm[0].id })
$gNew = @($gm2 | Where-Object { $_.wat_er_staat -eq "Nooit aangerekend: groep G (nieuw na Fout $($gm[0].id))" })
Test-That 'EXP-14 TASK-56 fix 3 the handled group row stays as the user left it, and the Post that became never charged gets its own new row (70.000 cent, once)' (
    $gm.Count -eq 1 -and $gOld.Count -eq 1 -and $gOld[0].afhandeling -eq 'Antwoord van de gebruiker: vervallen, volgens de klant' -and $gOld[0].bedrag_cent -eq 30000 -and $gNew.Count -eq 1 -and $gNew[0].bedrag_cent -eq 70000 -and -not $gNew[0].afhandeling -and $gNew[0].vraag -match 'Gam 7' -and $gNew[0].vraag -notmatch 'Gam 1' -and $gm2.Count -eq 2) (($gm2 | ForEach-Object { "$($_.wat_er_staat) $($_.bedrag_cent) $($_.afhandeling)" }) -join ' | ')

# ---- fix 7 and fix 8: the single rows that a group row takes over close with a true reason; the group name merges spellings; unpriced Posten are named
# Offerte Delta; Delta 4 to 6 are charged by name. First read: only Delta 1 (100,00, group Vloer) is never charged: its own row. Second read:
# Delta 2 (200,00, group VLOER) and Delta 3 (no price, group Vloer) join: one group row "groep Vloer" of 300,00 that says one Post has no price,
# and the own row of Delta 1 is closed with the reason that the group row took it in.
$fpDe = 'f7' * 32; $fpVa = 'ba' * 32
[void](New-Offerte $fpDe 'Offertes\offerte-delta.pdf' '2024-01-10' @((New-PostJson 'Delta 1' 10000 'Vloer'), (New-PostJson 'Delta 4' 10000), (New-PostJson 'Delta 5' 10000), (New-PostJson 'Delta 6' 10000)))
[void](New-Vordering $fpVa 10 '2026-11-02' @('Delta 4', 'Delta 5', 'Delta 6'))
[void](Invoke-Excel)
$d1 = @(Get-Nooit $fpDe | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Delta 1' })
[void](New-Offerte $fpDe 'Offertes\offerte-delta.pdf' '2024-01-10' @((New-PostJson 'Delta 1' 10000 'Vloer'), (New-PostJson 'Delta 2' 20000 'VLOER'), "{ `"pagina`": 1, `"tekst`": `"Delta 3`", `"postgroep`": `"Vloer`", `"btw_bp`": 600 }", (New-PostJson 'Delta 4' 10000), (New-PostJson 'Delta 5' 10000), (New-PostJson 'Delta 6' 10000)))
[void](Invoke-Excel)
$dg = @(Get-Nooit $fpDe)
$dGroup = @($dg | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: groep Vloer' })
$d1b = @($dg | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Delta 1' })
Test-That 'EXP-14 TASK-56 fix 8 groups Vloer and VLOER are one group; the sum leaves out the Post with no price and the question says so' (
    $dGroup.Count -eq 1 -and $dGroup[0].bedrag_cent -eq 30000 -and $dGroup[0].vraag -match 'zonder 1 Post\(en\) zonder prijs' -and $dGroup[0].vraag -match 'Delta 3') ($dg | ConvertTo-Json -Compress)
Test-That 'EXP-14 TASK-56 fix 7 the row of a Post that a group row takes over is closed with the reason "opgenomen in groepsrij N", not "aangerekend"' (
    $d1.Count -eq 1 -and $d1b.Count -eq 1 -and $d1b[0].afhandeling -eq "gesloten door het script: opgenomen in groepsrij $($dGroup[0].id)") ($d1b | ConvertTo-Json -Compress)

# ---- TASK-85 (EXP-18): an older photo version goes through the version question, never vervangen by the script
# As t67-r3 documenten 3 and 13: a photo of a Meetstaat (2024-01-05, uit_foto, 4 Posten, each linked by the Expert to the same Post of
# Offerte Gevel) and Offerte Gevel (2024-02-05, the same 4 Posten). No Vordering charges either. The photo is no Offerte by its name, so
# the never-charged check never looks at it. Expected: one version question on the photo, none on the Offerte, the photo stays actief.
# A photo whose Posten look like no other Document (Foto Los) gets no question.
$fpFo = 'f8' * 32; $fpGe = 'f9' * 32; $fpFl = 'fa' * 32
[void](New-Offerte $fpGe 'Offertes\2024-02-05 - Offerte Gevel.pdf' '2024-02-05' @((New-PostJson 'Gevel isolatie' 300000 'Gevel'), (New-PostJson 'Gevel stelling' 550000 'Gevel'), (New-PostJson 'Gevel goot' 71563 'Gevel'), (New-PostJson 'Gevel pijp' 83708 'Gevel')))
function New-Foto([string]$fp, [string]$kopie, [string]$datum, [string[]]$posts) {
    [void](Invoke-Werkmap 'document' @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', $kopie, '-Datum', $datum))
    return Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"uit_foto`": true, `"posten`": [ $($posts -join ', ') ] }"
}
$rf = New-Foto $fpFo 'Offertes\2024-01-05 - Meetstaat Gevel foto p2.jpg' '2024-01-05' @((New-PostJson 'Gevel isolatie' 300000 'Gevel'), (New-PostJson 'Gevel stelling' 550000 'Gevel'), (New-PostJson 'Gevel goot' 71563 'Gevel'), (New-PostJson 'Gevel pijp' 83708 'Gevel'))
$rfl = New-Foto $fpFl 'Offertes\2024-01-06 - Meetstaat Tuin foto.jpg' '2024-01-06' @((New-PostJson 'Tuin haag' 10000), (New-PostJson 'Tuin gras' 20000), (New-PostJson 'Tuin pad' 30000))
$rlf = @('Gevel isolatie', 'Gevel stelling', 'Gevel goot', 'Gevel pijp' | ForEach-Object { Link-Post $fpFo $_ $fpGe $_ })
$rx = Invoke-Excel
$fq = @(Get-Nooit $fpFo | Where-Object { $_.wat_er_staat -match 'is mogelijk een oudere versie van' })
$fotoDoc = @((Get-Waarden).documenten | Where-Object { $_.vingerafdruk -eq $fpFo })[0]
Test-That 'EXP-18 TASK-85 AC1 an older photo Document with the same Posten as a newer Document gets the version question (one, open, naming both)' (
    $rf.code -eq 0 -and $rx.code -eq 0 -and @($rlf | Where-Object { $_.code -ne 0 }).Count -eq 0 -and $fq.Count -eq 1 -and $fq[0].zekerheid -eq 'vermoeden' -and -not $fq[0].afhandeling -and
    $fq[0].wat_er_staat -match 'Meetstaat Gevel foto p2\.jpg' -and $fq[0].wat_er_staat -match 'Offerte Gevel\.pdf' -and $fq[0].vraag -match 'vervangen' -and $fq[0].waarom -match 'foto') "$(Show $rx) $(Show $rf) $(Get-Fouten $pc | Where-Object { $_.document -eq $fpFo } | ConvertTo-Json -Compress)"
Test-That 'EXP-18 TASK-85 AC1 the script never marks the photo vervangen itself: it stays actief until the user answers' ($fotoDoc.staat -eq 'actief') ($fotoDoc | ConvertTo-Json -Compress -Depth 2)
Test-That 'EXP-18 TASK-85 the newer Document and a photo that looks like no other get no version question' (
    $rfl.code -eq 0 -and @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -match 'oudere versie' -and $_.document -in @($fpGe, $fpFl) }).Count -eq 0) ''
[void](Invoke-Excel)
Test-That 'EXP-18 TASK-85 run again asks the photo question once (same Fout)' (@(Get-Nooit $fpFo | Where-Object { $_.wat_er_staat -match 'oudere versie' }).Count -eq 1 -and @(Get-Nooit $fpFo | Where-Object { $_.wat_er_staat -match 'oudere versie' })[0].id -eq $fq[0].id) ''
$rbf = Invoke-Werkmap 'bevestig' @('-Fout', [string]$fq[0].id, '-Antwoord', 'ja')
Test-That 'EXP-18 TASK-85 the photo question is the same version question: bevestig is refused' ($rbf.code -ne 0 -and $rbf.out -match 'vervangen') (Show $rbf)
# The user says yes: vervangen. The question closes by the script; a Fout copied onto the replaced photo is refused (AC2), and the script stores none on it.
$rvf = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpFo, '-Nieuw', $fpGe)
$rcf = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpFo, '-Pagina', '1', '-WatErStaat', 'Stelling 5.500,00 telt twee keer', '-Bedrag', '550000', '-Waarom', 'Zelfde fout als op de nieuwe versie.')
[void](Invoke-Excel)
$fAll = @(Get-Fouten $pc | Where-Object { $_.document -eq $fpFo })
Test-That 'EXP-18 TASK-85 AC2 no Fout is copied onto a Document marked vervangen: the verb fout refuses it and names the version that counts' (
    $rvf.code -eq 0 -and $rcf.code -ne 0 -and $rcf.out -match 'vervangen' -and $rcf.out -match 'Offerte Gevel\.pdf' -and @($fAll | Where-Object { $_.wat_er_staat -match 'Stelling' }).Count -eq 0) "$(Show $rvf) $(Show $rcf)"
Test-That 'EXP-18 TASK-85 AC2 after vervangen the photo has no open Fout: the question is closed by the script, no check stores a new one' (
    @($fAll | Where-Object { -not $_.afhandeling -and -not $_.antwoord }).Count -eq 0 -and @($fAll | Where-Object { $_.wat_er_staat -match 'oudere versie' -and $_.afhandeling -match '^gesloten door het script' }).Count -eq 1) ($fAll | ConvertTo-Json -Compress)
# A photo read again with other Posten is no longer like the newer Document: its open question closes by the script, it is not dropped.
# Foto Dak (2024-01-07) and Offerte Dak (2024-02-07): the same three names, no link (names cover all of both). Read again: three other names.
$fpFd = 'fb' * 32; $fpOd = 'fc' * 32
[void](New-Offerte $fpOd 'Offertes\2024-02-07 - Offerte Dak.pdf' '2024-02-07' @((New-PostJson 'Dak pannen' 100000), (New-PostJson 'Dak lat' 20000), (New-PostJson 'Dak folie' 30000)))
[void](New-Foto $fpFd 'Offertes\2024-01-07 - Meetstaat Dak foto.jpg' '2024-01-07' @((New-PostJson 'Dak pannen' 100000), (New-PostJson 'Dak lat' 20000), (New-PostJson 'Dak folie' 30000)))
[void](Invoke-Excel)
$dq1 = @(Get-Nooit $fpFd | Where-Object { $_.wat_er_staat -match 'oudere versie' })
[void](New-Foto $fpFd 'Offertes\2024-01-07 - Meetstaat Dak foto.jpg' '2024-01-07' @((New-PostJson 'Kelder pomp' 100000), (New-PostJson 'Kelder put' 20000), (New-PostJson 'Kelder deur' 30000)))
[void](Invoke-Excel)
$dq2 = @(Get-Nooit $fpFd | Where-Object { $_.wat_er_staat -match 'oudere versie' })
Test-That 'EXP-18 TASK-85 a photo question that is no longer asked (read again, other Posten) is closed by the script with its reason' (
    $dq1.Count -eq 1 -and -not $dq1[0].afhandeling -and $dq2.Count -eq 1 -and $dq2[0].id -eq $dq1[0].id -and $dq2[0].afhandeling -eq 'gesloten door het script: de foto lijkt niet meer op een nieuwere versie') "$($dq1 | ConvertTo-Json -Compress) $($dq2 | ConvertTo-Json -Compress)"
# fix round 1, point 3: the photo question of a Meetstaat names no Offerte (apart from the file names) and promises no never-charged check.
$fqText = (([string]$fq[0].vraag) + ' ' + ([string]$fq[0].waarom)).Replace('2024-02-05 - Offerte Gevel.pdf', '')
Test-That 'EXP-18 TASK-85 fix 1.3 the photo question of a Meetstaat says foto, names no Offerte and promises no never-charged check; excel names it a version question' (
    $fqText -match 'foto' -and $fqText -notmatch 'Offerte' -and $fqText -notmatch '(?i)nooit aangerekend' -and $rx.out -match 'Versievraag: \d+ vraag' -and $rx.out -notmatch 'of een Offerte een oudere versie is') "$fqText | $(Show $rx)"

# ---- fix round 1, point 1: the real order of t67-r3. The Expert stores Fouten on the photo while it is actief (82, 84 as copies of 81, 83 on
# the Offerte), then excel asks the question, then the user says yes (vervangen). Photo 'Meetstaat Ruwbouw foto p2' (2024-05-07, 4 Posten linked to
# Offerte Ruwbouw, 2024-06-09). On the Offerte: Fout R81 (btw 220,23, p2) and R83 (stelling 5.500,00, p2). On the photo, p1: R82 and R84 with the
# same texts and amounts, R85 only on the photo (123,45), and R86 a Vermoeden of 7,77 that the user answered (bevestig).
# Expected after vervangen: R82 closes "Vervangen door Fout R81", R84 "Vervangen door Fout R83"; R85 is a Vermoeden whose question names
# Offerte Ruwbouw; R86 keeps the answer and its level, with a note; R81 and R83 stay open.
$fpRf = 'fd' * 32; $fpRo = 'fe' * 32
$ruw = @((New-PostJson 'Ruw dak' 300000), (New-PostJson 'Ruw goot' 71563), (New-PostJson 'Ruw pijp' 83708), (New-PostJson 'Ruw stelling' 550000))
[void](New-Offerte $fpRo 'Offertes\2024-06-09 - Offerte Ruwbouw.pdf' '2024-06-09' $ruw)
[void](New-Foto $fpRf 'Offertes\2024-05-07 - Meetstaat Ruwbouw foto p2.jpg' '2024-05-07' $ruw)
[void]@('Ruw dak', 'Ruw goot', 'Ruw pijp', 'Ruw stelling' | ForEach-Object { Link-Post $fpRf $_ $fpRo $_ })
$btw = 'Totaal 74.143,93: btw 6% berekend op het bedrag voor de korting'
$stel = '43. Gevelbekleding 52.573,10 = regels 47.073,10 + stelling 5.500,00'
function Add-Fout([string]$fp, [string]$page, [string]$wat, [string]$cent, [string[]]$extra = @()) {
    $r = Invoke-Werkmap 'fout' (@('-Vingerafdruk', $fp, '-Pagina', $page, '-WatErStaat', $wat, '-Bedrag', $cent, '-Waarom', 'Uit het document, test.') + $extra)
    return [long][regex]::Match($r.out, 'Fout (\d+)').Groups[1].Value
}
$r81 = Add-Fout $fpRo '2' $btw '22023'; $r83 = Add-Fout $fpRo '2' $stel '550000'
$r82 = Add-Fout $fpRf '1' $btw '22023'; $r84 = Add-Fout $fpRf '1' $stel '550000'
$r85 = Add-Fout $fpRf '1' 'Handgeschreven meerprijs 123,45 alleen op de foto' '12345'
$r86 = Add-Fout $fpRf '1' 'Plinten 7,77 dubbel?' '777' @('-Zekerheid', 'vermoeden', '-Tekst', 'Staan de plinten twee keer?')
$rb86 = Invoke-Werkmap 'bevestig' @('-Fout', [string]$r86, '-Antwoord', 'ja, twee keer')
$rxR = Invoke-Excel
$rqR = @(Get-Nooit $fpRf | Where-Object { $_.wat_er_staat -match 'oudere versie' })
$rvR = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpRf, '-Nieuw', $fpRo)
$fr = @{}; foreach ($f in @(Get-Fouten $pc | Where-Object { $_.id -in @($r81, $r82, $r83, $r84, $r85, $r86) })) { $fr[[long]$f.id] = $f }
Test-That 'setup: the six Fouten are stored, excel asks the photo question, vervangen runs' (
    @($r81, $r82, $r83, $r84, $r85, $r86 | Where-Object { $_ -gt 0 }).Count -eq 6 -and $rb86 -and $rxR.code -eq 0 -and $rqR.Count -eq 1 -and $rvR.code -eq 0) "$r81 $r82 $r83 $r84 $r85 $r86 $(Show $rvR)"
Test-That 'EXP-10 TASK-85 fix 1.1 vervangen closes the copies on the photo against the Fouten on the version that counts (82 -> 81, 84 -> 83, same amount)' (
    ([string]$fr[$r82].afhandeling).StartsWith("Vervangen door Fout ${r81}:") -and ([string]$fr[$r84].afhandeling).StartsWith("Vervangen door Fout ${r83}:") -and
    $fr[$r82].bedrag_cent -eq 22023 -and $fr[$r84].bedrag_cent -eq 550000 -and -not $fr[$r81].afhandeling -and -not $fr[$r83].afhandeling -and $rvR.out -match '2 gesloten als Vervangen door') "$(Show $rvR) $($fr.Values | ConvertTo-Json -Compress)"
Test-That 'DB-05 TASK-85 extra the vervangen line names both counts as numbers (SQL || bound tighter than -, so the question count was empty)' ($rvR.out -match '\d+ Correctie\(s\) bevestigd; \d+ vraag/vragen') (Show $rvR)
Test-That 'EXP-18 TASK-85 fix 1.1 a Fout only on the photo is never dropped: it stays open as a Vermoeden whose question names the version that counts' (
    -not $fr[$r85].afhandeling -and $fr[$r85].zekerheid -eq 'vermoeden' -and $fr[$r85].vraag -match 'Offerte Ruwbouw\.pdf' -and $fr[$r85].vraag -match 'die geldt' -and $fr[$r85].bedrag_cent -eq 12345) ($fr[$r85] | ConvertTo-Json -Compress)
Test-That 'DB-09 TASK-85 fix 1.1 a Fout the user answered keeps his answer, its level and question; only a note is added' (
    -not $fr[$r86].afhandeling -and $fr[$r86].zekerheid -eq 'zeker' -and $fr[$r86].antwoord -eq 'ja, twee keer' -and $fr[$r86].vraag -eq 'Staan de plinten twee keer?' -and $fr[$r86].waarom -match 'is vervangen door') ($fr[$r86] | ConvertTo-Json -Compress)

# ---- fix round 1, point 2: a photo Offerte that a Vordering charges, with a newer Meetstaat: one set of pairs, so it is asked, not listed too.
# Photo 'Offerte Zolder foto' (2024-07-01, Offerte by name, 4 Posten in group ZL), 'Meetstaat Zolder' (2024-08-01, same names). Vordering 14 charges
# Zolder een (line linked). Expected: one version question (the photo text, with the never-charged promise: it is an Offerte), and no open
# never-charged row of the photo (they wait for the answer, with that reason).
$fpZf = 'ab' * 32; $fpZm = 'ac' * 32; $fpVz = 'ad' * 32
$zol = @((New-PostJson 'Zolder een' 10000 'ZL'), (New-PostJson 'Zolder twee' 20000 'ZL'), (New-PostJson 'Zolder drie' 30000 'ZL'), (New-PostJson 'Zolder vier' 40000 'ZL'))
[void](New-Foto $fpZf 'Offertes\2024-07-01 - Offerte Zolder foto.jpg' '2024-07-01' $zol)
[void](New-Offerte $fpZm 'Offertes\2024-08-01 - Meetstaat Zolder.pdf' '2024-08-01' $zol)
[void](New-Vordering $fpVz 14 '2026-12-01' @('Zolder lijn'))
[void](Link-Regel $fpVz 'Zolder lijn' $fpZf 'Zolder een')
[void](Invoke-Excel)
$zAll = @(Get-Nooit $fpZf)
$zq = @($zAll | Where-Object { $_.wat_er_staat -match 'oudere versie' })
$zOpen = @($zAll | Where-Object { $_.wat_er_staat -notmatch 'oudere versie' -and -not $_.afhandeling })
Test-That 'EXP-18 TASK-85 fix 1.2 a charged photo Offerte with a newer Meetstaat is asked once (photo text) and not listed: no open never-charged row' (
    $zq.Count -eq 1 -and -not $zq[0].afhandeling -and $zq[0].vraag -match 'foto' -and $zq[0].vraag -match '(?i)nooit aangerekend' -and $zOpen.Count -eq 0 -and
    @($zAll | Where-Object { $_.afhandeling -match 'aangerekend of valt weg' }).Count -eq 0) ($zAll | ConvertTo-Json -Compress)

# ---- fix round 1, point 4: on the same date the photo is the older one (t67-r3 documenten 5 and 6). The pdf is stored first (lower id).
$fpSp = 'ae' * 32; $fpSf = 'af' * 32
$sam = @((New-PostJson 'Sam afbraak' 2091847), (New-PostJson 'Sam ruwbouw' 3747566), (New-PostJson 'Sam hvac' 3696932))
[void](New-Offerte $fpSp 'Offertes\2024-09-01 - Samenvattende offerte.pdf' '2024-09-01' $sam)
[void](New-Foto $fpSf 'Offertes\2024-09-01 - Samenvattende offerte 2.0 foto.jpg' '2024-09-01' $sam)
[void](Invoke-Excel)
$sq = @(Get-Nooit $fpSf | Where-Object { $_.wat_er_staat -match 'oudere versie' })
Test-That 'EXP-18 TASK-85 fix 1.4 a photo of the same date as another Document is the older one: it is asked, the pdf is not' (
    $sq.Count -eq 1 -and $sq[0].waarom -match 'dezelfde dag' -and @(Get-Nooit $fpSp | Where-Object { $_.wat_er_staat -match 'oudere versie' }).Count -eq 0) ($sq | ConvertTo-Json -Compress)

# ---- fix round 1, point 6: a photo with no date is asked both ways (never "ouder"); a photo read again with 0 Posten closes its question.
$fpNf = 'a0' * 32; $fpNo = 'a9' * 32
$kel = @((New-PostJson 'Kel pomp' 10000), (New-PostJson 'Kel put' 20000), (New-PostJson 'Kel deur' 30000))
[void](New-Offerte $fpNo 'Offertes\2024-10-01 - Offerte Kelder.pdf' '2024-10-01' $kel)
[void](Invoke-Werkmap 'document' @('-Project', $pc, '-Vingerafdruk', $fpNf, '-Kopie', 'Offertes\Meetstaat Kelder foto.jpg'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpNf`", `"uit_foto`": true, `"posten`": [ $($kel -join ', ') ] }")
[void](Invoke-Excel)
$nq = @(Get-Nooit $fpNf | Where-Object { $_.wat_er_staat -match 'oudere versie' })
Test-That 'EXP-18 TASK-85 fix 1.6 a photo with no date is asked both ways: which one is the newest, vervangen in either direction; never "ouder"' (
    $nq.Count -eq 1 -and $nq[0].vraag -match 'welke is de nieuwste' -and $nq[0].vraag -match "-Vingerafdruk $fpNo -Nieuw $fpNf" -and $nq[0].vraag -match "-Vingerafdruk $fpNf -Nieuw $fpNo" -and
    $nq[0].waarom -notmatch 'is ouder|ouder \(datum|datum onbekend' -and $nq[0].waarom -match 'geen datum') ($nq | ConvertTo-Json -Compress)
$r0 = Save-Lezing "{ `"vingerafdruk`": `"$fpNf`", `"uit_foto`": true, `"posten`": [], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal`", `"gedrukt_cent`": 60000 } ] }"
[void](Invoke-Excel)
$nq2 = @(Get-Nooit $fpNf | Where-Object { $_.wat_er_staat -match 'oudere versie' })
Test-That 'EXP-18 TASK-85 fix 1.6 a photo read again with 0 Posten: its question closes by the script (exact text), it is not dropped' (
    $r0.code -eq 0 -and $nq2.Count -eq 1 -and $nq2[0].id -eq $nq[0].id -and $nq2[0].afhandeling -eq 'gesloten door het script: de foto lijkt niet meer op een nieuwere versie') "$(Show $r0) $($nq2 | ConvertTo-Json -Compress)"

# ---- fix round 1, point 5: the refusal of a Fout on a vervangen Document is not for a Vordering copy (their own path): it is still stored.
$fpC1 = 'a7' * 32; $fpC2 = 'a8' * 32
[void](New-Vordering $fpC1 15 '2026-12-02' @('Kopie lijn'))
[void](New-Vordering $fpC2 16 '2026-12-03' @('Kopie lijn'))
$rvc = Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpC1, '-Nieuw', $fpC2)
$rfc = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpC1, '-Pagina', '1', '-WatErStaat', 'Kopie lijn 100,00 te veel', '-Bedrag', '10000', '-Waarom', 'Uit het document, test.')
Test-That 'EXP-10 TASK-85 fix 1.5 a Fout on a vervangen Vordering copy is still stored' ($rvc.code -eq 0 -and $rfc.code -eq 0 -and $rfc.out -match 'opgeslagen') "$(Show $rvc) $(Show $rfc)"

# ---- TASK-97 (EXP-10, EXP-18): a Post that an OPEN koppeling question names is not raised as never charged; nothing else is hidden
# Offerte Staalwerk (signed 2024-01-10), own Project. Vordering 1 charges Vloerplaat (linked) and has four lines no Post is linked to:
#   Staal lijn (question 1 names Profielstaal balk 4.369,19 and Profielstaal ligger 1.096,82: the whole group Staal)
#   Membraan lijn (question 2 names Membraanlaag vocht 48,38 only; Dakrand beschot 43,00 of the same group Rest is not named)
#   Goot lijn (question 3 names Goot zink but with 120,00: other money than the Post's 75,00)
#   Plint lijn (question 4 offers Plintenstrook at 250,00, the amount of Plint eik: not the whole word Plint)
#   Kozijn lijn (question 5 mentions Dakrand beschot (43,00) only as background; its options are Kozijn buiten and a new post)
$pc = 'TS97-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Vragen', '-Code', $pc))
$fpS = '91' * 32; $fpVS = '92' * 32
[void](New-Offerte $fpS 'Offertes\2024-01-10 - Offerte Staalwerk.pdf' '2024-01-10' @(
    (New-PostJson 'Profielstaal balk' 436919 'Staal'), (New-PostJson 'Profielstaal ligger' 109682 'Staal'),
    (New-PostJson 'Dakrand beschot' 4300 'Rest'), (New-PostJson 'Membraanlaag vocht' 4838 'Rest'),
    (New-PostJson 'Goot zink' 7500), (New-PostJson 'Plint eik' 25000), (New-PostJson 'Vloerplaat' 10000 'Vloer')))
[void](New-Vordering $fpVS 1 '2026-03-01' @('Vloerplaat lijn', 'Staal lijn', 'Membraan lijn', 'Goot lijn', 'Plint lijn', 'Kozijn lijn'))
[void](Link-Regel $fpVS 'Vloerplaat lijn' $fpS 'Vloerplaat')
[void](Invoke-Excel)
function Get-Rows97 { return @(Get-Nooit $fpS | Where-Object { $_.wat_er_staat -notmatch 'oudere versie' }) }
function Get-Row97([string]$what) { return @(Get-Rows97 | Where-Object { $_.wat_er_staat -eq $what }) }
$b97 = Get-Rows97
Test-That 'TASK-97 setup: with no question the groups Staal (5.466,01) and Rest (91,38), Goot zink and Plint eik are raised' (
    $b97.Count -eq 4 -and (Get-Row97 'Nooit aangerekend: groep Staal')[0].bedrag_cent -eq 546601 -and (Get-Row97 'Nooit aangerekend: groep Rest')[0].bedrag_cent -eq 9138) (($b97 | ForEach-Object { $_.wat_er_staat }) -join ' | ')
function Ask-Regel97([string]$regel, [string]$text) { return Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpVS, '-Tekst', $text, '-Tabel', 'vorderingsregels', '-Rij', (Get-RegelId $fpVS $regel)) }
$q1 = Ask-Regel97 'Staal lijn' 'Vordering 1 rekent Staal lijn 4.806,10 in een keer aan. Bij welke post hoort dat: Profielstaal balk (4.369,19), Profielstaal ligger (1.096,82), een nieuwe post, of weet je het niet?'
$q2 = Ask-Regel97 'Membraan lijn' 'Vordering 1 rekent Membraan lijn 48,38 aan. Bij welke post hoort het: Membraanlaag vocht (48,38), een nieuwe post, of weet je het niet?'
$q3 = Ask-Regel97 'Goot lijn' 'Vordering 1 rekent Goot zink 120,00 aan. Bij welke post hoort dat, of weet je het niet?'
$q4 = Ask-Regel97 'Plint lijn' 'Vordering 1 rekent Plint lijn 250,00 aan. Bij welke post hoort dat: Plintenstrook (250,00), een nieuwe post, of weet je het niet?'
$q5 = Ask-Regel97 'Kozijn lijn' 'Vordering 1 rekent Kozijn lijn 80,00 aan; Dakrand beschot (43,00) staat al in de Offerte. Bij welke post hoort dat: Kozijn buiten (80,00), een nieuwe post, of weet je het niet?'
Test-That 'TASK-97 setup: five open questions are stored' (($q1.code + $q2.code + $q3.code + $q4.code + $q5.code) -eq 0) "$(Show $q1) $(Show $q2)"
[void](Invoke-Excel)
$staal = @(Get-Row97 'Nooit aangerekend: groep Staal')
Test-That 'TASK-97 AC1 the group Staal, both Posten named in an open koppeling question, is not raised: its row is closed by the script and says why' (
    $staal.Count -eq 1 -and $staal[0].afhandeling -match '^gesloten door het script' -and $staal[0].afhandeling -match 'vraag') ($staal | ConvertTo-Json -Compress)
$rest = @(Get-Row97 'Nooit aangerekend: groep Rest')
Test-That 'TASK-97 AC1 the group Rest is still raised for the Post the question does not name (Dakrand beschot 43,00 only)' (
    $rest.Count -eq 1 -and -not $rest[0].afhandeling -and $rest[0].bedrag_cent -eq 4300 -and $rest[0].vraag -match 'Dakrand beschot' -and $rest[0].vraag -notmatch 'Membraanlaag') ($rest | ConvertTo-Json -Compress)
Test-That 'TASK-97 a Post named with another amount (Goot zink 120,00 against 75,00) stays raised: other money hides nothing' (@(Get-Row97 'Nooit aangerekend: Goot zink').Count -eq 1 -and -not (Get-Row97 'Nooit aangerekend: Goot zink')[0].afhandeling) ''
Test-That 'TASK-97 a Post whose amount an option has with another word (Plint eik 250,00 against Plintenstrook 250,00: not the whole word) stays raised' (@(Get-Row97 'Nooit aangerekend: Plint eik').Count -eq 1 -and -not (Get-Row97 'Nooit aangerekend: Plint eik')[0].afhandeling) ''
Test-That 'TASK-97 a Post that a question only mentions as background (Dakrand beschot (43,00) outside the answer options) is not hidden' (
    @(Get-Row97 'Nooit aangerekend: groep Rest').Count -eq 1 -and (Get-Row97 'Nooit aangerekend: groep Rest')[0].bedrag_cent -eq 4300 -and (Get-Row97 'Nooit aangerekend: groep Rest')[0].vraag -match 'Dakrand beschot') ''
$wait = @(Get-Rows97 | Where-Object { $_.wat_er_staat -match 'Profielstaal' })
Test-That 'TASK-97 EXP-18 a waiting Post never vanishes: each of the two Posten of group Staal has its own row, closed by the script and naming the open question' (
    $wait.Count -eq 2 -and @($wait | Where-Object { $_.afhandeling -match '^gesloten door het script: wacht op het antwoord op een open vraag' -and $_.vraag -match 'open vraag' }).Count -eq 2) ($wait | ConvertTo-Json -Compress)
# Goot zink is charged for real (its line is linked) while the questions stay open: its row closes for that reason, not for a question.
[void](Link-Regel $fpVS 'Goot lijn' $fpS 'Goot zink')
[void](Invoke-Excel)
$goot = @(Get-Row97 'Nooit aangerekend: Goot zink')
Test-That 'TASK-97 the question text closes only the rows that wait for a question: a Post charged since keeps the plain reason' (
    $goot.Count -eq 1 -and $goot[0].afhandeling -match 'inmiddels aangerekend' -and $goot[0].afhandeling -notmatch 'vraag') ($goot | ConvertTo-Json -Compress)
# The user answers question 1 (the Post is not the one): the row comes back, the same Fout, with the whole amount.
$ans = Invoke-Werkmap 'beantwoord' @('-Vraag', [regex]::Match($q1.out, 'Vraag (\d+)').Groups[1].Value, '-Antwoord', 'een nieuwe post')
[void](Invoke-Excel)
$staal2 = @(Get-Row97 'Nooit aangerekend: groep Staal')
Test-That 'TASK-97 an answered question hides nothing: the group Staal is raised again (same Fout, open, 5.466,01)' (
    $ans.code -eq 0 -and $staal2.Count -eq 1 -and $staal2[0].id -eq $staal[0].id -and $staal2[0].zekerheid -eq 'vraag' -and -not $staal2[0].afhandeling -and $staal2[0].bedrag_cent -eq 546601 -and
    @(Get-Rows97 | Where-Object { $_.wat_er_staat -match 'Profielstaal' -and $_.afhandeling -match 'wacht op het antwoord' }).Count -eq 0) "$(Show $ans) $($staal2 | ConvertTo-Json -Compress)"
# Question 2 is moot once its line is linked to another Post: Membraanlaag vocht is raised again with Dakrand beschot (91,38).
[void](Link-Regel $fpVS 'Membraan lijn' $fpS 'Vloerplaat')
[void](Invoke-Excel)
$rest2 = @(Get-Row97 'Nooit aangerekend: groep Rest')
Test-That 'TASK-97 a question whose line is linked since is closed: the Post it named is raised again (group Rest 91,38)' (
    $rest2.Count -eq 1 -and $rest2[0].id -eq $rest[0].id -and $rest2[0].bedrag_cent -eq 9138 -and $rest2[0].vraag -match 'Membraanlaag vocht') ($rest2 | ConvertTo-Json -Compress)

# ---- TASK-112 (EXP-18): an open koppeling question on a FACTUUR line holds back the Post it offers, like one on a Vordering line
# Offerte Facturen (own Project): Vloerplaat and Dakplaat (charged by Vordering 1, linked: half of the Posten, so the check runs), Profielstaal balk 4.369,19 and Goot zink 75,00 (never charged).
# The Factuur has one line, Staalwerk ligger 4.369,19, with no Post. Before the question: Profielstaal balk is raised. With the open question
# on the Factuur line that offers Profielstaal balk (4.369,19): its row is closed by the script and names the question; Goot zink stays raised.
$pc = 'TS112-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Factuurvraag', '-Code', $pc))
$fpO112 = 'd3' * 32; $fpV112 = 'd4' * 32; $fpF112 = 'd5' * 32
[void](New-Offerte $fpO112 'Offertes\2024-01-10 - Offerte Facturen.pdf' '2024-01-10' @((New-PostJson 'Vloerplaat' 10000), (New-PostJson 'Dakplaat' 20000), (New-PostJson 'Profielstaal balk' 436919), (New-PostJson 'Goot zink' 7500)))
[void](New-Vordering $fpV112 1 '2026-03-01' @('Vloerplaat lijn', 'Dakplaat lijn'))
[void](Link-Regel $fpV112 'Vloerplaat lijn' $fpO112 'Vloerplaat')
[void](Link-Regel $fpV112 'Dakplaat lijn' $fpO112 'Dakplaat')
[void](Invoke-Werkmap 'document' @('-Project', $pc, '-Vingerafdruk', $fpF112, '-Kopie', 'Facturen\2026-03-05 - Factuur 25700088 - Vordering 1.pdf', '-Datum', '2026-03-05'))
$sf112 = (Save-Lezing "{ `"vingerafdruk`": `"$fpF112`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Staalwerk ligger`", `"prijs_cent`": 436919, `"btw_bp`": 600 } ] }")
[void](Invoke-Excel)
$before112 = @(Get-Nooit $fpO112 | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Profielstaal balk' })
Test-That 'TASK-112 setup: with no question the Post Profielstaal balk is raised as never charged' ($before112.Count -eq 1 -and -not $before112[0].afhandeling) "$(Show $sf112) $($before112 | ConvertTo-Json -Compress) $((Get-Nooit $fpO112 | ForEach-Object { $_.wat_er_staat }) -join ' | ')"
$qf112 = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpF112, '-Tekst', 'Factuur 25700088 rekent Staalwerk ligger 4.369,19 aan. Bij welke post hoort dat: Profielstaal balk (4.369,19), een nieuwe post, of weet je het niet?', '-Tabel', 'posten', '-Rij', (Invoke-Bulk "SELECT p.id FROM posten p JOIN documenten d ON d.id = p.document_id WHERE d.vingerafdruk = '$fpF112';"))
[void](Invoke-Excel)
$after112 = @(Get-Nooit $fpO112 | Where-Object { $_.wat_er_staat -match 'Profielstaal balk' })
$goot112 = @(Get-Nooit $fpO112 | Where-Object { $_.wat_er_staat -eq 'Nooit aangerekend: Goot zink' })
Test-That 'TASK-112 an open koppeling question on a Factuur line holds back the Post it offers (row closed by the script, names the question); another Post stays raised' (
    $qf112.code -eq 0 -and $after112.Count -eq 1 -and $after112[0].afhandeling -match '^gesloten door het script' -and $after112[0].afhandeling -match 'vraag' -and $goot112.Count -eq 1 -and -not $goot112[0].afhandeling) "$(Show $qf112) $($after112 | ConvertTo-Json -Compress)"

"----"
if ($fail -gt 0) { "$fail FAILED"; exit 1 }
"all passed"
exit 0
