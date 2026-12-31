# Tests scripts\assistent.ps1 of the expertise plugin at seam S2 (DB-01, DB-02, DB-03, DB-07, DB-08, EXP-11, EXP-15,
# INS-06): the database in a made-up work folder. Every value here is made up; no dossier data.
# Expected tables and fields come from the plan, section 10. Windows PowerShell 5.1 compatible; ASCII only.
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
$sqlite = $env:ASSISTENT_SQLITE3
$e = [char]0x00E9
# The long form of the temp folder: an 8.3 name (with ~) is no full path for the script, so it would refuse it.
Add-Type -Namespace TestAssistent -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestAssistent.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('assistent-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base "werkmap caf$e"
$db = Join-Path $w 'assistent.db'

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

# Reads the file's layout straight from SQLite: DB-01 is a rule about the file itself.
function Get-Columns([string]$table) {
    $psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch -separator | `"$db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.WriteLine("SELECT name, type FROM pragma_table_info('$table');"); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    return @($out -split "`r?`n" | Where-Object { $_ })
}

function Reset-Werkmap {
    if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
    [void][IO.Directory]::CreateDirectory($w)
}

# ---- DB-01, INS-06: the database and its tables
Reset-Werkmap
$r = Invoke-Werkmap 'aanmaken'
Test-That 'DB-01 aanmaken makes assistent.db' ($r.code -eq 0 -and [IO.File]::Exists($db)) "code=$($r.code) out=$($r.out) err=$($r.err)"
Test-That 'DB-01 the database file is hidden' ([IO.File]::Exists($db) -and [bool]([IO.File]::GetAttributes($db) -band [IO.FileAttributes]::Hidden))
# The tables of plan section 10, in its own words.
$tables = @('instellingen', 'namen', 'categorieen', 'firmas', 'rollen', 'klanten', 'projecten', 'documenten', 'posten',
    'vorderingen', 'vorderingsregels', 'totalen', 'facturen', 'fouten', 'correcties')
$all = @()
foreach ($t in $tables) {
    $cols = Get-Columns $t
    Test-That "DB-01 table $t exists" ($cols.Count -gt 0)
    $all += $cols | ForEach-Object { "$t.$_" }
}
$money = @($all | Where-Object { $_ -match '_cent\|' })
# Section 10 gives amounts to these tables: price, amount, printed amount, excl. VAT and VAT, amount.
$moneyTables = @('posten', 'vorderingsregels', 'totalen', 'facturen', 'fouten')
$missing = @($moneyTables | Where-Object { $t = $_; -not ($money | Where-Object { $_.StartsWith("$t.") }) })
Test-That 'DB-01 each money table has amounts, all whole cents' ($missing.Count -eq 0 -and -not ($money | Where-Object { $_ -notmatch '\|INTEGER$' })) ("missing: $missing; " + ($money -join ', '))
$banned = @($all | Where-Object { $_.Split('|')[0].Split('.')[1] -match '(?i)tota|som|sum|incl|tvac|ttc' })
Test-That 'DB-01 no column holds a total, a sum or an amount incl. VAT' ($banned.Count -eq 0) ($banned -join ', ')
$r = Invoke-Werkmap 'aanmaken'
Test-That 'DB-01 aanmaken again keeps the database' ($r.code -eq 0 -and (Get-Columns 'klanten').Count -gt 0) "code=$($r.code) out=$($r.out) err=$($r.err)"

# ---- DB-02: no double rows; two Klanten may share a name
function New-Klant([string]$naam) {
    $r = Invoke-Werkmap 'klant' @('-Naam', $naam)
    if ($r.out -match 'Klant (\d+)') { return $Matches[1] } else { return "geen: $($r.out) $($r.err)" }
}
$fp1 = 'a' * 64; $fp2 = 'b' * 64; $fp3 = 'c' * 64
$k1 = New-Klant "Jansen-Caf$e"
$k2 = New-Klant "Jansen-Caf$e"
Test-That 'DB-02 two Klanten may share a name' ($k1 -match '^\d+$' -and $k2 -match '^\d+$' -and $k1 -ne $k2) "$k1 / $k2"
$r = Invoke-Werkmap 'project' @('-Klant', $k1, '-Naam', 'Verbouwing', '-Code', 'TS12-PRO')
Test-That 'DB-02 a Project is made' ($r.code -eq 0) "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'project' @('-Klant', $k2, '-Naam', 'Badkamer', '-Code', 'TS12-PRO')
Test-That 'DB-02 a second Project with the same Projectcode is refused' ($r.code -eq 1 -and $r.out -match 'TS12-PRO') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'project' @('-Klant', $k2, '-Naam', 'Badkamer', '-Code', 'TS14-PRO')
Test-That 'DB-02 another Projectcode is fine' ($r.code -eq 0) "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'document' @('-Project', 'TS12-PRO', '-Vingerafdruk', $fp1, '-Kopie', "$w\offerte.pdf")
Test-That 'DB-02 a Document is registered' ($r.code -eq 0) "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'document' @('-Project', 'TS14-PRO', '-Vingerafdruk', $fp1.ToUpperInvariant(), '-Kopie', "$w\kopie.pdf")
Test-That 'DB-02 a second row with the same fingerprint is refused' ($r.code -eq 1 -and $r.out -match 'vingerafdruk') "code=$($r.code) out=$($r.out)"
foreach ($fp in @($fp2, $fp3)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS12-PRO', '-Vingerafdruk', $fp)) }

# ---- DB-07, DB-08: storing a Document's read data
$n = 0
function Write-Lezing([string]$json) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return $path
}
function Save-Lezing([string]$json) { return Invoke-Werkmap 'opslaan' @('-Bestand', (Write-Lezing $json)) }
# What is stored for a Document, read back through the script, as one line per row.
function Get-Lezing([string]$fp) {
    $r = Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fp)
    if ($r.code -ne 0) { return "fout: $($r.out) $($r.err)" }
    $l = $r.out | ConvertFrom-Json
    $rows = @("staat=$($l.leesstaat)")
    $rows += @($l.posten | ForEach-Object { "post $($_.pagina)|$($_.nummer)|$($_.tekst)|$($_.prijs_cent)|$($_.btw_bp)|$($_.korting_bp)|$($_.soort)|$($_.meegeteld)|$($_.waarom_niet)" })
    $rows += @($l.totalen | ForEach-Object { "totaal $($_.pagina)|$($_.label)|$($_.gedrukt_cent)" })
    if ($l.vordering) {
        $rows += "vordering $($l.vordering.project)|$($l.vordering.nummer)|$($l.vordering.datum)"
        $rows += @($l.vordering.regels | ForEach-Object { "regel $($_.pagina)|$($_.tekst)|$($_.aandeel_bp)|$($_.bedrag_cent)|$($_.btw_bp)" })
    }
    return $rows -join "`n"
}
$offerte = @"
{ "vingerafdruk": "$fp1",
  "posten": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Afbraak keuken caf$e", "prijs_cent": 125000, "btw_bp": 600, "soort": "offerte" },
    { "pagina": 1, "nummer": "1.2", "tekst": "Stopcontact", "prijs_cent": 4550, "btw_bp": 600 },
    { "pagina": 1, "nummer": "1.2", "tekst": "Stopcontact", "prijs_cent": 4550, "btw_bp": 600 },
    { "pagina": 2, "nummer": "2.1", "tekst": "Optie dakraam", "prijs_cent": 98000, "btw_bp": 2100, "korting_bp": 500, "meegeteld": false, "waarom_niet": "optie" }
  ],
  "totalen": [ { "pagina": 2, "label": "Totaal excl. btw", "gedrukt_cent": 134100 } ] }
"@
$r = Save-Lezing $offerte
Test-That 'DB-08 the read data of a Document is stored' ($r.code -eq 0) "code=$($r.code) out=$($r.out) err=$($r.err)"
$expected = @"
staat=gelezen
post 1|1.1|Afbraak keuken caf$e|125000|600||offerte|True|
post 1|1.2|Stopcontact|4550|600||offerte|True|
post 1|1.2|Stopcontact|4550|600||offerte|True|
post 2|2.1|Optie dakraam|98000|2100|500|offerte|False|optie
totaal 2|Totaal excl. btw|134100
"@ -replace "`r", ''
$got = Get-Lezing $fp1
Test-That 'DB-08 two equal lines in one Document both stay' ($got -ceq $expected) "got:`n$got"
$r = Save-Lezing $offerte
Test-That 'DB-08 loading the same read data twice gives the same database' ($r.code -eq 0 -and (Get-Lezing $fp1) -ceq $expected) (Get-Lezing $fp1)
$herlezing = @"
{ "vingerafdruk": "$fp1",
  "posten": [ { "pagina": 1, "nummer": "1.1", "tekst": "Afbraak keuken", "prijs_cent": 120000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Totaal", "gedrukt_cent": 120000 } ] }
"@
$r = Save-Lezing $herlezing
$expected = "staat=gelezen`npost 1|1.1|Afbraak keuken|120000|600||offerte|True|`ntotaal 1|Totaal|120000"
Test-That 'DB-07 a re-read replaces the earlier read data of that Document' ($r.code -eq 0 -and (Get-Lezing $fp1) -ceq $expected) (Get-Lezing $fp1)

$vordering = @"
{ "vingerafdruk": "$fp2",
  "vordering": { "project": "TS12-PRO", "nummer": 1, "datum": "2026-03-01",
    "regels": [ { "pagina": 1, "tekst": "Afbraak keuken", "aandeel_bp": 5000, "bedrag_cent": 60000, "btw_bp": 600 } ] },
  "totalen": [ { "pagina": 1, "label": "Te betalen", "gedrukt_cent": 63600 } ] }
"@
$r = Save-Lezing $vordering
$expected = "staat=gelezen`ntotaal 1|Te betalen|63600`nvordering TS12-PRO|1|2026-03-01`nregel 1|Afbraak keuken|5000|60000|600"
Test-That 'DB-08 a Vordering with its lines is stored' ($r.code -eq 0 -and (Get-Lezing $fp2) -ceq $expected) "code=$($r.code) out=$($r.out) got: $(Get-Lezing $fp2)"
$tweede = $vordering.Replace($fp2, $fp3).Replace('"nummer": 1', '"nummer": 2')
$r = Save-Lezing $tweede
$before = Get-Lezing $fp3
Test-That 'DB-08 a second Vordering is stored' ($r.code -eq 0 -and $before -match 'vordering TS12-PRO\|2\|') "code=$($r.code) out=$($r.out) got: $before"
# A re-read whose Vordering number clashes fails after its old lines were already removed inside the transaction.
$botsing = $vordering.Replace($fp2, $fp3).Replace('"aandeel_bp": 5000', '"aandeel_bp": 4000')
$r = Save-Lezing $botsing
Test-That 'DB-02 a second Vordering with the same Project and number is refused' ($r.code -eq 1 -and $r.out -match 'Vordering met dit nummer') "code=$($r.code) out=$($r.out)"
Test-That 'DB-08 a stop halfway leaves the database as before' ((Get-Lezing $fp3) -ceq $before) (Get-Lezing $fp3)
$r = Save-Lezing $herlezing.Replace('"prijs_cent": 120000', '"prijs_cent": 1200.5')
Test-That 'DB-01 an amount that is not whole cents is refused' ($r.code -eq 1 -and (Get-Lezing $fp1) -match '\|120000\|') "code=$($r.code) out=$($r.out)"
$r = Save-Lezing $herlezing.Replace('"prijs_cent": 120000', '"prijs_cent": "1.200,00"')
Test-That 'DB-01 an amount as text is refused' ($r.code -eq 1 -and (Get-Lezing $fp1) -match '\|120000\|') "code=$($r.code) out=$($r.out)"
$r = Save-Lezing $herlezing.Replace('"prijs_cent"', '"prijs"')
Test-That 'DB-08 an unknown field is refused' ($r.code -eq 1 -and (Get-Lezing $fp1) -match '\|120000\|') "code=$($r.code) out=$($r.out)"
$r = Save-Lezing $herlezing.Replace($fp1, ('d' * 64))
Test-That 'DB-08 read data of an unknown Document is refused' ($r.code -eq 1) "code=$($r.code) out=$($r.out)"

# Two loads at once: both wait their turn and both are stored.
$fp5 = '5' * 64; $fp6 = '6' * 64
foreach ($fp in @($fp5, $fp6)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS14-PRO', '-Vingerafdruk', $fp)) }
$jobs = foreach ($fp in @($fp5, $fp6)) {
    $file = Write-Lezing $offerte.Replace($fp1, $fp)
    $p = Start-Process powershell -PassThru -NoNewWindow -RedirectStandardOutput "$file.out" -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$Script`"", 'opslaan', '-Werkmap', "`"$w`"", '-Bestand', "`"$file`"")
    [void]$p.Handle  # without this, Windows PowerShell 5.1 loses the exit code
    $p
}
$jobs | ForEach-Object { $_.WaitForExit() }
$both = ($jobs | Where-Object { $_.ExitCode -ne 0 }).Count -eq 0 -and (Get-Lezing $fp5) -match 'Optie dakraam' -and (Get-Lezing $fp6) -match 'Optie dakraam'
Test-That 'DB-08 two loads at once are both stored' $both (Get-Lezing $fp6)

# ---- DB-03: the check reports a Vordering whose Project differs from its Document's Project
$r = Invoke-Werkmap 'controle'
Test-That 'DB-03 the check finds nothing when the Projects match' ($r.code -eq 0 -and $r.out -match 'Geen problemen' -and $r.out -notmatch 'Vordering') "code=$($r.code) out=$($r.out) err=$($r.err)"
$fp4 = 'e' * 64
[void](Invoke-Werkmap 'document' @('-Project', 'TS14-PRO', '-Vingerafdruk', $fp4, '-Kopie', "$w\vordering 3.pdf"))
$r = Save-Lezing $vordering.Replace($fp2, $fp4).Replace('"nummer": 1', '"nummer": 3')
Test-That 'DB-03 a Vordering may name another Project than its Document' ($r.code -eq 0) "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'controle'
$lines = @($r.out -split "`r?`n" | Where-Object { $_ -match 'Vordering' })
Test-That 'DB-03 the check reports that Vordering, with both Projects' ($r.code -eq 0 -and $lines.Count -eq 1 -and $lines[0] -match 'Vordering 3' -and $lines[0] -match 'TS12-PRO' -and $lines[0] -match 'TS14-PRO') "code=$($r.code) out=$($r.out)"

# ---- DB-02: a Vordering number with a sub-number (7, 7.1, 7.2): each is its own Vordering of the Project
function Get-Fase([string]$fp) { $l = (Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fp)).out | ConvertFrom-Json; return [string]$l.vordering.fase }
$fp7 = '7' * 64; $fp71 = '8' * 64; $fp72 = '9' * 64
foreach ($fp in @($fp7, $fp71, $fp72)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS12-PRO', '-Vingerafdruk', $fp)) }
$r7 = Save-Lezing $vordering.Replace($fp2, $fp7).Replace('"nummer": 1', '"nummer": 7')
$r71 = Save-Lezing $vordering.Replace($fp2, $fp71).Replace('"nummer": 1', '"nummer": "7.1"')
$r72 = Save-Lezing $vordering.Replace($fp2, $fp72).Replace('"nummer": 1', '"nummer": "7.2"')
Test-That 'DB-02 Vordering 7, 7.1 and 7.2 of one Project are stored side by side' (($r7.code + $r71.code + $r72.code) -eq 0) "$($r7.out) $($r71.out) $($r72.out)"
Test-That 'DB-02 each of 7, 7.1 and 7.2 is read back with its own number' ((Get-Lezing $fp7) -match 'vordering TS12-PRO\|7\|' -and (Get-Lezing $fp71) -match 'vordering TS12-PRO\|7\.1\|' -and (Get-Lezing $fp72) -match 'vordering TS12-PRO\|7\.2\|') "$(Get-Lezing $fp7) / $(Get-Lezing $fp71) / $(Get-Lezing $fp72)"
$r = Save-Lezing $vordering.Replace($fp2, $fp72).Replace('"nummer": 1', '"nummer": "7.1"')
Test-That 'DB-02 a second Vordering 7.1 of the Project is refused' ($r.code -eq 1 -and $r.out -match 'Vordering met dit nummer' -and (Get-Lezing $fp72) -match '\|7\.2\|') "code=$($r.code) out=$($r.out)"
$bad = @('"7.01"', '"7."', '"07"', '"7.1.1"', '"7,1"', '"0"', '7.1', '"7.0"', '" 7"', '0', '-7', '"1234567"', '"7.1000"')
$taken = @($bad | Where-Object { (Save-Lezing $vordering.Replace($fp2, $fp72).Replace('"nummer": 1', "`"nummer`": $_")).code -ne 1 })
Test-That 'DB-02 a Vordering number must be a whole number with at most one sub-number, no leading zero, given as text' ($taken.Count -eq 0 -and (Get-Lezing $fp72) -match '\|7\.2\|') "taken: $taken"
$r = Invoke-Werkmap 'fase' @('-Project', 'TS12-PRO', '-Nummer', '7.1', '-Fase', 'verstuurd')
Test-That 'EXP-11 the fase verb finds Vordering 7.1 by its number, and only that one' ($r.code -eq 0 -and $r.out -match 'Vordering 7\.1 ' -and (Get-Fase $fp71) -eq 'verstuurd' -and (Get-Fase $fp7) -eq '' -and (Get-Fase $fp72) -eq '') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'fase' @('-Project', 'TS12-PRO', '-Nummer', '7.01', '-Fase', 'verstuurd')
Test-That 'EXP-11 the fase verb refuses a number that is not written as stored' ($r.code -eq 1 -and $r.out -match '7\.01') "code=$($r.code) out=$($r.out)"
# The check lists Vorderingen in number order (3, 9.2, 10), not in text order (10 before 3).
$fp10 = 'ab' * 32; $fp92 = 'cd' * 32
foreach ($fp in @($fp10, $fp92)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS14-PRO', '-Vingerafdruk', $fp)) }
[void](Save-Lezing $vordering.Replace($fp2, $fp10).Replace('"nummer": 1', '"nummer": 10'))
[void](Save-Lezing $vordering.Replace($fp2, $fp92).Replace('"nummer": 1', '"nummer": "9.2"'))
$order = @((Invoke-Werkmap 'controle').out -split "`r?`n" | Where-Object { $_ -match '^Vordering (\S+) ' } | ForEach-Object { ($_ -split ' ')[1] }) -join ','
Test-That 'DB-03 the check lists Vorderingen in number order' ($order -eq '3,9.2,10') $order

# ---- EXP-11: no verb sets Fase betaald; the database itself refuses it
$r = Invoke-Werkmap 'fase' @('-Project', 'TS12-PRO', '-Nummer', '1', '-Fase', 'goedgekeurd')
Test-That 'EXP-11 a Vordering can get Fase goedgekeurd' ($r.code -eq 0 -and (Get-Fase $fp2) -eq 'goedgekeurd') "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'fase' @('-Project', 'TS12-PRO', '-Nummer', '1', '-Fase', 'betaald')
Test-That 'EXP-11 the fase verb refuses betaald' ($r.code -eq 1 -and (Get-Fase $fp2) -eq 'goedgekeurd') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'fase' @('-Project', 'TS12-PRO', '-Nummer', '1', '-Fase', 'Goedgekeurd')
Test-That 'EXP-11 a Fase in other capitals gets the Dutch refusal' ($r.code -eq 1 -and $r.out -match 'kies verstuurd' -and (Get-Fase $fp2) -eq 'goedgekeurd') "code=$($r.code) out=$($r.out)"
$r = Save-Lezing ($herlezing.Replace($fp1, $fp2))
Test-That 'DB-07 a re-read without its Vordering is refused while the Vordering has a Fase' ($r.code -eq 1 -and $r.out -match 'Fase' -and (Get-Fase $fp2) -eq 'goedgekeurd' -and (Get-Lezing $fp2) -match 'vordering TS12-PRO\|1\|') "code=$($r.code) out=$($r.out)"
$r = Save-Lezing $vordering
Test-That 'EXP-11 a re-read keeps the Fase (a Fase is no read data)' ($r.code -eq 0 -and (Get-Fase $fp2) -eq 'goedgekeurd') "code=$($r.code) out=$($r.out) fase=$(Get-Fase $fp2)"
# Straight SQL on the test database: only for what no verb does yet (a Factuur) or must never do (betaald).
function Invoke-RawSql([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch `"$db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.WriteLine("PRAGMA foreign_keys = ON; $sql"); $p.StandardInput.Close()
    $err = $p.StandardError.ReadToEnd(); [void]$p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    return $err
}
$err = Invoke-RawSql "UPDATE vorderingen SET fase = 'betaald';"
Test-That 'EXP-11 the database refuses Fase betaald' ($err -match 'CHECK constraint' -and (Get-Fase $fp2) -eq 'goedgekeurd') $err
# A Factuur that points to the Vordering of fp3 (number 2, no Fase).
$err = Invoke-RawSql "INSERT INTO facturen (document_id, vordering_id, nummer) SELECT d.id, v.id, 'F-1' FROM documenten d, vorderingen v WHERE d.vingerafdruk = '$fp1' AND v.document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp3');"
$r = Save-Lezing ($herlezing.Replace($fp1, $fp3))
$bad = @("'7.01'", "'07'", "'7.'", "'7.1.1'", "'7,1'", "'7.0'", "'0'", "''", "'7 '", "'1234567'", "'7.1000'", "'1234567.1'")
# The longest numbers the script takes, 6 digits and 3 digits of sub-number, the database takes too.
$good = @("'999999'", "'999999.999'", "'7.2'")
$refused = @($good | Where-Object { (Invoke-RawSql "UPDATE vorderingen SET nummer = $_ WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp72');") })
Test-That 'DB-02 the database takes every number the script takes' ($refused.Count -eq 0 -and (Get-Lezing $fp72) -match '\|7\.2\|') "refused: $refused"
$taken = @($bad | Where-Object { (Invoke-RawSql "UPDATE vorderingen SET nummer = $_ WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp72');") -notmatch 'CHECK constraint' })
Test-That 'DB-02 the database itself refuses a Vordering number in another spelling' ($taken.Count -eq 0 -and (Get-Lezing $fp72) -match '\|7\.2\|') "taken: $taken"
Test-That 'DB-07 a re-read without its Vordering is refused while a Factuur points to it' (-not $err -and $r.code -eq 1 -and $r.out -match 'Factuur' -and (Get-Lezing $fp3) -match 'vordering TS12-PRO\|2\|') "err=$err code=$($r.code) out=$($r.out)"

# ---- EXP-15: the Project row holds the coordination fee share and what counts
function Get-Project([string]$code) {
    $r = Invoke-Werkmap 'projectgegevens' @('-Code', $code)
    if ($r.code -ne 0) { return "fout: $($r.out) $($r.err)" }
    $pr = $r.out | ConvertFrom-Json
    return "$($pr.code)|$($pr.naam)|$($pr.coordinatiefee_bp)|$($pr.coordinatiefee_telt)"
}
Test-That 'EXP-15 a Project without a stored fee shows none' ((Get-Project 'TS14-PRO') -ceq 'TS14-PRO|Badkamer||') (Get-Project 'TS14-PRO')
$r = Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS14-PRO', '-Aandeel', '350', '-Telt', "alle Posten van Onderaannemers, zonder werfinrichting caf$e")
Test-That 'EXP-15 the fee share and what counts are stored on the Project' ($r.code -eq 0 -and (Get-Project 'TS14-PRO') -ceq "TS14-PRO|Badkamer|350|alle Posten van Onderaannemers, zonder werfinrichting caf$e") "code=$($r.code) out=$($r.out) got: $(Get-Project 'TS14-PRO')"
$r = Invoke-Werkmap 'project' @('-Klant', $k1, '-Naam', 'Zolder', '-Code', 'TS16-PRO', '-Aandeel', '400', '-Telt', 'alles')
Test-That 'EXP-15 a new Project can get its fee at once' ($r.code -eq 0 -and (Get-Project 'TS16-PRO') -ceq 'TS16-PRO|Zolder|400|alles') "code=$($r.code) out=$($r.out) got: $(Get-Project 'TS16-PRO')"
$r = Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS16-PRO', '-Aandeel', '0450', '-Telt', 'alles')
Test-That 'EXP-15 the answer names the stored share' ($r.code -eq 0 -and $r.out -match ': 450 honderdsten' -and (Get-Project 'TS16-PRO') -ceq 'TS16-PRO|Zolder|450|alles') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS14-PRO', '-Aandeel', '3,5', '-Telt', 'alles')
Test-That 'EXP-15 a share that is not whole hundredths of a percent is refused' ($r.code -eq 1 -and (Get-Project 'TS14-PRO') -match '\|350\|') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'coordinatiefee' @('-Code', 'TS14-PRO', '-Aandeel', '400')
Test-That 'EXP-15 a share without what counts is refused' ($r.code -eq 1 -and (Get-Project 'TS14-PRO') -match '\|350\|') "code=$($r.code) out=$($r.out)"

# ---- DB-11: a database in an older layout is upgraded at the next verb, in one transaction, without losing a row
# The older layout of the tables that changed (vorderingen: a whole Vordering number; vorderingsregels: no Niet
# meegeteld; posten: no Akkoord; vragen: no soort akkoord), copied as it was in the script before the upgrade; the
# other tables did not change.
$oldLayout = @'
PRAGMA foreign_keys = OFF;
DROP TABLE vorderingsregels; DROP TABLE vorderingen; DROP TABLE posten; DROP TABLE vragen; DROP TABLE fouten;
CREATE TABLE IF NOT EXISTS fouten (
  id INTEGER PRIMARY KEY,
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  pagina INTEGER,
  wat_er_staat TEXT,
  juiste_waarde TEXT,
  bedrag_cent INTEGER,
  waarom TEXT,
  afhandeling TEXT
) STRICT;
CREATE INDEX IF NOT EXISTS fouten_document ON fouten (document_id);
CREATE TABLE IF NOT EXISTS posten (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  post_id INTEGER REFERENCES posten (id) ON DELETE SET NULL,
  gekoppeld_door TEXT CHECK (gekoppeld_door IN ('Claude', 'gebruiker')),
  volgorde INTEGER,
  nummer TEXT,
  tekst TEXT NOT NULL,
  prijs_cent INTEGER,
  btw_bp INTEGER,
  korting_bp INTEGER,
  voorwaarden TEXT,
  soort TEXT NOT NULL DEFAULT 'offerte' CHECK (soort IN ('offerte', 'meerwerk', 'minwerk')),
  meegeteld INTEGER NOT NULL DEFAULT 1 CHECK (meegeteld IN (0, 1)),
  waarom_niet TEXT,
  pagina INTEGER
) STRICT;
CREATE INDEX IF NOT EXISTS posten_document ON posten (document_id);
CREATE TABLE IF NOT EXISTS vragen (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  soort TEXT NOT NULL CHECK (soort IN ('correctie', 'koppeling', 'andere waarde', 'verschillend')),
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  correctie_id INTEGER REFERENCES correcties (id),
  gegevens TEXT NOT NULL,
  gesteld_op TEXT NOT NULL,
  antwoord TEXT,
  beantwoord_op TEXT
) STRICT;
CREATE INDEX IF NOT EXISTS vragen_open ON vragen (id) WHERE antwoord IS NULL;
CREATE TABLE IF NOT EXISTS vorderingen (
  id INTEGER PRIMARY KEY,
  project_id INTEGER NOT NULL REFERENCES projecten (id),
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  nummer INTEGER NOT NULL,
  datum TEXT,
  fase TEXT CHECK (fase IN ('verstuurd', 'goedgekeurd', 'gefactureerd')),
  fase_sinds TEXT,
  UNIQUE (project_id, nummer)
) STRICT;
CREATE TRIGGER IF NOT EXISTS vordering_met_fase BEFORE DELETE ON vorderingen
  WHEN OLD.fase IS NOT NULL BEGIN SELECT RAISE(ABORT, 'vordering_met_fase'); END;
CREATE TRIGGER IF NOT EXISTS vordering_met_factuur BEFORE DELETE ON vorderingen
  WHEN EXISTS (SELECT 1 FROM facturen WHERE vordering_id = OLD.id) BEGIN SELECT RAISE(ABORT, 'vordering_met_factuur'); END;
CREATE TABLE IF NOT EXISTS vorderingsregels (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  vordering_id INTEGER NOT NULL REFERENCES vorderingen (id) ON DELETE CASCADE,
  post_id INTEGER REFERENCES posten (id) ON DELETE SET NULL,
  volgorde INTEGER,
  nummer TEXT,
  tekst TEXT NOT NULL,
  aandeel_bp INTEGER,
  bedrag_cent INTEGER,
  btw_bp INTEGER,
  pagina INTEGER,
  gekoppeld_door TEXT CHECK (gekoppeld_door IN ('Claude', 'gebruiker'))
) STRICT;
CREATE INDEX IF NOT EXISTS vorderingsregels_vordering ON vorderingsregels (vordering_id);
CREATE INDEX IF NOT EXISTS vorderingsregels_post ON vorderingsregels (post_id);
PRAGMA user_version = 0;
'@
# Made-up rows in every table that holds or points to a Vordering: Vordering 1 with a Fase, Vordering 2 with a Factuur,
# Vordering 10, their lines (one linked to a Post), a Correctie and a question on a line.
$oldRows = @'
PRAGMA foreign_keys = ON;
INSERT INTO klanten (id, naam) VALUES (1, 'Testklant');
INSERT INTO projecten (id, klant_id, naam, code) VALUES (1, 1, 'Verbouwing', 'TS25-OUD');
INSERT INTO documenten (id, project_id, vingerafdruk, leesstaat) VALUES (1, 1, 'a1a1', 'gelezen'), (2, 1, 'b2b2', 'gelezen'), (3, 1, 'c3c3', 'gelezen'), (4, 1, 'd4d4', 'gelezen');
INSERT INTO posten (id, document_id, volgorde, nummer, tekst, prijs_cent, btw_bp) VALUES (1, 1, 1, '1.1', 'Sloopwerk', 100000, 600);
INSERT INTO vorderingen (id, project_id, document_id, nummer, datum, fase, fase_sinds) VALUES (1, 1, 2, 1, '2026-03-01', 'goedgekeurd', '2026-03-05'), (2, 1, 3, 2, NULL, NULL, NULL), (3, 1, 4, 10, NULL, NULL, NULL);
INSERT INTO vorderingsregels (id, vordering_id, post_id, volgorde, nummer, tekst, aandeel_bp, bedrag_cent, btw_bp, pagina, gekoppeld_door) VALUES
  (1, 1, 1, 1, '1.1', 'Sloopwerk', 5000, 50000, 600, 1, 'Claude'), (2, 2, NULL, 1, NULL, 'Container', NULL, 25000, 2100, 1, NULL), (3, 3, NULL, 1, '9', 'Plint', 10000, 1250, 600, 2, NULL);
INSERT INTO facturen (id, document_id, vordering_id, nummer, excl_btw_cent, btw_cent) VALUES (1, 1, 2, 'F-1', 25000, 5250);
INSERT INTO correcties (id, tabel, rij_id, veld, documentwaarde, eigen_waarde, datum, reden) VALUES (1, 'vorderingsregels', 1, 'aandeel_bp', '5000', '4000', '2026-03-02', 'pas 40% klaar');
INSERT INTO vragen (id, soort, document_id, correctie_id, gegevens, gesteld_op) VALUES (1, 'correctie', 2, 1, '{}', '2026-03-03');
INSERT INTO fouten (id, document_id, pagina, wat_er_staat, juiste_waarde, bedrag_cent, waarom, afhandeling) VALUES (1, 2, 1, '60% van 1.000,00', '50%', 10000, 'te veel aangerekend', 'besproken, ok'), (2, 3, NULL, 'Container', NULL, NULL, 'dubbel', NULL);
-- Question numbers 2 to 7 were given before: the upgrade must never give them again.
UPDATE sqlite_sequence SET seq = 7 WHERE name = 'vragen';
'@
function Invoke-RawOut([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch `"$db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.WriteLine($sql); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out.Trim(); err = $err.Trim() }
}
# Every row of every table, in the columns of the older layout, as text.
$oldColumns = [ordered]@{
    klanten = 'id, naam'; projecten = 'id, klant_id, naam, code'; documenten = 'id, project_id, vingerafdruk, leesstaat'
    posten = 'id, document_id, nummer, tekst, prijs_cent'; vorderingen = 'id, project_id, document_id, nummer, datum, fase, fase_sinds'
    vorderingsregels = 'id, vordering_id, post_id, volgorde, nummer, tekst, aandeel_bp, bedrag_cent, btw_bp, pagina, gekoppeld_door'
    facturen = 'id, document_id, vordering_id, nummer, excl_btw_cent, btw_cent, telt_mee'
    correcties = 'id, tabel, rij_id, veld, documentwaarde, eigen_waarde, datum, reden, staat'; vragen = 'id, soort, document_id, correctie_id'
    fouten = 'id, document_id, pagina, wat_er_staat, juiste_waarde, bedrag_cent, waarom, afhandeling'
}
function Get-AllRows { return (@($oldColumns.Keys | ForEach-Object { (Invoke-RawOut "SELECT '$_', $($oldColumns[$_]) FROM $_ ORDER BY id;").out }) -join "`n") }
function New-OldDatabase([string]$extra = '') {
    Reset-Werkmap
    [void](Invoke-Werkmap 'aanmaken')
    # TASK-55: an older database has no mark column, no view and no triggers nagekeken_*.
    $dropMark = (Invoke-RawOut "SELECT group_concat('DROP TRIGGER ' || name || ';', ' ') FROM sqlite_schema WHERE type = 'trigger' AND name LIKE 'nagekeken_%';").out
    [void](Invoke-RawOut ($dropMark + ' DROP VIEW IF EXISTS document_banden; DROP INDEX IF EXISTS documenten_gemerkt; ALTER TABLE documenten DROP COLUMN nagekeken;'))
    $r = Invoke-RawOut ($oldLayout + $oldRows + $extra)
    return $r.err
}
$err = New-OldDatabase
$before = Get-AllRows
$layout = (Invoke-RawOut "SELECT (SELECT type FROM pragma_table_info('vorderingen') WHERE name = 'nummer') || '|' || (SELECT count(*) FROM pragma_table_info('vorderingsregels') WHERE name = 'meegeteld');").out
Test-That 'setup: a database in the older layout, with rows' (-not $err -and $layout -eq 'INTEGER|0' -and $before -match 'vorderingen\|3\|1\|4\|10') "err=$err layout=$layout rows=$before"
$r = Invoke-Werkmap 'waarden' @('-Project', 'TS25-OUD')
$after = Get-AllRows
Test-That 'DB-11 the next verb upgrades the older database and works' ($r.code -eq 0 -and $r.out -match '"nummer":"10"') "code=$($r.code) out=$($r.out)"
Test-That 'DB-11 every row of every table is still there, with the same values' ($after -ceq $before) "before:`n$before`nafter:`n$after"
$check = (Invoke-RawOut @"
SELECT (SELECT group_concat(name || '=' || strict, ',') FROM (SELECT name, strict FROM pragma_table_list WHERE schema = 'main' AND name NOT LIKE 'sqlite_%' ORDER BY name)) || '|' ||
  (SELECT group_concat(name, ',') FROM (SELECT name FROM sqlite_schema WHERE type = 'trigger' ORDER BY name)) || '|' ||
  (SELECT group_concat(name, ',') FROM (SELECT name FROM sqlite_schema WHERE type = 'index' AND tbl_name IN ('vorderingen', 'vorderingsregels', 'posten', 'vragen') AND sql IS NOT NULL ORDER BY name)) || '|' ||
  (SELECT group_concat(typeof(nummer), ',') FROM vorderingen) || '|' || (SELECT group_concat(meegeteld, ',') FROM vorderingsregels) || '|' ||
  (SELECT count(*) FROM pragma_foreign_key_check) || '|' || (SELECT user_version FROM pragma_user_version) || '|' ||
  coalesce((SELECT group_concat(akkoord_id, ',') FROM posten), 'leeg') || '|' || (SELECT seq FROM sqlite_sequence WHERE name = 'vragen');
"@).out
# TASK-55: the triggers that clear the mark nagekeken (documenten.nagekeken), by name.
$nagTriggers = 'nagekeken_correcties_gewijzigd,nagekeken_correcties_nieuw,nagekeken_correcties_weg,nagekeken_documenten_gewijzigd,nagekeken_documenten_weg,nagekeken_facturen_gewijzigd,nagekeken_facturen_nieuw,nagekeken_facturen_weg,nagekeken_fouten_gewijzigd,nagekeken_fouten_weg,nagekeken_posten_gewijzigd,nagekeken_posten_nieuw,nagekeken_posten_weg,nagekeken_projecten_gewijzigd,nagekeken_regels_gewijzigd,nagekeken_regels_nieuw,nagekeken_regels_weg,nagekeken_totalen_gewijzigd,nagekeken_totalen_nieuw,nagekeken_totalen_weg,nagekeken_vorderingen_gewijzigd,nagekeken_vorderingen_nieuw,nagekeken_vorderingen_weg'
$strict = 'categorieen=1,correcties=1,documenten=1,facturen=1,firmas=1,fouten=1,instellingen=1,klanten=1,namen=1,posten=1,projecten=1,rollen=1,totalen=1,verschillend=1,vorderingen=1,vorderingsregels=1,vragen=1'
Test-That 'DB-11 after the upgrade: STRICT tables, both triggers, the indexes, text numbers, lines meegeteld, links whole, no Akkoord yet, question numbers kept' ($check -ceq "$strict|$nagTriggers,vordering_met_factuur,vordering_met_fase|posten_document,vorderingsregels_post,vorderingsregels_vordering,vragen_open|text,text,text|1,1,1|0|8|leeg|7") $check
$r = Invoke-Werkmap 'akkoord' @('-Rij', '1', '-Vingerafdruk', ('a1' * 32))
Test-That 'DB-11 after the upgrade the new verbs work on it (an Akkoord on a line that is no meerwerk is refused as such)' ($r.code -eq 1 -and $r.out -match 'geen meerwerk of minwerk') "code=$($r.code) out=$($r.out)"
$err = (Invoke-RawOut "PRAGMA foreign_keys = ON; DELETE FROM vorderingen WHERE id = 1;").err + (Invoke-RawOut "PRAGMA foreign_keys = ON; DELETE FROM vorderingen WHERE id = 2;").err
Test-That 'DB-11 the triggers still guard a Vordering with a Fase or a Factuur' ($err -match 'vordering_met_fase' -and $err -match 'vordering_met_factuur') $err
$fresh = Join-Path $base 'nieuw'
[void][IO.Directory]::CreateDirectory($fresh)
[void](Invoke-Assistent @('aanmaken', '-Werkmap', $fresh))
$sqlOf = "SELECT group_concat(name || ':' || type || ':' || [notnull] || ':' || coalesce(dflt_value, '') || ':' || pk, ',') FROM pragma_table_info"
$psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch `"$(Join-Path $fresh 'assistent.db')`""
$psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
$p = [Diagnostics.Process]::Start($psi)
$layoutSql = "$sqlOf('vorderingen'); $sqlOf('vorderingsregels'); $sqlOf('posten'); $sqlOf('totalen'); $sqlOf('vragen'); $sqlOf('fouten'); SELECT group_concat([from] || ':' || [table] || ':' || coalesce([to], ''), ',') FROM pragma_foreign_key_list('posten'); " +
    "SELECT sql FROM sqlite_schema WHERE name IN ('vordering_met_fase', 'vordering_met_factuur', 'vragen_open') ORDER BY name; SELECT replace(replace(sql, 'CREATE TABLE IF NOT EXISTS', 'CREATE TABLE'), '`"vragen`"', 'vragen') FROM sqlite_schema WHERE name = 'vragen';"
$p.StandardInput.WriteLine($layoutSql); $p.StandardInput.Close()
$freshLayout = $p.StandardOutput.ReadToEnd().Trim(); $p.WaitForExit()
$upgradedLayout = (Invoke-RawOut $layoutSql).out
Test-That 'DB-11 the upgraded tables have the layout of a new database' ($freshLayout -and $upgradedLayout -ceq $freshLayout) "fresh:`n$freshLayout`nupgraded:`n$upgradedLayout"
# EXP-16, DB-11: a Fout stored before the upgrade is Zeker, without a question or an answer; a new database has the
# columns and refuses another level.
$levels = (Invoke-RawOut "SELECT group_concat(zekerheid || ':' || coalesce(vraag, '-') || ':' || coalesce(antwoord, '-') || ':' || coalesce(afhandeling, '-'), ',') FROM fouten;").out
Test-That 'DB-11 EXP-16 every Fout of the older database is Zeker, with no question and no answer, its Afhandeling kept' ($levels -ceq 'zeker:-:-:besproken, ok,zeker:-:-:-') $levels
$freshDb = Join-Path $fresh 'assistent.db'
function Invoke-FreshSql([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch `"$freshDb`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.WriteLine($sql); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out.Trim(); err = $err.Trim() }
}
$freshCols = (Invoke-FreshSql "SELECT group_concat(name || ':' || type || ':' || [notnull] || ':' || coalesce(dflt_value, ''), ',') FROM pragma_table_info('fouten') WHERE name IN ('zekerheid', 'vraag', 'antwoord');").out
Test-That 'DB-11 EXP-16 a new database: fouten has the level (default zeker), the question and the answer' ($freshCols -ceq "zekerheid:TEXT:1:'zeker',vraag:TEXT:0:,antwoord:TEXT:0:") $freshCols
$bad = Invoke-FreshSql "INSERT INTO documenten (id, project_id, vingerafdruk) VALUES (1, 1, 'x'); INSERT INTO fouten (document_id, zekerheid) VALUES (1, 'misschien');"
Test-That 'DB-11 EXP-16 the database refuses a level other than zeker or vermoeden' ($bad.err -match 'CHECK') $bad.err
$r = Invoke-Werkmap 'controle'
Test-That 'DB-11 a second verb finds the database current and changes nothing' ($r.code -eq 0 -and (Get-AllRows) -ceq $before) "code=$($r.code) out=$($r.out)"
# Two verbs at once on an older database: both see the older layout while a third program holds the write lock; one
# upgrades, the other finds it done and goes on. Both work; every row stays.
[void](New-OldDatabase)
$before = Get-AllRows
$psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch `"$db`""
$psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
$holder = [Diagnostics.Process]::Start($psi)
$holder.StandardInput.WriteLine('BEGIN IMMEDIATE; SELECT 1;'); $holder.StandardInput.Flush()
[void]$holder.StandardOutput.ReadLine()
$jobs = foreach ($i in 1..2) {
    $p = Start-Process powershell -PassThru -NoNewWindow -RedirectStandardOutput (Join-Path $base "samen-$i.out") -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$Script`"", 'controle', '-Werkmap', "`"$w`"")
    [void]$p.Handle
    $p
}
Start-Sleep -Seconds 5
$holder.StandardInput.WriteLine('COMMIT;'); $holder.StandardInput.Close(); $holder.WaitForExit()
$jobs | ForEach-Object { $_.WaitForExit() }
$outs = @(1..2 | ForEach-Object { [IO.File]::ReadAllText((Join-Path $base "samen-$_.out")) }) -join ' / '
Test-That 'DB-11 two verbs at once on an older database: both work, it is upgraded once, every row stays' (($jobs | Where-Object { $_.ExitCode -ne 0 }).Count -eq 0 -and (Get-AllRows) -ceq $before -and (Invoke-RawOut 'SELECT user_version FROM pragma_user_version;').out -eq '8') $outs
# An older database whose rows the new layout refuses (Vordering number 0, -3, 1234567): the upgrade stops before it
# starts, names those Vorderingen in one Dutch line, and changes nothing.
$err = New-OldDatabase ("INSERT INTO documenten (id, project_id, vingerafdruk) VALUES (9, 1, 'e5e5'), (10, 1, 'f6f6'), (11, 1, 'a7a7'); " +
    "INSERT INTO vorderingen (id, project_id, document_id, nummer) VALUES (9, 1, 9, 0), (10, 1, 10, -3), (11, 1, 11, 1234567);")
$before = Get-AllRows
$r = Invoke-Werkmap 'controle'
$layout = (Invoke-RawOut "SELECT (SELECT type FROM pragma_table_info('vorderingen') WHERE name = 'nummer') || '|' || (SELECT count(*) FROM pragma_table_info('vorderingsregels') WHERE name = 'meegeteld') || '|' || (SELECT user_version FROM pragma_user_version);").out
$lines = @($r.out -split "`r?`n" | Where-Object { $_ })
Test-That 'DB-11 an upgrade that the database refuses stops with a Dutch line and changes nothing' (-not $err -and $r.code -eq 1 -and $r.out -match 'Niet gedaan' -and $layout -eq 'INTEGER|0|0' -and (Get-AllRows) -ceq $before) "err=$err code=$($r.code) out=$($r.out) layout=$layout"
Test-That 'DB-11 that line names each refused Vordering number with its Project, and no raw database error' ($lines.Count -eq 1 -and $r.out -match "TS25-OUD Vordering 0\b" -and $r.out -match "TS25-OUD Vordering -3\b" -and $r.out -match "TS25-OUD Vordering 1234567\b" -and $r.out -notmatch 'CHECK|constraint' -and $r.out -match 'niets veranderd') $r.out

# INS-06: a sqlite3.exe with another fingerprint never runs
Reset-Werkmap
$fake = Join-Path $base 'sqlite3.exe'
[IO.File]::Copy($sqlite, $fake)
$stream = [IO.File]::Open($fake, 'Append'); $stream.WriteByte(0); $stream.Close()
$env:ASSISTENT_SQLITE3 = $fake
$r = Invoke-Werkmap 'aanmaken'
$env:ASSISTENT_SQLITE3 = $sqlite
Test-That 'INS-06 a changed sqlite3.exe is refused, no database made' ($r.code -eq 1 -and $r.out -match 'vingerafdruk' -and -not [IO.File]::Exists($db)) "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'klant' @('-Naam', 'Peeters')
Test-That 'a verb without a database says how to make one and makes none' ($r.code -eq 1 -and $r.out -match 'aanmaken' -and -not [IO.File]::Exists($db)) "code=$($r.code) out=$($r.out)"
$r = Invoke-Assistent @('aanmaken', '-Werkmap', (Join-Path $base 'bestaat-niet'))
Test-That 'a work folder that does not exist does nothing' ($r.code -eq 1 -and -not [IO.Directory]::Exists((Join-Path $base 'bestaat-niet')))

# A UTF-8 console (code page 65001, as in Claude's PowerShell tool) makes .NET write a byte order mark first on the
# input of sqlite3; the script must work there too.
Reset-Werkmap
$before = [Console]::InputEncoding
$consoleSet = $false; $r = @{ code = -1; out = '' }; $r2 = @{ code = -1; out = '' }
try {
    [Console]::InputEncoding = [Text.Encoding]::UTF8
    $consoleSet = [Console]::InputEncoding.CodePage -eq 65001 -and [Console]::InputEncoding.GetPreamble().Length -gt 0
    if ($consoleSet) {
        $r = Invoke-Werkmap 'aanmaken'
        $r2 = Invoke-Werkmap 'klant' @('-Naam', "Caf$e")
    }
} catch { $consoleSet = $false }
finally { try { [Console]::InputEncoding = $before } catch { } }
Test-That 'the test could set a UTF-8 console' $consoleSet
Test-That 'the script works on a UTF-8 console' ($consoleSet -and $r.code -eq 0 -and $r2.code -eq 0) "code=$($r.code) out=$($r.out) / $($r2.out)"

# ---- TASK-66: a Projectcode that is no file name; a work folder with a link higher up
# The default report is named 'Rapport <Projectcode>.xlsx', so a code with a slash or backslash is refused at the start.
Reset-Werkmap
[void](Invoke-Werkmap 'aanmaken')
$kc = New-Klant 'Codeklant'
foreach ($badCode in @('A\B', 'A/B', 'A:B')) {
    $r = Invoke-Werkmap 'project' @('-Klant', $kc, '-Naam', 'Slechte code', '-Code', $badCode)
    Test-That "TASK-66 DB-02 a Projectcode '$badCode' is refused with a Dutch line" ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*Projectcode') "code=$($r.code) out=$($r.out)"
}
$r = Invoke-Werkmap 'project' @('-Klant', $kc, '-Naam', 'Goede code', '-Code', 'TS66-ABC')
Test-That 'TASK-66 DB-02 a plain Projectcode is still fine' ($r.code -eq 0) "code=$($r.code) out=$($r.out) err=$($r.err)"
# A junction higher up in the path of the work folder is a link too (Test-Link looks only at the last part).
Reset-Werkmap
$echt = Join-Path $base 'echt'
[void][IO.Directory]::CreateDirectory((Join-Path $echt 'werk'))
$hoog = Join-Path $base 'hoog'
[void](New-Item -ItemType Junction -Path $hoog -Target $echt)
$r = Invoke-Assistent @('aanmaken', '-Werkmap', (Join-Path $hoog 'werk'))
Test-That 'TASK-66 GRD-04 a work folder under a junction is refused, and no database is made' ($r.code -eq 1 -and $r.out -match '^Niet gedaan' -and -not [IO.File]::Exists((Join-Path $echt 'werk\assistent.db'))) "code=$($r.code) out=$($r.out)"
[IO.Directory]::Delete($hoog)

if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
