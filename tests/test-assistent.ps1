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
$botsing = $vordering.Replace($fp2, $fp3).Replace('"bedrag_cent": 60000', '"bedrag_cent": 1')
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

# ---- EXP-11: no verb sets Fase betaald; the database itself refuses it
function Get-Fase([string]$fp) { $l = (Invoke-Werkmap 'lezing' @('-Vingerafdruk', $fp)).out | ConvertFrom-Json; return [string]$l.vordering.fase }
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

if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
