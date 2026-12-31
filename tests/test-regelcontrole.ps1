# Tests the line checks that the excel step of scripts\assistent.ps1 (expertise plugin) stores as Vermoeden by script, with
# no verb of the Expert (TASK-47; EXP-18, EXP-16, EXP-14, EXP-06): a Vordering line that charges another amount than the Post
# of the same name, a line the Vordering calls meerwerk with no Post, a Post left out of the printed total of its Document, and a
# never-charged Post found by name when no line is linked. Every value is made up; no dossier data. Expected amounts are worked
# out by hand in the comments. Windows PowerShell 5.1 compatible; ASCII only.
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
Add-Type -Namespace TestRegel -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestRegel.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('regel-test-' + [guid]::NewGuid().ToString('N'))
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
# TASK-53: a re-read that drops a line stores Vermoedens "Herlezing liet ..." and makes the list long enough for the spill file; these
# tests are about the other Fouten, so the helper reads the file when the list spilled and leaves the re-read rows out.
function Get-Fouten([string]$code) {
    $out = (Invoke-Werkmap 'fouten' @('-Project', $code)).out
    $spill = [regex]::Match($out, "volledige uitvoer staat in '([^']+)'")
    if ($spill.Success) { $out = [IO.File]::ReadAllText($spill.Groups[1].Value, [Text.Encoding]::UTF8) }
    return @(ConvertFrom-JsonList $out | Where-Object { $_.wat_er_staat -notlike 'Herlezing:*' })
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
function Invoke-Excel([string]$code) { return Invoke-Werkmap 'excel' @('-Project', $code, '-Bestand', (Join-Path $w 'Rapport.xlsx')) }
# waarden: a long result is in a file whose path the screen names (TASK-44); read that file then.
function Get-Waarden([string]$code = $pc) {
    $text = (Invoke-Werkmap 'waarden' @('-Project', $code)).out
    $m = [regex]::Match($text, "staat in '([^']+)'")
    if ($m.Success) { $text = [IO.File]::ReadAllText($m.Groups[1].Value, [Text.Encoding]::UTF8) }
    return $text | ConvertFrom-Json
}
function Get-Regel([string]$code, [string]$prefix) { return @(Get-Fouten $code | Where-Object { $_.wat_er_staat -like "$prefix*" }) }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
$pc = 'TS47-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Regelcontrole', '-Code', $pc))
function New-Doc([string]$fp, [string]$kopie, [string]$datum = '') {
    $a = @('-Project', $pc, '-Vingerafdruk', $fp, '-Kopie', $kopie); if ($datum) { $a += @('-Datum', $datum) }
    [void](Invoke-Werkmap 'document' $a)
}

# ---- AC2 pattern 1: a Vordering line whose amount differs from the Post of the same name
# Offerte: Rioolbuizen 3.000,00 (10 lm); Binnenspouw 880,21 (1,78 m3); two Posten Balken staal 4.369,19 and 1.096,82; Kimblokken
# 625,65; Dakrand 3.000,00. Vordering 1 (no line linked):
#   Rioolbuizen at 100% charges 3.428,00: 428,00 more than the Post.          -> Vermoeden, amount 42800
#   Binnenspouw (no share) charges 1.369,77 for 2,77 m2: 489,56 above price.  -> Vermoeden, amount 48956
#   Balken staal at 100% charges 262,58: no Post of that name costs that.     -> Vermoeden, amount 26258
#   Kimblokken at 100% charges 625,65 (= the Post); Dakrand at 50% charges 1.500,00 (= half the Post): nothing.
$fpO = 'a1' * 32; New-Doc $fpO 'Offertes\offerte-a.pdf' '2024-01-10'
$fpV = 'b2' * 32; New-Doc $fpV 'Vorderingen\vordering-1.pdf' '2026-03-01'
$offerte = @"
{ "vingerafdruk": "$fpO",
  "posten": [
    { "pagina": 1, "nummer": "1", "tekst": "Rioolbuizen PVC", "hoeveelheid": "10 lm", "eenheidsprijs_cent": 30000, "prijs_cent": 300000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "2", "tekst": "Binnenspouw snelbouw", "hoeveelheid": "1,78 m3", "eenheidsprijs_cent": 49450, "prijs_cent": 88021, "btw_bp": 600 },
    { "pagina": 2, "nummer": "3", "tekst": "Balken staal", "prijs_cent": 436919, "btw_bp": 600 },
    { "pagina": 2, "nummer": "4", "tekst": "Balken staal", "prijs_cent": 109682, "btw_bp": 600 },
    { "pagina": 2, "nummer": "5", "tekst": "Kimblokken", "prijs_cent": 62565, "btw_bp": 600 },
    { "pagina": 2, "nummer": "6", "tekst": "Dakrand", "prijs_cent": 300000, "btw_bp": 600 } ] }
"@
$vordering = @"
{ "vingerafdruk": "$fpV", "vordering": { "project": "$pc", "nummer": 1, "datum": "2026-03-01", "regels": [
    { "pagina": 1, "tekst": "Rioolbuizen PVC", "aandeel_bp": 10000, "bedrag_cent": 342800, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Binnenspouw snelbouw", "hoeveelheid": "2,77 m2", "eenheidsprijs_cent": 49450, "bedrag_cent": 136977, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Balken staal", "aandeel_bp": 10000, "bedrag_cent": 26258, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Kimblokken", "aandeel_bp": 10000, "bedrag_cent": 62565, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Dakrand", "aandeel_bp": 5000, "bedrag_cent": 150000, "btw_bp": 600 } ] } }
"@
$ro = Save-Lezing $offerte @('-TeltNietOp')
$rv = Save-Lezing $vordering @('-TeltNietOp')
Test-That 'setup: the Offerte and its Vordering are stored' (($ro.code + $rv.code) -eq 0) "$(Show $ro) $(Show $rv)"
$r = Invoke-Excel $pc
Test-That 'TASK-47 AC2 excel says how many Vermoeden it stored for the lines' ($r.code -eq 0 -and $r.out -match 'Regelcontrole: 2 Vermoeden bewaard \(2 nieuw' -and $r.out -match 'Regelcontrole: 1 vragen aan de gebruiker') (Show $r)
$afw = @(Get-Regel $pc 'Aangerekend bedrag wijkt af')
Test-That 'TASK-47 AC2 three lines are raised, never Zeker' ($afw.Count -eq 3 -and @($afw | Where-Object { $_.zekerheid -eq 'zeker' }).Count -eq 0) ($afw | ConvertTo-Json -Compress)
$rio = @($afw | Where-Object { $_.wat_er_staat -match 'Rioolbuizen' })
Test-That 'TASK-47 AC2 a line above its Post: the amount is the difference 428,00 and the question names both amounts' (
    $rio.Count -eq 1 -and $rio[0].bedrag_cent -eq 42800 -and $rio[0].vraag -match '3428,00' -and $rio[0].vraag -match '3000,00' -and $rio[0].pagina -eq 1) ($rio | ConvertTo-Json -Compress)
$bin = @($afw | Where-Object { $_.wat_er_staat -match 'Binnenspouw' })
Test-That 'TASK-47 AC2 a line with a quantity: the difference 489,56 and the question names the stated and the offered quantity' (
    $bin.Count -eq 1 -and $bin[0].bedrag_cent -eq 48956 -and $bin[0].vraag -match '2,77 m2' -and $bin[0].vraag -match '1,78 m3') ($bin | ConvertTo-Json -Compress)
$bal = @($afw | Where-Object { $_.wat_er_staat -match 'Balken' })
Test-That 'TASK-47 AC2 a line that equals none of the Posten of its name: the amount of the line, 262,58' ($bal.Count -eq 1 -and $bal[0].bedrag_cent -eq 26258) ($bal | ConvertTo-Json -Compress)
Test-That 'TASK-47 AC2 a line that equals its Post (100%) or its share of the Post (50%) is left alone' (@($afw | Where-Object { $_.wat_er_staat -match 'Kimblokken|Dakrand' }).Count -eq 0) ($afw | ConvertTo-Json -Compress)
$r = Invoke-Excel $pc
Test-That 'TASK-47 AC2 run again stores no second Fout' ($r.code -eq 0 -and @(Get-Regel $pc 'Aangerekend bedrag wijkt af').Count -eq 3 -and $r.out -match '2 Vermoeden bewaard \(0 nieuw') (Show $r)

# ---- AC2 pattern 2: a Post that its own Document leaves out of the printed total
# Offerte Poort: lines 2.221,80 + 567,90 + 700,00 = 3.489,70, printed Totaal excl. BTW 2.921,80. Only the line of 567,90 explains
# the gap (3.489,70 - 567,90 = 2.921,80): a Vermoeden at that line, amount 567,90, with the question option or forgotten.
# Offerte Dak adds up (100,00 + 200,00 = 300,00): nothing. Offerte Tuin has a gap that no one line explains: nothing here
# (the controle still lists it).
$fpP = 'c3' * 32; New-Doc $fpP 'Offertes\offerte-poort.pdf' '2026-09-30'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpP",
  "posten": [ { "pagina": 1, "tekst": "Sectionale poort", "prijs_cent": 222180, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Motor met aandrijfrail", "prijs_cent": 56790, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Werkuren plaatsing", "prijs_cent": 70000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Extra afstandsbediening", "prijs_cent": 5490, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optioneel" } ],
  "totalen": [ { "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 292180 } ] }
"@ @('-TeltNietOp'))
$fpD = 'c4' * 32; New-Doc $fpD 'Offertes\offerte-dak.pdf' '2026-09-30'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpD",
  "posten": [ { "pagina": 1, "tekst": "Dakrand zink", "prijs_cent": 10000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Dakgoot", "prijs_cent": 20000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 30000 } ] }
"@ @('-TeltNietOp'))
$fpT = 'c5' * 32; New-Doc $fpT 'Offertes\offerte-tuin.pdf' '2026-09-30'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpT",
  "posten": [ { "pagina": 1, "tekst": "Tuinpad", "prijs_cent": 10000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Tuinhuis", "prijs_cent": 20000, "btw_bp": 600 } ],
  "totalen": [ { "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 31234 } ] }
"@ @('-TeltNietOp'))
$r = Invoke-Excel $pc
$weg = @(Get-Regel $pc 'Post zit niet in het gedrukte totaal')
Test-That 'TASK-47 AC2 the Post that explains the gap of the printed total is a Vermoeden of 567,90 with a question, never Zeker' (
    $weg.Count -eq 1 -and $weg[0].zekerheid -eq 'vermoeden' -and $weg[0].bedrag_cent -eq 56790 -and $weg[0].pagina -eq 1 -and $weg[0].wat_er_staat -match 'Motor' -and
    $weg[0].vraag -match '2921,80' -and $weg[0].vraag -match '3489,70' -and $weg[0].vraag -match 'optie') ($weg | ConvertTo-Json -Compress)
Test-That 'TASK-47 AC2 a Document that adds up, a Niet meegeteld line and a gap no single line explains raise nothing here' (
    @($weg | Where-Object { $_.wat_er_staat -match 'Dak|Tuin|afstandsbediening' }).Count -eq 0) ($weg | ConvertTo-Json -Compress)

# ---- AC2 pattern 3: a line the Vordering calls meerwerk with no Post of that name
# Vordering 2 has a group Meerwerken: "Ringbalk garage" 1.526,98 (no Post of that name anywhere) and "Kimblokken" 625,65 (a Post of
# that name exists and it is charged correctly): only the first is a Vermoeden, amount 1.526,98.
$fpV2 = 'b6' * 32; New-Doc $fpV2 'Vorderingen\vordering-2.pdf' '2026-04-01'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpV2", "vordering": { "project": "$pc", "nummer": 2, "datum": "2026-04-01", "regels": [
    { "pagina": 1, "tekst": "Ringbalk garage", "aandeel_bp": 10000, "bedrag_cent": 152698, "btw_bp": 600, "postgroep": "Meerwerken" },
    { "pagina": 1, "tekst": "Kimblokken", "aandeel_bp": 10000, "bedrag_cent": 62565, "btw_bp": 600, "postgroep": "Meerwerken" },
    { "pagina": 1, "tekst": "Dakrand", "aandeel_bp": 5000, "bedrag_cent": 150000, "btw_bp": 600, "postgroep": "Dak" } ] } }
"@ @('-TeltNietOp'))
$r = Invoke-Excel $pc
$mw = @(Get-Regel $pc 'Meerwerk zonder Post')
Test-That 'TASK-47 AC2 a meerwerk line with no Post is a Vermoeden of 1.526,98 asking for the offer or the Akkoord' (
    $mw.Count -eq 1 -and $mw[0].zekerheid -eq 'vermoeden' -and $mw[0].bedrag_cent -eq 152698 -and $mw[0].wat_er_staat -match 'Ringbalk' -and $mw[0].vraag -match 'Akkoord') ($mw | ConvertTo-Json -Compress)

# ---- AC2 pattern 4: the never-charged check finds a charge by name when the Vordering lines are not linked
# Offerte Nooit (signed 2024-01-10, so 12 months are over) has four Posten; Vordering 3 charges three of them by the same name and
# nothing links the lines. The fourth (Deksel enkel, 645,00) was never charged: a Vermoeden of 645,00. Offerte Samen has four
# Posten and Vordering 3 names only one of them (a summary line): too little to tell, so nothing is stored for it.
$fpN = 'd1' * 32; New-Doc $fpN 'Offertes\offerte-nooit.pdf' '2024-01-10'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpN",
  "posten": [ { "pagina": 1, "tekst": "Graafwerk", "prijs_cent": 100000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Funderingsbalk beton 30cm", "prijs_cent": 200000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Afvoerputje kunststof", "prijs_cent": 30000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Deksel enkel", "prijs_cent": 64500, "btw_bp": 600 } ] }
"@ @('-TeltNietOp'))
$fpS = 'd2' * 32; New-Doc $fpS 'Offertes\offerte-samen.pdf' '2024-01-10'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpS",
  "posten": [ { "pagina": 1, "tekst": "Schilderwerk", "prijs_cent": 50000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Behang", "prijs_cent": 40000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Stucwerk", "prijs_cent": 30000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Plafond", "prijs_cent": 20000, "btw_bp": 600 } ] }
"@ @('-TeltNietOp'))
$fpV3 = 'b7' * 32; New-Doc $fpV3 'Vorderingen\vordering-3.pdf' '2026-05-01'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpV3", "vordering": { "project": "$pc", "nummer": 3, "datum": "2026-05-01", "regels": [
    { "pagina": 1, "tekst": "Graafwerk", "aandeel_bp": 10000, "bedrag_cent": 100000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Funderingsbalk beton 30cm", "aandeel_bp": 5000, "bedrag_cent": 100000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Afvoerputje kunststof", "aandeel_bp": 10000, "bedrag_cent": 30000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Schilderwerk", "aandeel_bp": 10000, "bedrag_cent": 50000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp'))
$r = Invoke-Excel $pc
$nooitAll = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' })
$nooit = @($nooitAll | Where-Object { $_.document -eq $fpN })
Test-That 'TASK-47 AC2 a Post that no line charges by name is a Vermoeden of 645,00 when the other Posten of its Offerte are charged by name' (
    $nooit.Count -eq 1 -and $nooit[0].wat_er_staat -match 'Deksel enkel' -and $nooit[0].zekerheid -eq 'vraag' -and $nooit[0].bedrag_cent -eq 64500 -and $nooit[0].vraag -match 'nog aangerekend worden \(vergeten\)') ($nooit | ConvertTo-Json -Compress)
Test-That 'TASK-47 AC2 an Offerte of which only one Post in four is named by a line is left alone (no proof that the others were never charged)' (
    @($nooitAll | Where-Object { $_.wat_er_staat -match 'Behang|Stucwerk|Plafond' }).Count -eq 0) ($nooit | ConvertTo-Json -Compress)
# Run again after the Vordering charges the Post by name too: the Vermoeden closes (nobody answered), the row stays.
[void](Save-Lezing @"
{ "vingerafdruk": "$fpV3", "vordering": { "project": "$pc", "nummer": 3, "datum": "2026-05-01", "regels": [
    { "pagina": 1, "tekst": "Graafwerk", "aandeel_bp": 10000, "bedrag_cent": 100000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Funderingsbalk beton 30cm", "aandeel_bp": 5000, "bedrag_cent": 100000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Afvoerputje kunststof", "aandeel_bp": 10000, "bedrag_cent": 30000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Deksel enkel", "aandeel_bp": 10000, "bedrag_cent": 64500, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Schilderwerk", "aandeel_bp": 10000, "bedrag_cent": 50000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp'))
$r = Invoke-Excel $pc
$nooit2 = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' -and $_.document -eq $fpN })
Test-That 'TASK-47 AC2 a Post that a line charges by name since is closed by the script, the row stays' (
    $nooit2.Count -eq 1 -and $nooit2[0].afhandeling -match '^gesloten door het script') ($nooit2 | ConvertTo-Json -Compress)

# ---- AC3: no new Zeker, and a Fout the Expert already holds is not stored twice
# Vordering 4 charges Dakrand (Post 3.000,00) at 100% for 3.500,00: 500,00 more. The Expert holds a Zeker Fout of 500,00 on that
# Document and page already, so the script stores nothing for it and names that Fout. The count of Zeker stays what it was.
$fpV4 = 'b8' * 32; New-Doc $fpV4 'Vorderingen\vordering-4.pdf' '2026-06-01'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpV4", "vordering": { "project": "$pc", "nummer": 4, "datum": "2026-06-01", "regels": [
    { "pagina": 3, "tekst": "Dakrand", "aandeel_bp": 10000, "bedrag_cent": 350000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp'))
$rf = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV4, '-Pagina', '3', '-WatErStaat', 'Dakrand 3.500,00', '-Bedrag', '50000', '-Waarom', 'meer dan de Post', '-Zekerheid', 'zeker')
$zekerBefore = @(Get-Fouten $pc | Where-Object { $_.zekerheid -eq 'zeker' }).Count
$r = Invoke-Excel $pc
$all = @(Get-Fouten $pc)
$cov = @($all | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag*' -and $_.pagina -eq 3 })
$expId = [regex]::Match($rf.out, 'Fout (\d+)').Groups[1].Value
Test-That 'TASK-47 AC3 a line that an open Fout of the Expert holds already (same Document, page, amount, and its text names the line) is stored closed with the link to that Fout, and the output names it' (
    $rf.code -eq 0 -and $cov.Count -eq 1 -and $cov[0].afhandeling -match "^gesloten door het script: dezelfde bevinding als Fout $expId " -and $r.out -match 'al bewaard door een andere Fout, niet nog eens: Fout \d+') "$(Show $rf) $(Show $r) $($cov | ConvertTo-Json -Compress)"
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $expId, '-Afhandeling', 'de Expert sluit zijn Fout', '-Vingerafdruk', $fpV4, '-Pagina', '3'))
[void](Invoke-Excel $pc)
$cov2 = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag*' -and $_.pagina -eq 3 })
Test-That 'TASK-47 AC3 when the Fout of the Expert is closed the script row is open again' ($cov2.Count -eq 1 -and -not $cov2[0].afhandeling) ($cov2 | ConvertTo-Json -Compress)
Test-That 'TASK-47 AC3 the line checks add no Zeker: every Fout they stored is a Vermoeden with a question, and the Zeker count did not change' (
    @($all | Where-Object { $_.zekerheid -eq 'zeker' }).Count -eq $zekerBefore -and
    @($all | Where-Object { $_.wat_er_staat -match '^(Aangerekend bedrag wijkt af|Meerwerk zonder Post|Post zit niet in het gedrukte totaal)' -and ($_.zekerheid -eq 'zeker' -or -not $_.vraag) }).Count -eq 0) ($all | ConvertTo-Json -Compress)

# ---- a line that the Expert linked to a Post is held against that Post, whatever its name; the question says so
# Vordering 5 line "Dakwerk extra" (100%, 4.000,00) is linked to the Post Dakrand (3.000,00): 1.000,00 more.
$fpV5 = 'b9' * 32; New-Doc $fpV5 'Vorderingen\vordering-5.pdf' '2026-07-01'
$r5 = Save-Lezing @"
{ "vingerafdruk": "$fpV5", "vordering": { "project": "$pc", "nummer": 5, "datum": "2026-07-01", "regels": [
    { "pagina": 1, "nummer": "9", "tekst": "Dakwerk extra", "aandeel_bp": 10000, "bedrag_cent": 400000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp')
$wv = Get-Waarden
Test-That 'setup: Vordering 5 is stored' ($r5.code -eq 0) (Show $r5)
$doc5 = @($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpV5 })[0]
$lineId = [string]@($doc5.vordering.regels)[0].id
$postId = [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpO })[0].posten | Where-Object { $_.tekst -eq 'Dakrand' })[0].id
$rk = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $lineId, '-Post', $postId, '-Door', 'Claude')
$r = Invoke-Excel $pc
$lnk = @(Get-Regel $pc 'Aangerekend bedrag wijkt af van de Post: 9 Dakwerk extra')
Test-That 'TASK-47 AC2 a linked line is held against its linked Post (difference 1.000,00) and the question says it is the linked Post' (
    $lnk.Count -eq 1 -and $lnk[0].bedrag_cent -eq 100000 -and $lnk[0].vraag -match 'Post waaraan de regel gekoppeld is') "$(Show $rk) line=$lineId post=$postId $($lnk | ConvertTo-Json -Compress)"

# ---- fix round 1: the name match is strict. Offerte Probes (signed 2024-01-10) has five Posten that a loose match would call
# charged, and five anchors that equal lines charge by name (so half of the Offerte is charged by name and the check runs). The lines
# "Kozijn type A", "Deur 1", "Werkuren", "Plaat" and "Raam 120 x 150" are not the Posten "Kozijn type B", "Deur 2", "Werkuren plaatsing
# poort", "Plaatsing" and "Raam 150 x 120": all five Posten stay never charged, and the line "Deur 1" does not close "Deur 2".
$fpPr = 'e1' * 32; New-Doc $fpPr 'Offertes\offerte-probes.pdf' '2024-01-10'
$anchors = @('Anker eerste', 'Anker tweede', 'Anker derde', 'Anker vierde', 'Anker vijfde')
$probePosts = @('Kozijn type B', 'Deur 2', 'Werkuren plaatsing poort', 'Plaatsing', 'Raam 150 x 120')
$pp = (($anchors | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "prijs_cent": 10000, "btw_bp": 600 }' }) + ($probePosts | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "prijs_cent": 22200, "btw_bp": 600 }' })) -join ",`n"
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpPr`", `"posten`": [ $pp ] }" @('-TeltNietOp'))
$fpV6 = 'e2' * 32; New-Doc $fpV6 'Vorderingen\vordering-6.pdf' '2026-08-01'
$lineNames = @('Kozijn type A', 'Deur 1', 'Werkuren', 'Plaat', 'Raam 120 x 150')
$vl = (($anchors | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 }' }) + ($lineNames | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "aandeel_bp": 10000, "bedrag_cent": 5000, "btw_bp": 600 }' })) -join ",`n"
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV6`", `"vordering`": { `"project`": `"$pc`", `"nummer`": 6, `"datum`": `"2026-08-01`", `"regels`": [ $vl ] } }" @('-TeltNietOp'))
[void](Invoke-Excel $pc)
$r = Invoke-Excel $pc
$pr = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' })
foreach ($name in $probePosts) {
    $hit = @($pr | Where-Object { $_.wat_er_staat -eq "Nooit aangerekend: $name" })
    Test-That "TASK-47 fix 1 the line that looks like '$name' does not charge it: it stays a never-charged Vermoeden, open after two runs" ($hit.Count -eq 1 -and $hit[0].zekerheid -eq 'vraag' -and -not $hit[0].afhandeling) ($hit | ConvertTo-Json -Compress)
}
Test-That 'TASK-47 fix 1 the anchors that equal their lines are charged by name (not raised)' (@($pr | Where-Object { $_.wat_er_staat -match 'Anker' }).Count -eq 0) ($pr | ConvertTo-Json -Compress)

# A line that equals two Posten charges none of them: both stay never charged. Offerte Dubbel: two Posten "Tegel gang" and two anchors.
$fpDb = 'e3' * 32; New-Doc $fpDb 'Offertes\offerte-dubbel.pdf' '2024-01-10'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpDb", "posten": [ { "pagina": 1, "tekst": "Tegel gang", "prijs_cent": 10000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Tegel gang", "prijs_cent": 20000, "btw_bp": 600 },
  { "pagina": 1, "tekst": "Dubbel anker een", "prijs_cent": 10000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Dubbel anker twee", "prijs_cent": 10000, "btw_bp": 600 } ] }
"@ @('-TeltNietOp'))
$fpV7 = 'e4' * 32; New-Doc $fpV7 'Vorderingen\vordering-7.pdf' '2026-09-01'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpV7", "vordering": { "project": "$pc", "nummer": 7, "datum": "2026-09-01", "regels": [
    { "pagina": 1, "tekst": "Tegel gang", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Dubbel anker een", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Dubbel anker twee", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp'))
[void](Invoke-Excel $pc)
$dub = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend: Tegel gang*' })
Test-That 'TASK-47 fix 1 a line that equals more than one Post charges none of them: both Posten stay never charged' ($dub.Count -eq 2 -and @($dub | Where-Object { $_.afhandeling }).Count -eq 0) ($dub | ConvertTo-Json -Compress)

# Name charges apply only to an Offerte that no link charges. Offerte Gekoppeld: Link A is linked (Vordering 8), Link B and C are named by
# unlinked lines, Link D is not charged. With the link the Offerte is held as the links show it: B, C and D are never charged.
$fpGk = 'e5' * 32; New-Doc $fpGk 'Offertes\offerte-gekoppeld.pdf' '2024-01-10'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpGk", "posten": [ { "pagina": 1, "tekst": "Link A", "prijs_cent": 10000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Link B", "prijs_cent": 10000, "btw_bp": 600 },
  { "pagina": 1, "tekst": "Link C", "prijs_cent": 10000, "btw_bp": 600 }, { "pagina": 1, "tekst": "Link D", "prijs_cent": 10000, "btw_bp": 600 } ] }
"@ @('-TeltNietOp'))
$fpV8 = 'e6' * 32; New-Doc $fpV8 'Vorderingen\vordering-8.pdf' '2026-10-01'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpV8", "vordering": { "project": "$pc", "nummer": 8, "datum": "2026-10-01", "regels": [
    { "pagina": 1, "tekst": "Eerste link", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Link B", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Link C", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp'))
$wv = Get-Waarden
$gkDoc = @($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpGk })[0]
$v8Doc = @($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpV8 })[0]
$rk = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', ([string]@($v8Doc.vordering.regels)[0].id), '-Post', ([string]@($gkDoc.posten | Where-Object { $_.tekst -eq 'Link A' })[0].id), '-Door', 'Claude')
[void](Invoke-Excel $pc)
$gk = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend: Link*' } | ForEach-Object { $_.wat_er_staat })
Test-That 'TASK-47 fix 1 an Offerte that a link charges is not helped by name: B, C and D are never charged, A is not' (
    $rk.code -eq 0 -and $gk.Count -eq 3 -and ($gk -contains 'Nooit aangerekend: Link B') -and ($gk -contains 'Nooit aangerekend: Link C') -and ($gk -contains 'Nooit aangerekend: Link D')) "$(Show $rk) $($gk -join ' | ')"

# The verbs nooitaangerekend and nooitbewaar give the answer of excel (name charges included) and do not flip a row.
$lst = Invoke-Werkmap 'nooitaangerekend' @('-Vingerafdruk', $fpPr, '-Datum', '2024-01-10')
$lstNames = @(($lst.out | ConvertFrom-Json).posten | ForEach-Object { $_.tekst })
Test-That 'TASK-47 fix 5 nooitaangerekend lists the same five Posten that excel stored, and none of the anchors' (
    $lst.code -eq 0 -and $lstNames.Count -eq 5 -and @($probePosts | Where-Object { $lstNames -notcontains $_ }).Count -eq 0) (Show $lst)
$sv = Invoke-Werkmap 'nooitbewaar' @('-Vingerafdruk', $fpPr, '-Datum', '2024-01-10')
$after = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' -and ($probePosts + $anchors | ForEach-Object { "Nooit aangerekend: $_" }) -contains $_.wat_er_staat })
Test-That 'TASK-47 fix 5 nooitbewaar after excel closes none of the five and opens none of the anchors' (
    $sv.code -eq 0 -and $after.Count -eq 5 -and @($after | Where-Object { $_.afhandeling }).Count -eq 0) "$(Show $sv) $($after | ConvertTo-Json -Compress)"

# ---- fix 4: the close step touches only the script's own rows. An Expert Vermoeden whose text starts like a script row but in another case stays open.
$fpV2x = 'b6' * 32
$re = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV2x, '-Pagina', '1', '-WatErStaat', 'Meerwerk zonder post: regel van de Expert', '-Bedrag', '1234', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Vraag van de Expert?')
[void](Invoke-Excel $pc)
$ex = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -ceq 'Meerwerk zonder post: regel van de Expert' })
Test-That 'TASK-47 fix 4 an Expert Vermoeden "Meerwerk zonder post: ..." is not closed by the script (only its exact own rows are)' ($re.code -eq 0 -and $ex.Count -eq 1 -and -not $ex[0].afhandeling) "$(Show $re) $($ex | ConvertTo-Json -Compress)"

# ---- fix 3: a line linked to a meetstaat Post is held against that Post's price, not the price of the Post it counts as
# Offerte Vloer: "Vloer tegel" 1.000,00. Meetstaat Vloer: "Vloer tegel m" 1.200,00, counting as the Offerte Post (a chain from before koppel
# refused them). Vordering 9 charges 1.200,00 at 100% on a line linked to the meetstaat Post: it fits that Post, no Fout.
$fpVo = 'e7' * 32; New-Doc $fpVo 'Offertes\offerte-vloer.pdf' '2026-01-10'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpVo`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Vloer tegel`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$fpMs = 'e8' * 32; New-Doc $fpMs 'Meetstaten\meetstaat-vloer.pdf' '2026-02-10'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpMs`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Vloer tegel m`", `"prijs_cent`": 120000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$fpV9 = 'e9' * 32; New-Doc $fpV9 'Vorderingen\vordering-9.pdf' '2026-11-01'
[void](Save-Lezing @"
{ "vingerafdruk": "$fpV9", "vordering": { "project": "$pc", "nummer": 9, "datum": "2026-11-01", "regels": [
    { "pagina": 1, "tekst": "Tegelwerk vloer", "aandeel_bp": 10000, "bedrag_cent": 120000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp'))
$wv = Get-Waarden
$moId = [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpVo })[0].posten)[0].id
$msId = [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpMs })[0].posten)[0].id
$v9Id = [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpV9 })[0].vordering.regels)[0].id
[void](Invoke-Bulk "UPDATE posten SET post_id = $moId WHERE id = $msId; UPDATE vorderingsregels SET post_id = $msId, gekoppeld_door = 'Claude' WHERE id = $v9Id;")
[void](Invoke-Excel $pc)
Test-That 'TASK-47 fix 3 a line linked to a meetstaat Post that counts as an Offerte Post is held against the meetstaat price (1.200,00): no Fout' (
    @(Get-Regel $pc 'Aangerekend bedrag wijkt af van de Post: Tegelwerk vloer').Count -eq 0) ''

# ---- fix 6: a line charged less than its share asks whether the work is partly done or forgotten, not about meerwerk
$fpMn = 'f1' * 32; New-Doc $fpMn 'Offertes\offerte-minder.pdf' '2026-01-10'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpMn`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Minder werk`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$fpV10 = 'f2' * 32; New-Doc $fpV10 'Vorderingen\vordering-10.pdf' '2026-12-01'
function Set-V10([int]$cent) {
    [void](Save-Lezing "{ `"vingerafdruk`": `"$fpV10`", `"vordering`": { `"project`": `"$pc`", `"nummer`": 10, `"datum`": `"2026-12-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Minder werk`", `"aandeel_bp`": 10000, `"bedrag_cent`": $cent, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
}
Set-V10 30000
[void](Invoke-Excel $pc)
$mn = @(Get-Regel $pc 'Aangerekend bedrag wijkt af van de Post: Minder werk')
Test-That 'TASK-47 fix 6 a line charged below its Post asks whether the work is partly done or a part was forgotten, and does not ask about meerwerk' (
    $mn.Count -eq 1 -and $mn[0].bedrag_cent -eq 20000 -and $mn[0].vraag -match 'minder dan' -and $mn[0].vraag -match 'voor een deel' -and $mn[0].vraag -match 'vergeten' -and $mn[0].vraag -notmatch 'meerwerk|meerhoeveelheid') ($mn | ConvertTo-Json -Compress)

# ---- fix 7: a Vermoeden the script closed reopens when the line is wrong again
Set-V10 50000
[void](Invoke-Excel $pc)
$closedRow = @(Get-Regel $pc 'Aangerekend bedrag wijkt af van de Post: Minder werk 300,00')
Test-That 'TASK-47 fix 7 the line is right now: the Vermoeden is closed by the script, the row stays' ($closedRow.Count -eq 1 -and $closedRow[0].afhandeling -match '^gesloten door het script') ($closedRow | ConvertTo-Json -Compress)
Set-V10 30000
[void](Invoke-Excel $pc)
$reopen = @(Get-Regel $pc 'Aangerekend bedrag wijkt af van de Post: Minder werk 300,00')
Test-That 'TASK-47 fix 7 the same wrong line again reopens that row (one row, no Afhandeling)' ($reopen.Count -eq 1 -and -not $reopen[0].afhandeling) ($reopen | ConvertTo-Json -Compress)

# ---- fix 7: a line linked to a Post without a price does not fall back to the Post of the same name: it asks for the price
$fpPl = 'f3' * 32; New-Doc $fpPl 'Offertes\offerte-prijsloos.pdf' '2026-01-10'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpPl`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Prijsloos werk`", `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$fpPm = 'f4' * 32; New-Doc $fpPm 'Offertes\offerte-prijsmet.pdf' '2026-01-10'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpPm`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Prijsloos werk`", `"prijs_cent`": 40000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$fpV11 = 'f5' * 32; New-Doc $fpV11 'Vorderingen\vordering-11.pdf' '2027-01-01'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV11`", `"vordering`": { `"project`": `"$pc`", `"nummer`": 11, `"datum`": `"2027-01-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Prijsloos werk`", `"aandeel_bp`": 10000, `"bedrag_cent`": 40000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
$wv = Get-Waarden
$plId = [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpPl })[0].posten)[0].id
$v11Id = [string]@(@($wv.documenten | Where-Object { $_.vingerafdruk -eq $fpV11 })[0].vordering.regels)[0].id
$rk = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $v11Id, '-Post', $plId, '-Door', 'Claude')
[void](Invoke-Excel $pc)
$pl = @(Get-Regel $pc 'Aangerekend bedrag wijkt af van de Post: Prijsloos werk')
Test-That 'TASK-47 fix 7 a line linked to a Post with no price is a Vermoeden asking for the price (not matched to the Post of the same name, which would fit)' (
    $rk.code -eq 0 -and $pl.Count -eq 1 -and $pl[0].zekerheid -eq 'vermoeden' -and $pl[0].vraag -match 'geen prijs') "$(Show $rk) $($pl | ConvertTo-Json -Compress)"

# ---- TASK-48 rule, one helper: only an open Fout of the Expert that is about the same thing covers a script row
# Offerte Dekking: Posten "Zonder dekking" and "Gesloten dekking" (500,00 each); Vordering 12 charges both at 100% for 700,00 (200,00 more,
# page 1). An open Expert Fout with the same page and amount that names neither line ("Iets heel anders") covers nothing. A closed
# Fout "Nooit aangerekend: Gesloten dekking" (a script kind of row, closed) covers nothing either.
$fpDk = 'f6' * 32; New-Doc $fpDk 'Offertes\offerte-dekking.pdf' '2026-01-10'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpDk`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Zonder dekking`", `"prijs_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Gesloten dekking`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$fpV12 = 'f7' * 32; New-Doc $fpV12 'Vorderingen\vordering-12.pdf' '2027-02-01'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV12`", `"vordering`": { `"project`": `"$pc`", `"nummer`": 12, `"datum`": `"2027-02-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Zonder dekking`", `"aandeel_bp`": 10000, `"bedrag_cent`": 70000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Gesloten dekking`", `"aandeel_bp`": 10000, `"bedrag_cent`": 70000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
$e1 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV12, '-Pagina', '1', '-WatErStaat', 'Iets heel anders', '-Bedrag', '20000', '-Waarom', 'x', '-Zekerheid', 'zeker')
# The 'fout' verb refuses this text since TASK-49, so the closed script-kind row goes in with the database tool.
[void](Invoke-Bulk "INSERT INTO fouten (document_id, pagina, wat_er_staat, bedrag_cent, waarom, afhandeling, zekerheid, vraag) SELECT id, 1, 'Nooit aangerekend: Gesloten dekking 700,00', 20000, 'x', 'gesloten', 'vermoeden', 'Vraag?' FROM documenten WHERE vingerafdruk = '$fpV12';")
$e2 = @{ code = 0 }
[void](Invoke-Excel $pc)
$dk = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: *dekking*' })
Test-That 'TASK-47 dedupe a different open Fout with the same page and amount (it names neither line) covers nothing: both script rows stay open' (
    $e1.code -eq 0 -and $dk.Count -eq 2 -and @($dk | Where-Object { $_.afhandeling }).Count -eq 0) "$(Show $e1) $($dk | ConvertTo-Json -Compress)"
Test-That 'TASK-47 dedupe a closed Nooit-aangerekend row with the same page and amount gives no cover' (
    $e2.code -eq 0 -and @($dk | Where-Object { $_.wat_er_staat -match 'Gesloten dekking' -and -not $_.afhandeling }).Count -eq 1) ($dk | ConvertTo-Json -Compress)

# ---- TASK-49 AC2: a one-typo name match never charges a Post. Offerte Typo (signed 2024-01-10): three anchors that equal their lines, and the
# Posten Gevelsteen, Dakbalken, Raamdorpel. The lines are Gevelsteer, Dakbalkon, Raamdorpels (one letter off: another word). All three
# Posten stay never-charged Vermoeden, open; the question of each names the Post and the line that looks like it.
$fpTy = 'f8' * 32; New-Doc $fpTy 'Offertes\offerte-typo.pdf' '2024-01-10'
$tyAnch = @('Typo anker een', 'Typo anker twee', 'Typo anker drie'); $tyPost = @('Gevelsteen', 'Dakbalken', 'Raamdorpel'); $tyLine = @('Gevelsteer', 'Dakbalkon', 'Raamdorpels')
$tp = (($tyAnch + $tyPost) | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "prijs_cent": 10000, "btw_bp": 600 }' }) -join ",`n"
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpTy`", `"posten`": [ $tp ] }" @('-TeltNietOp'))
$fpV13 = 'f9' * 32; New-Doc $fpV13 'Vorderingen\vordering-13.pdf' '2027-03-01'
$tl = (($tyAnch + $tyLine) | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 }' }) -join ",`n"
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV13`", `"vordering`": { `"project`": `"$pc`", `"nummer`": 13, `"datum`": `"2027-03-01`", `"regels`": [ $tl ] } }" @('-TeltNietOp'))
[void](Invoke-Excel $pc)
$ty = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' -and $_.document -eq $fpTy })
for ($i = 0; $i -lt 3; $i++) {
    $hit = @($ty | Where-Object { $_.wat_er_staat -eq "Nooit aangerekend: $($tyPost[$i])" })
    Test-That "TASK-49 AC2 the line '$($tyLine[$i])' does not charge '$($tyPost[$i])': a never-charged Vermoeden, open, its question names both names" (
        $hit.Count -eq 1 -and $hit[0].zekerheid -eq 'vraag' -and -not $hit[0].afhandeling -and $hit[0].vraag -match [regex]::Escape($tyPost[$i]) -and $hit[0].vraag -cmatch [regex]::Escape($tyLine[$i])) ($ty | ConvertTo-Json -Compress)
}
Test-That 'TASK-49 AC2 the anchors that equal their lines are charged by name (not raised)' (@($ty | Where-Object { $_.wat_er_staat -match 'anker' }).Count -eq 0) ($ty | ConvertTo-Json -Compress)

# TASK-49 fix round 1: lines one typo off count toward "half of the Posten are named" but charge nothing. Offerte Half has five Posten;
# two lines equal two Posten and two lines are one letter off two others: four of five are named, so the fifth (Schilderwerk) is never charged
# and stays a Vermoeden, and the two near Posten stay Vermoeden with the line in its own case in the question.
$fpHf = 'fa' * 32; New-Doc $fpHf 'Offertes\offerte-half.pdf' '2024-01-10'
$hfPost = @('Vloertegels', 'Plafondplaat', 'Dakgoten', 'Gevelsteen', 'Schilderwerk'); $hfLine = @('Vloertegels', 'Plafondplaat', 'Dakgoter', 'Gevelsteer')
$hp = ($hfPost | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "prijs_cent": 10000, "btw_bp": 600 }' }) -join ",`n"
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpHf`", `"posten`": [ $hp ] }" @('-TeltNietOp'))
$fpV14 = 'fb' * 32; New-Doc $fpV14 'Vorderingen\vordering-14.pdf' '2027-04-01'
$hl = ($hfLine | ForEach-Object { '{ "pagina": 1, "tekst": "' + $_ + '", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 600 }' }) -join ",`n"
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV14`", `"vordering`": { `"project`": `"$pc`", `"nummer`": 14, `"datum`": `"2027-04-01`", `"regels`": [ $hl ] } }" @('-TeltNietOp'))
[void](Invoke-Excel $pc)
$hf = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' -and $_.document -eq $fpHf })
$hfNames = @($hf | ForEach-Object { $_.wat_er_staat } | Sort-Object)
Test-That 'TASK-49 fix 1 typo lines count toward the half rule: the never-charged Post is still raised, with the two near Posten, and the two exact lines charge theirs' (
    $hfNames.Count -eq 3 -and ($hfNames -contains 'Nooit aangerekend: Schilderwerk') -and ($hfNames -contains 'Nooit aangerekend: Dakgoten') -and ($hfNames -contains 'Nooit aangerekend: Gevelsteen')) ($hf | ConvertTo-Json -Compress)
$hd = @($hf | Where-Object { $_.wat_er_staat -match 'Dakgoten' })
Test-That 'TASK-49 fix 3 the question quotes the near line in its own case' ($hd.Count -eq 1 -and $hd[0].vraag -cmatch "'Dakgoter'") ($hd | ConvertTo-Json -Compress)

# The real typo pair kunststof/kunsstof: a near name charges nothing and asks.
$fpKu = 'fc' * 32; New-Doc $fpKu 'Offertes\offerte-kunst.pdf' '2024-01-10'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpKu`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Afvoerputje kunststof`", `"prijs_cent`": 30000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Anker kunst`", `"prijs_cent`": 10000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$fpV15 = 'fd' * 32; New-Doc $fpV15 'Vorderingen\vordering-15.pdf' '2027-05-01'
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpV15`", `"vordering`": { `"project`": `"$pc`", `"nummer`": 15, `"datum`": `"2027-05-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Afvoerputje kunsstof`", `"aandeel_bp`": 10000, `"bedrag_cent`": 30000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Anker kunst`", `"aandeel_bp`": 10000, `"bedrag_cent`": 10000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
[void](Invoke-Excel $pc)
$ku = @(Get-Fouten $pc | Where-Object { $_.wat_er_staat -like 'Nooit aangerekend:*' -and $_.document -eq $fpKu })
Test-That 'TASK-49 fix 3 kunststof/kunsstof is a near name: the Post stays a Vermoeden and its question names both names' (
    $ku.Count -eq 1 -and $ku[0].wat_er_staat -eq 'Nooit aangerekend: Afvoerputje kunststof' -and -not $ku[0].afhandeling -and $ku[0].vraag -cmatch 'Afvoerputje kunsstof') ($ku | ConvertTo-Json -Compress)

# TASK-49 fix 2: the fout verb refuses a text that starts like a row of the script (exact), and takes the same text in another case.
foreach ($own in @('Eindtotaal klopt niet met de groepstotalen', 'Groepstotaal klopt niet met zijn regels', 'Aangerekend bedrag wijkt af van de Post', 'Meerwerk zonder Post', 'Post zit niet in het gedrukte totaal', 'Nooit aangerekend')) {
    $rf = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV12, '-Pagina', '1', '-WatErStaat', "${own}: tekst van de Expert", '-Waarom', 'x')
    Test-That "TASK-49 fix 2 the fout verb refuses a text that starts '${own}:'" ($rf.code -ne 0 -and ($rf.out + $rf.err) -match 'Niet gedaan') (Show $rf)
}
$rf = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV12, '-Pagina', '1', '-WatErStaat', 'nooit aangerekend: tekst van de Expert', '-Waarom', 'x')
Test-That 'TASK-49 fix 2 the same text in another case is the Expert''s own and is stored' ($rf.code -eq 0) (Show $rf)

# ---- TASK-81 (EXP-10, EXP-18): a priced Post that its Offerte does not count is raised on that Offerte; a Vordering that charges it keeps its row
# Project TS81-PRO, Offerte Kelder (page 2, Totaal excl. BTW 1.450,00 = Graafwerk 1.000,00 + Kraanwerk 450,00). Not counted, with
# "geen bedrag in de totaalkolom" (a quantity with each unit price, unless said otherwise):
#   Pompput prefab: 2,00 stk x 1.250,00 = 2.500,00 -> Vermoeden, amount 250000
#   Variabele snelheidspomp 300,00, Vario-dak 400,00, Varkensstal 500,00, Optiek 600,00: words that only start like an option word -> Vermoeden each
#   VAR Regendouche 700,00, Optie: zonnescherm 800,00, Afstandsbediening extra ("optioneel") 54,90 -> nothing (the paper calls them options)
#   Kraan buiten: unit price 267,35, no quantity -> nothing (the Expert rule: unit price and quantity)
#   Dienstkraan A 1 st x 150,00 + Dienstkraan B 1 st x 300,00 right after the counted Kraanwerk 450,00: its breakdown -> nothing
#   Tegel A 2.5 m2 x 100,00 and Tegel B 2,5 m2 x 100,00 = 250,00 each (the decimal point and the decimal comma)
#   Afvoer forfait: quantity "forfait", unit price 120,00 -> Vermoeden of 120,00, the text has no "(forfait x ...)"
#   Boiler: a total price of 800,00 that is not counted -> Vermoeden of 800,00
#   Plaatsen van vloeren - Plinten 50,00 lm x 10,00 = 500,00: the Expert holds it in his own words -> the script row is stored closed
#   Pompput tuin 1,00 stk x 900,00: charged by name only, by a Vordering 2 line with no page (the t45-r1 shape)
# Offerte Kelder 2 holds "Septische put" 1,00 st x 1.500,00, not counted, linked as a new version to the Post "Septische put" of Offerte
# Kelder (not counted, no price). Vordering 1 (page 1) charges Pompput prefab 2.500,00, Boiler 900,00 and Septische put 1.500,00; the
# Expert links each line to its Post (Septische put to the top Post on Offerte Kelder, as t67-r3 Post 308).
$pc81 = 'TS81-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Prijs buiten totaal', '-Code', $pc81))
$fpQ = '81' * 32; [void](Invoke-Werkmap 'document' @('-Project', $pc81, '-Vingerafdruk', $fpQ, '-Kopie', 'Offertes\offerte-kelder.pdf'))
$fpQ2 = '83' * 32; [void](Invoke-Werkmap 'document' @('-Project', $pc81, '-Vingerafdruk', $fpQ2, '-Kopie', 'Offertes\offerte-kelder-2.pdf'))
$fpQV = '82' * 32; [void](Invoke-Werkmap 'document' @('-Project', $pc81, '-Vingerafdruk', $fpQV, '-Kopie', 'Vorderingen\vordering-k1.pdf', '-Datum', '2026-03-01'))
$fpQV2 = '84' * 32; [void](Invoke-Werkmap 'document' @('-Project', $pc81, '-Vingerafdruk', $fpQV2, '-Kopie', 'Vorderingen\vordering-k2.pdf', '-Datum', '2026-04-01'))
$nm = '"btw_bp": 600, "meegeteld": false, "waarom_niet": "geen bedrag in de totaalkolom"'
$kelder = @"
{ "vingerafdruk": "$fpQ",
  "posten": [ { "pagina": 2, "tekst": "Graafwerk", "prijs_cent": 100000, "btw_bp": 600 },
    { "pagina": 2, "tekst": "Pompput prefab", "hoeveelheid": "2,00 stk", "eenheidsprijs_cent": 125000, $nm },
    { "pagina": 2, "tekst": "Variabele snelheidspomp", "hoeveelheid": "1 st", "eenheidsprijs_cent": 30000, $nm },
    { "pagina": 2, "tekst": "Vario-dak", "hoeveelheid": "1 st", "eenheidsprijs_cent": 40000, $nm },
    { "pagina": 2, "tekst": "Varkensstal", "hoeveelheid": "1 st", "eenheidsprijs_cent": 50000, $nm },
    { "pagina": 2, "tekst": "Optiek", "hoeveelheid": "1 st", "eenheidsprijs_cent": 60000, $nm },
    { "pagina": 2, "tekst": "VAR Regendouche", "hoeveelheid": "1 st", "eenheidsprijs_cent": 70000, $nm },
    { "pagina": 2, "tekst": "Optie: zonnescherm", "hoeveelheid": "1 st", "eenheidsprijs_cent": 80000, $nm },
    { "pagina": 2, "tekst": "Kraan buiten", "eenheidsprijs_cent": 26735, $nm },
    { "pagina": 2, "tekst": "Afstandsbediening extra", "hoeveelheid": "1", "eenheidsprijs_cent": 5490, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optioneel, geen bedrag in de totaalkolom" },
    { "pagina": 2, "tekst": "Tegel A", "hoeveelheid": "2.5 m2", "eenheidsprijs_cent": 10000, $nm },
    { "pagina": 2, "tekst": "Tegel B", "hoeveelheid": "2,5 m2", "eenheidsprijs_cent": 10000, $nm },
    { "pagina": 2, "tekst": "Afvoer forfait", "hoeveelheid": "forfait", "eenheidsprijs_cent": 12000, $nm },
    { "pagina": 2, "tekst": "Boiler", "prijs_cent": 80000, $nm },
    { "pagina": 2, "tekst": "Plaatsen van vloeren - Plinten", "hoeveelheid": "50,00 lm", "eenheidsprijs_cent": 1000, $nm },
    { "pagina": 2, "tekst": "Pompput tuin", "hoeveelheid": "1,00 stk", "eenheidsprijs_cent": 90000, $nm },
    { "pagina": 2, "tekst": "Septische put", $nm },
    { "pagina": 2, "tekst": "Kraanwerk", "prijs_cent": 45000, "btw_bp": 600 },
    { "pagina": 2, "tekst": "Dienstkraan A", "hoeveelheid": "1 st", "eenheidsprijs_cent": 15000, $nm },
    { "pagina": 2, "tekst": "Dienstkraan B", "hoeveelheid": "1 st", "eenheidsprijs_cent": 30000, $nm } ],
  "totalen": [ { "pagina": 2, "label": "Totaal excl. BTW", "gedrukt_cent": 145000 } ] }
"@
$rq = Save-Lezing $kelder @('-TeltNietOp')
$rq2 = Save-Lezing "{ `"vingerafdruk`": `"$fpQ2`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Septische put`", `"hoeveelheid`": `"1,00 st`", `"eenheidsprijs_cent`": 150000, $nm } ] }" @('-TeltNietOp')
$rqv = Save-Lezing @"
{ "vingerafdruk": "$fpQV", "vordering": { "project": "$pc81", "nummer": 1, "datum": "2026-03-01", "regels": [
    { "pagina": 1, "tekst": "Pompput prefab", "aandeel_bp": 10000, "bedrag_cent": 250000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Boiler", "aandeel_bp": 10000, "bedrag_cent": 90000, "btw_bp": 600 },
    { "pagina": 1, "tekst": "Septische put", "aandeel_bp": 10000, "bedrag_cent": 150000, "btw_bp": 600 } ] } }
"@ @('-TeltNietOp')
$rqv2 = Save-Lezing "{ `"vingerafdruk`": `"$fpQV2`", `"vordering`": { `"project`": `"$pc81`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"tekst`": `"Pompput tuin`", `"aandeel_bp`": 10000, `"bedrag_cent`": 90000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
$wq = (Invoke-Werkmap 'waarden' @('-Project', $pc81)).out
$wqm = [regex]::Match($wq, "staat in '([^']+)'"); if ($wqm.Success) { $wq = [IO.File]::ReadAllText($wqm.Groups[1].Value, [Text.Encoding]::UTF8) }
$wq = $wq | ConvertFrom-Json
function Get-Q81Post([string]$fp, [string]$tekst) { return [string]@(@($wq.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].posten | Where-Object { $_.tekst -eq $tekst })[0].id }
function Get-Q81Line([string]$tekst) { return [string]@(@($wq.documenten | Where-Object { $_.vingerafdruk -eq $fpQV })[0].vordering.regels | Where-Object { $_.tekst -eq $tekst })[0].id }
$rk = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Q81Line 'Pompput prefab'), '-Post', (Get-Q81Post $fpQ 'Pompput prefab'), '-Door', 'Claude')
$rk2 = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Q81Line 'Boiler'), '-Post', (Get-Q81Post $fpQ 'Boiler'), '-Door', 'Claude')
$rk3 = Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-Q81Post $fpQ2 'Septische put'), '-Post', (Get-Q81Post $fpQ 'Septische put'), '-Door', 'Claude')
$rk4 = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', (Get-Q81Line 'Septische put'), '-Post', (Get-Q81Post $fpQ 'Septische put'), '-Door', 'Claude')
$rx = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpQ, '-Pagina', '2', '-WatErStaat', 'Plaatsen plinten Verdieping 1: 50,00 lm x 10,00 zonder bedrag in de totaalkolom', '-Bedrag', '50000', '-Waarom', 'niet in het totaal', '-Zekerheid', 'vermoeden', '-Tekst', 'Optie of vergeten?')
$plintId = [regex]::Match($rx.out, 'Fout (\d+)').Groups[1].Value
Test-That 'setup TASK-81: the Offertes, the Vorderingen, the links and the Expert Fout are stored' (
    ($rq.code + $rq2.code + $rqv.code + $rqv2.code + $rk.code + $rk2.code + $rk3.code + $rk4.code + $rx.code) -eq 0 -and $plintId) "$(Show $rq) $(Show $rq2) $(Show $rqv) $(Show $rqv2) $(Show $rk) $(Show $rk2) $(Show $rk3) $(Show $rk4) $(Show $rx)"
$r = Invoke-Excel $pc81
$q81 = @(Get-Fouten $pc81)
$pz = @($q81 | Where-Object { $_.document -eq $fpQ -and $_.wat_er_staat -like 'Post met prijs telt niet mee:*' })
$pomp = @($pz | Where-Object { $_.wat_er_staat -match 'Pompput prefab' })
Test-That 'TASK-81 AC1 a priced Post that its Offerte does not count is a Vermoeden on that Offerte and page, amount 2,00 x 1.250,00 = 2.500,00, with a question' (
    $r.code -eq 0 -and $pomp.Count -eq 1 -and $pomp[0].zekerheid -eq 'vermoeden' -and $pomp[0].pagina -eq 2 -and $pomp[0].bedrag_cent -eq 250000 -and $pomp[0].vraag -match 'optie' -and $pomp[0].vraag -match '2500,00') "$(Show $r) $($q81 | ConvertTo-Json -Compress)"
function Get-Q81Row([string]$name) { return @($pz | Where-Object { $_.wat_er_staat -like "Post met prijs telt niet mee: $name *" }) }
$pzJson = $pz | ConvertTo-Json -Compress
foreach ($c in @(@('Variabele snelheidspomp', 30000), @('Vario-dak', 40000), @('Varkensstal', 50000), @('Optiek', 60000))) {
    $row = @(Get-Q81Row $c[0])
    Test-That "TASK-81 fix 1 '$($c[0])' only starts like an option word: a Vermoeden of $($c[1])" ($row.Count -eq 1 -and $row[0].bedrag_cent -eq $c[1] -and -not $row[0].afhandeling) $pzJson
}
# TASK-110.20 (EXP-10, EXP-18, S22): a real VAR, an Optie and an optioneel Post are no longer left alone: each is a question with its amount.
$optQ = @($q81 | Where-Object { $_.wat_er_staat -match 'Regendouche|zonnescherm|Afstandsbediening' })
Test-That 'TASK-110.20 AC1 (EXP-10, EXP-18) a real VAR, an Optie and an optioneel Post are a question each (zekerheid vraag) with their amount 700,00, 800,00 and 54,90' (
    $optQ.Count -eq 3 -and @($optQ | Where-Object { $_.zekerheid -eq 'vraag' }).Count -eq 3 -and (@($optQ | ForEach-Object { [long]$_.bedrag_cent } | Sort-Object) -join ',') -eq '5490,70000,80000' -and
    @($optQ | Where-Object { $_.vraag -match 'optie' -and $_.vraag -match 'vergeten' }).Count -eq 3) $pzJson
Test-That 'TASK-81 fix 3 a unit price with no quantity is not enough (the Expert rule: unit price and quantity): Kraan buiten raises nothing' (@($q81 | Where-Object { $_.wat_er_staat -match 'Kraan buiten' }).Count -eq 0) $pzJson
# TASK-110.20 (S22): a breakdown is ONE question per counted Post (amount = that Post's price), never a skip and never one row per line.
$brk = @($q81 | Where-Object { $_.wat_er_staat -match 'Dienstkraan|Kraanwerk' })
Test-That 'TASK-110.20 AC2 (EXP-10, EXP-18) uncounted lines that add up to the counted Post just before them (its breakdown) are ONE question (vraag) for that Post, amount 450,00, naming both lines' (
    $brk.Count -eq 1 -and $brk[0].zekerheid -eq 'vraag' -and $brk[0].bedrag_cent -eq 45000 -and $brk[0].wat_er_staat -match 'Dienstkraan A' -and $brk[0].wat_er_staat -match 'Dienstkraan B' -and $brk[0].vraag -match 'Kraanwerk') $pzJson
$tegA = @(Get-Q81Row 'Tegel A'); $tegB = @(Get-Q81Row 'Tegel B')
Test-That 'TASK-81 fix 6 a quantity with a decimal point (2.5 m2) or comma (2,5 m2) is read in full: 2,5 x 100,00 = 250,00' (
    $tegA.Count -eq 1 -and $tegA[0].bedrag_cent -eq 25000 -and $tegB.Count -eq 1 -and $tegB[0].bedrag_cent -eq 25000) $pzJson
$afv = @(Get-Q81Row 'Afvoer forfait')
Test-That 'TASK-81 fix 8 a quantity with no number: the unit price 120,00, and the text has no "(forfait x ...)"' (
    $afv.Count -eq 1 -and $afv[0].bedrag_cent -eq 12000 -and ($afv[0].vraag + $afv[0].waarom) -notmatch 'forfait x') $pzJson
$plint = @(Get-Q81Row 'Plaatsen van vloeren - Plinten')
Test-That 'TASK-81 fix 4 a Post the Expert holds in his own words (same Document, page and amount, words of the Post) is stored closed with the link to his Fout: no double open row' (
    $plint.Count -eq 1 -and $plint[0].afhandeling -match "dezelfde bevinding als Fout $plintId\b") $pzJson
$tuin = @(Get-Q81Row 'Pompput tuin')
Test-That 'TASK-81 fix 2 an unlinked Vordering line of the same name is named in the Offerte question, with its amount; no "(pagina )" when the line has no page' (
    $tuin.Count -eq 1 -and $tuin[0].vraag -match 'Vordering 2 rekent het aan voor 900,00' -and ($tuin[0].vraag + $tuin[0].waarom) -notmatch '\(pagina \)|pagina \?') $pzJson
Test-That 'TASK-81 AC1 a counted Post raises nothing; every row of the check is a Vermoeden with a question, except (TASK-110.20) the question rows of an option word or a breakdown' (
    @($q81 | Where-Object { $_.wat_er_staat -match 'Graafwerk' }).Count -eq 0 -and @($pz | Where-Object { -not $_.vraag -or ($_.zekerheid -ne 'vermoeden' -and -not ($_.zekerheid -eq 'vraag' -and $_.wat_er_staat -match 'Regendouche|zonnescherm|Afstandsbediening|Dienstkraan')) }).Count -eq 0) $pzJson
$qv = @($q81 | Where-Object { $_.document -eq $fpQV -and $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Pompput prefab*' })
Test-That 'TASK-81 AC2 the Vordering row stays on the Vordering, page 1, with the charged 2.500,00' ($qv.Count -eq 1 -and $qv[0].pagina -eq 1 -and $qv[0].bedrag_cent -eq 250000 -and -not $qv[0].afhandeling) ($q81 | ConvertTo-Json -Compress)
Test-That 'TASK-81 AC2 the two rows are linked: the Vordering row names the Offerte row by number, the Offerte row names the Vordering row, the Vordering and its page' (
    $qv.Count -eq 1 -and $pomp.Count -eq 1 -and $qv[0].waarom -match "Fout $($pomp[0].id)\b" -and $pomp[0].waarom -match "Fout $($qv[0].id)\b" -and
    $pomp[0].vraag -match 'Vordering 1 \(pagina 1\)') ($q81 | ConvertTo-Json -Compress)
$boil = @(Get-Q81Row 'Boiler')
$boilV = @($q81 | Where-Object { $_.document -eq $fpQV -and $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Boiler*' })
Test-That 'TASK-81 fix 5 a linked Post with a total price that is not counted, charged another amount: both rows (800,00 on the Offerte, 100,00 on the Vordering) and linked' (
    $boil.Count -eq 1 -and $boil[0].bedrag_cent -eq 80000 -and $boilV.Count -eq 1 -and $boilV[0].bedrag_cent -eq 10000 -and
    $boilV[0].waarom -match "Fout $($boil[0].id)\b" -and $boil[0].waarom -match "Fout $($boilV[0].id)\b") ($q81 | ConvertTo-Json -Compress)
$sep = @($q81 | Where-Object { $_.document -eq $fpQ2 -and $_.wat_er_staat -like 'Post met prijs telt niet mee: Septische put *' })
$sepV = @($q81 | Where-Object { $_.document -eq $fpQV -and $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Septische put*' })
Test-That 'TASK-81 fix 7 a new version of the Post follows the chain: the line charged on the top Post is named in its question, and the two rows are linked' (
    $sep.Count -eq 1 -and $sep[0].bedrag_cent -eq 150000 -and $sep[0].vraag -match 'Vordering 1 \(pagina 1\) rekent het aan voor 1500,00' -and $sepV.Count -eq 1 -and
    $sepV[0].waarom -match "Fout $($sep[0].id)\b" -and $sep[0].waarom -match "Fout $($sepV[0].id)\b") ($q81 | ConvertTo-Json -Compress)
$r = Invoke-Excel $pc81
$q81b = @(Get-Fouten $pc81)
$pomp2 = @($q81b | Where-Object { $_.document -eq $fpQ -and $_.wat_er_staat -like 'Post met prijs telt niet mee: Pompput prefab *' })
$qv2 = @($q81b | Where-Object { $_.document -eq $fpQV -and $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Pompput prefab*' })
Test-That 'TASK-81 AC2 run again: still one row each, each link named once' (
    $pomp2.Count -eq 1 -and $qv2.Count -eq 1 -and $pomp2[0].id -eq $pomp[0].id -and
    ([regex]::Matches($qv2[0].waarom, "Fout $($pomp[0].id)\b")).Count -eq 1 -and ([regex]::Matches($pomp2[0].waarom, "Fout $($qv[0].id)\b")).Count -eq 1) ($q81b | ConvertTo-Json -Compress)
# Read again with the pompput counted (2.500,00 in the total column): the Offerte row no longer holds and is closed by the script, the row stays.
[void](Save-Lezing $kelder.Replace('"eenheidsprijs_cent": 125000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "geen bedrag in de totaalkolom"', '"eenheidsprijs_cent": 125000, "prijs_cent": 250000, "btw_bp": 600').Replace('"gedrukt_cent": 145000', '"gedrukt_cent": 395000') @('-TeltNietOp'))
$r = Invoke-Excel $pc81
$pomp3 = @(Get-Fouten $pc81 | Where-Object { $_.document -eq $fpQ -and $_.wat_er_staat -like 'Post met prijs telt niet mee: Pompput prefab *' })
Test-That 'TASK-81 AC1 once the Post counts, the script closes its Offerte row, the row stays' ($pomp3.Count -eq 1 -and $pomp3[0].afhandeling -match '^gesloten door het script') ($pomp3 | ConvertTo-Json -Compress)
$rf = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpQ, '-Pagina', '2', '-WatErStaat', 'Post met prijs telt niet mee: tekst van de Expert', '-Waarom', 'x')
Test-That 'TASK-81 the fout verb refuses a text that starts like the new row of the script' ($rf.code -ne 0 -and ($rf.out + $rf.err) -match 'Niet gedaan') (Show $rf)

# ---- TASK-95 (EXP-10, EXP-18): the line check holds the lines of one Post together, and never holds a line against a Factuur's Post
# Offerte: Afbraak trap 913,75; Budget Vergunning 180,00. Factuur (copy name starts with Factuur): Extra korting -4.160,94.
# Vordering 1: Afbraak trap 866,77 (90%), Budget Vergunning 145,25, Extra korting -4.976,60 (no Post of the Offerte, no link).
# Vordering 2: Afbraak trap 46,98 (50%), Budget Vergunning 387,97.
#   Afbraak trap: 866,77 + 46,98 = 913,75 = the Post: nothing (AC1).
#   Extra korting: only a Factuur Post has that name: nothing (AC2).
#   Budget Vergunning: 145,25 + 387,97 = 533,22 against 180,00: one row, 353,22 over, no line row besides (AC3).
$pc95 = 'TS95-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Een Post over regels', '-Code', $pc95))
$f95o = '95' * 32; $f95f = '96' * 32; $f95a = '97' * 32; $f95b = '98' * 32
foreach ($d in @(@($f95o, 'Offertes\offerte-trap.pdf', '2026-01-10'), @($f95f, 'Facturen\2026-12-15 - Factuur 25700103 - Vordering 1.pdf', '2026-12-15'), @($f95a, 'Vorderingen\vordering-t1.pdf', '2026-03-01'), @($f95b, 'Vorderingen\vordering-t2.pdf', '2026-04-01'))) {
    [void](Invoke-Werkmap 'document' @('-Project', $pc95, '-Vingerafdruk', $d[0], '-Kopie', $d[1], '-Datum', $d[2]))
}
$r1 = Save-Lezing "{ `"vingerafdruk`": `"$f95o`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Afbraak trap`", `"prijs_cent`": 91375, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Budget Vergunning`", `"prijs_cent`": 18000, `"btw_bp`": 600 } ] }" @('-TeltNietOp')
$r2 = Save-Lezing "{ `"vingerafdruk`": `"$f95f`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Extra korting`", `"prijs_cent`": -416094, `"btw_bp`": 600 } ] }" @('-TeltNietOp')
$r3 = Save-Lezing "{ `"vingerafdruk`": `"$f95a`", `"vordering`": { `"project`": `"$pc95`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Afbraak trap`", `"aandeel_bp`": 9000, `"bedrag_cent`": 86677, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Budget Vergunning`", `"aandeel_bp`": 10000, `"bedrag_cent`": 14525, `"btw_bp`": 600 }, { `"pagina`": 2, `"tekst`": `"Extra korting`", `"aandeel_bp`": 10000, `"bedrag_cent`": -497660, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
$r4 = Save-Lezing "{ `"vingerafdruk`": `"$f95b`", `"vordering`": { `"project`": `"$pc95`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Afbraak trap`", `"aandeel_bp`": 5000, `"bedrag_cent`": 4698, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Budget Vergunning`", `"aandeel_bp`": 10000, `"bedrag_cent`": 38797, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
Test-That 'setup TASK-95: the Offerte, the Factuur and two Vorderingen are stored' (($r1.code + $r2.code + $r3.code + $r4.code) -eq 0) "$(Show $r1) $(Show $r2) $(Show $r3) $(Show $r4)"
# The Expert links the lines of the two Posten (as in the run); Extra korting stays unlinked.
$w95 = Get-Waarden $pc95
$lines95 = @($w95.documenten | Where-Object { $_.vordering } | ForEach-Object { @($_.vordering.regels) })
$posts95 = @($w95.documenten | Where-Object { $_.vingerafdruk -eq $f95o } | ForEach-Object { @($_.posten) })
$rk95 = 0
foreach ($l in @($lines95 | Where-Object { $_.tekst -ne 'Extra korting' })) {
    $pid95 = @($posts95 | Where-Object { $_.tekst -eq $l.tekst })[0].id
    $rk95 += (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$l.id, '-Post', [string]$pid95, '-Door', 'Claude')).code
}
Test-That 'setup TASK-95: the four lines of the two Posten are linked' ($rk95 -eq 0 -and $lines95.Count -eq 5)
$r = Invoke-Excel $pc95
$q95 =@(Get-Fouten $pc95)
$q95Json = $q95 | ConvertTo-Json -Compress
Test-That 'TASK-95 AC1 the lines of one Post over two Vorderingen (866,77 + 46,98 = 913,75, the Post) raise nothing' ($r.code -eq 0 -and @($q95 | Where-Object { $_.wat_er_staat -match 'Afbraak trap' }).Count -eq 0) $q95Json
Test-That 'TASK-95 AC2 a line whose only namesake is a Factuur Post (Extra korting) is not held against it' (@($q95 | Where-Object { $_.wat_er_staat -match 'Extra korting' }).Count -eq 0) $q95Json
$bud = @($q95 | Where-Object { $_.wat_er_staat -match 'Budget Vergunning' })
$budSum = @($bud | Where-Object { $_.wat_er_staat -like 'Post meer dan 100% aangerekend*' })
Test-That 'TASK-95 AC3 a real overrun of a Post (145,25 + 387,97 = 533,22 against 180,00) is still raised once as the sum over 100%, 353,22' (
    $budSum.Count -eq 1 -and $budSum[0].bedrag_cent -eq 35322) $q95Json
Test-That 'TASK-95 AC3 the line of 145,25 (less than its Post, the other line charges the rest) raises no row of its own; only the line of 387,97, alone above the Post, may' (
    @($bud | Where-Object { $_.bedrag_cent -eq 3475 }).Count -eq 0 -and @($bud | Where-Object { $_.wat_er_staat -like 'Aangerekend*' -and $_.bedrag_cent -ne 20797 }).Count -eq 0) $q95Json

# ---- TASK-95 fix round 1 (reviewer): the grouping hides no real overcharge, and a Factuur's Post is left out of every check
# Offerte: Plafond 1.000,00; Stucwerk 1.000,00 (not counted); Korting klant -1.000,00. Factuur: Meerkost 500,00, Extra werk 300,00, Extra werk 2 300,00.
# Vordering 1 / 2 (lines linked to the Post of their name, except Extra werk 2):
#   Plafond 50% 800,00 + 20% 200,00: the amounts add up to the Post but the shares claim 70%: the line row of V1 stays (800,00 against 500,00: 300,00).
#   Stucwerk the same on a Post that is not counted: Get-Overaanrekeningen skips it, so the line row of V1 stays (300,00).
#   Korting klant 100% -1.000,00 on both: 2.000,00 against -1.000,00: one sum row of 1.000,00.
#   Meerkost 400,00 + 400,00 linked to a Factuur Post: no row at all (neither line nor sum check).
#   Extra werk 300,00 (linked to a Factuur Post) and Extra werk 2 300,00 (unlinked, a Factuur has the name), both under Meerwerk:
#   "Meerwerk zonder Post" with a text that says a Factuur has the Post.
$pc95b = 'TS95B-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Een Post over regels 2', '-Code', $pc95b))
$g1 = 'a5' * 32; $g2 = 'a6' * 32; $g3 = 'a7' * 32; $g4 = 'a8' * 32
foreach ($d in @(@($g1, 'Offertes\offerte-b.pdf', '2026-01-10'), @($g2, 'Facturen\2026-12-15 - Factuur 25700104 - Vordering 1.pdf', '2026-12-15'), @($g3, 'Vorderingen\vordering-b1.pdf', '2026-03-01'), @($g4, 'Vorderingen\vordering-b2.pdf', '2026-04-01'))) {
    [void](Invoke-Werkmap 'document' @('-Project', $pc95b, '-Vingerafdruk', $d[0], '-Kopie', $d[1], '-Datum', $d[2]))
}
$b1 = Save-Lezing "{ `"vingerafdruk`": `"$g1`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Plafond`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Stucwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600, `"meegeteld`": false, `"waarom_niet`": `"niet in het totaal`" }, { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Korting klant`", `"prijs_cent`": -100000, `"btw_bp`": 600 } ] }" @('-TeltNietOp')
$b2 = Save-Lezing "{ `"vingerafdruk`": `"$g2`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Meerkost`", `"prijs_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Extra werk`", `"prijs_cent`": 30000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Extra werk 2`", `"prijs_cent`": 30000, `"btw_bp`": 600 } ] }" @('-TeltNietOp')
$b3 = Save-Lezing "{ `"vingerafdruk`": `"$g3`", `"vordering`": { `"project`": `"$pc95b`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Plafond`", `"aandeel_bp`": 5000, `"bedrag_cent`": 80000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Stucwerk`", `"aandeel_bp`": 5000, `"bedrag_cent`": 80000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Korting klant`", `"aandeel_bp`": 10000, `"bedrag_cent`": -100000, `"btw_bp`": 600 }, { `"pagina`": 2, `"tekst`": `"Meerkost`", `"bedrag_cent`": 40000, `"btw_bp`": 600 }, { `"pagina`": 2, `"tekst`": `"Extra werk`", `"bedrag_cent`": 30000, `"btw_bp`": 600, `"postgroep`": `"Meerwerk`" }, { `"pagina`": 2, `"tekst`": `"Extra werk 2`", `"bedrag_cent`": 30000, `"btw_bp`": 600, `"postgroep`": `"Meerwerk`" } ] } }" @('-TeltNietOp')
$b4 = Save-Lezing "{ `"vingerafdruk`": `"$g4`", `"vordering`": { `"project`": `"$pc95b`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Plafond`", `"aandeel_bp`": 2000, `"bedrag_cent`": 20000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Stucwerk`", `"aandeel_bp`": 2000, `"bedrag_cent`": 20000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Korting klant`", `"aandeel_bp`": 10000, `"bedrag_cent`": -100000, `"btw_bp`": 600 }, { `"pagina`": 2, `"tekst`": `"Meerkost`", `"bedrag_cent`": 40000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
Test-That 'setup TASK-95 round 1: the Offerte, the Factuur and two Vorderingen are stored' (($b1.code + $b2.code + $b3.code + $b4.code) -eq 0) "$(Show $b1) $(Show $b2) $(Show $b3) $(Show $b4)"
$wb = Get-Waarden $pc95b
$linesB = @($wb.documenten | Where-Object { $_.vordering } | ForEach-Object { @($_.vordering.regels) })
$postsB = @($wb.documenten | Where-Object { -not $_.vordering } | ForEach-Object { @($_.posten) })
$rkB = 0
foreach ($l in @($linesB | Where-Object { $_.tekst -ne 'Extra werk 2' })) {
    $rkB += (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$l.id, '-Post', [string](@($postsB | Where-Object { $_.tekst -eq $l.tekst })[0].id), '-Door', 'Claude')).code
}
Test-That 'setup TASK-95 round 1: the lines are linked to the Post of their name (Extra werk 2 stays unlinked)' ($rkB -eq 0 -and $linesB.Count -eq 10) "$rkB $($linesB.Count)"
$r = Invoke-Excel $pc95b
$qB = @(Get-Fouten $pc95b)
$qBJson = $qB | ConvertTo-Json -Compress
$plaf = @($qB | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Plafond*' })
Test-That 'TASK-95 fix 1 amounts that add up to the Post while the stated shares claim less (50% + 20%, 800,00 + 200,00) are not held: the line row of 300,00 stays' (
    $r.code -eq 0 -and $plaf.Count -eq 1 -and $plaf[0].bedrag_cent -eq 30000) $qBJson
$stuc = @($qB | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Stucwerk*' })
Test-That 'TASK-95 fix 2 two lines on a Post that is not counted: the sum check skips that Post, so the line row of 300,00 stays' ($stuc.Count -eq 1 -and $stuc[0].bedrag_cent -eq 30000) $qBJson
$kor = @($qB | Where-Object { $_.wat_er_staat -match 'Korting klant' })
Test-That 'TASK-95 fix 3 a Korting Post charged twice (-1.000,00 and -1.000,00 at 100%): one sum row of 1.000,00, no line row' (
    $kor.Count -eq 1 -and $kor[0].wat_er_staat -like 'Post meer dan 100% aangerekend*' -and $kor[0].bedrag_cent -eq 100000) $qBJson
Test-That 'TASK-95 fix 4 two lines linked to a Factuur Post (400,00 + 400,00 against 500,00): no line row and no sum row' (@($qB | Where-Object { $_.wat_er_staat -match 'Meerkost' }).Count -eq 0) $qBJson
$mw = @($qB | Where-Object { $_.wat_er_staat -like 'Meerwerk zonder Post:*' })
$mw1 = @($mw | Where-Object { $_.wat_er_staat -match 'Extra werk 2' }); $mw0 = @($mw | Where-Object { $_.wat_er_staat -notmatch 'Extra werk 2' })
Test-That 'TASK-95 fix 5 a meerwerk line linked to a Factuur Post, and one whose only namesake is on a Factuur: Meerwerk zonder Post, and the text says a Factuur has the Post' (
    $mw.Count -eq 2 -and $mw0.Count -eq 1 -and $mw1.Count -eq 1 -and @($mw | Where-Object { $_.vraag -notmatch 'een Factuur is geen Offerte' -or $_.waarom -match 'heeft die naam' }).Count -eq 0) $qBJson

# ---- TASK-96 (EXP-10, EXP-18): one point, one row. A Post that an open Fout of the Expert holds already gets no second row of the script for the same money
# Offerte: Budget Vergunning 180,00. Vordering 1: Inname Parkeerverbod 145,25 (linked). Vordering 2: Vergunningen Stad 387,97 (linked).
#   Sum 533,22 against 180,00: 353,22 over (the row of the sum). Vordering 2's line alone is above the Post: its line row is 387,97 - 180,00 = 207,97.
# Case A: the Expert holds a Fout of 353,22 on Vordering 2 page 1 that names the line 'Vergunningen Stad' (not the Post name): neither script row is open.
# Case B: the Expert's Fout is 100,00 (other money): both rows of the script stay open, the Fout of the Expert too.
# Case C: the Fout of 353,22 names no line or Post of it ('Dakrand'): the rows stay open.
# Case D: the Fout of 353,22 is on another page: the rows stay open.
$script96 = @('Aangerekend bedrag wijkt af van de Post', 'Post meer dan 100% aangerekend')
function New-Budget96([string]$code, [string]$tag) {
    [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', "Een punt een rij $tag", '-Code', $code))
    $o = ('d96' + $tag[1]) * 16; $a = ('d97' + $tag[1]) * 16; $b = ('d98' + $tag[1]) * 16
    foreach ($d in @(@($o, "Offertes\offerte-$tag.pdf", '2026-01-10'), @($a, "Vorderingen\vordering-$tag-1.pdf", '2026-03-01'), @($b, "Vorderingen\vordering-$tag-2.pdf", '2026-04-01'))) {
        [void](Invoke-Werkmap 'document' @('-Project', $code, '-Vingerafdruk', $d[0], '-Kopie', $d[1], '-Datum', $d[2]))
    }
    $s1 = Save-Lezing "{ `"vingerafdruk`": `"$o`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Budget Vergunning`", `"prijs_cent`": 18000, `"btw_bp`": 600 } ] }" @('-TeltNietOp')
    $s2 = Save-Lezing "{ `"vingerafdruk`": `"$a`", `"vordering`": { `"project`": `"$code`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Inname Parkeerverbod`", `"aandeel_bp`": 10000, `"bedrag_cent`": 14525, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
    $s3 = Save-Lezing "{ `"vingerafdruk`": `"$b`", `"vordering`": { `"project`": `"$code`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Vergunningen Stad`", `"aandeel_bp`": 10000, `"bedrag_cent`": 38797, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
    $wx = Get-Waarden $code
    $post = @($wx.documenten | Where-Object { $_.vingerafdruk -eq $o } | ForEach-Object { @($_.posten) })[0].id
    $rk = 0
    foreach ($l in @($wx.documenten | Where-Object { $_.vordering } | ForEach-Object { @($_.vordering.regels) })) {
        $rk += (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$l.id, '-Post', [string]$post, '-Door', 'Claude')).code
    }
    return @{ setup = ($s1.code + $s2.code + $s3.code + $rk); b = $b }
}
function Get-Open96([string]$code) { return @(Get-Fouten $code | Where-Object { $p = $_.wat_er_staat; -not $_.afhandeling -and @($script96 | Where-Object { $p -like "$_*" }).Count -gt 0 }) }
$cases96 = @(
    @{ code = 'TS96A-PRO'; tag = '61'; page = '1'; cents = '35322'; what = 'Vergunningen Stad 387,97 (innames 1 op 1 doorgerekend)'; open = 0 },
    @{ code = 'TS96B-PRO'; tag = '62'; page = '1'; cents = '10000'; what = 'Vergunningen Stad 387,97 (innames 1 op 1 doorgerekend)'; open = 2 },
    @{ code = 'TS96C-PRO'; tag = '63'; page = '1'; cents = '35322'; what = 'Dakrand 3.500,00'; open = 2 },
    @{ code = 'TS96D-PRO'; tag = '64'; page = '2'; cents = '35322'; what = 'Vergunningen Stad 387,97 (innames 1 op 1 doorgerekend)'; open = 2 })
foreach ($c in $cases96) {
    $s = New-Budget96 $c.code $c.tag
    $rf = Invoke-Werkmap 'fout' @('-Vingerafdruk', $s.b, '-Pagina', $c.page, '-WatErStaat', $c.what, '-Bedrag', $c.cents, '-Waarom', 'Budget overschreden', '-Zekerheid', 'vermoeden', '-Tekst', 'Meerwerk afgesproken?')
    $r = Invoke-Excel $c.code
    $all96 = @(Get-Fouten $c.code); $open96 = @(Get-Open96 $c.code)
    $own96 = @($all96 | Where-Object { $_.wat_er_staat -eq $c.what })
    $j96 = $all96 | ConvertTo-Json -Compress
    Test-That "setup TASK-96 $($c.code): the Posts, the lines and the Fout of the Expert are stored" ($s.setup -eq 0 -and $rf.code -eq 0 -and $r.code -eq 0) "$($s.setup) $(Show $rf) $(Show $r)"
    Test-That "TASK-96 $($c.code) the rows of the script that stay open: $($c.open)" ($open96.Count -eq $c.open) $j96
    Test-That "TASK-96 $($c.code) the Fout of the Expert stays open and alone" ($own96.Count -eq 1 -and -not $own96[0].afhandeling) $j96
    if ($c.open -eq 0) {
        $linked = @($all96 | Where-Object { $_.wat_er_staat -like 'Post meer dan 100%*' -or $_.wat_er_staat -like 'Aangerekend bedrag*' })
        Test-That "TASK-96 AC1 $($c.code) the two script rows are stored closed with the link to the Fout of the Expert (no loss)" (
            $linked.Count -eq 2 -and @($linked | Where-Object { $_.afhandeling -match "^gesloten door het script: dezelfde bevinding als Fout $($own96[0].id) " }).Count -eq 2) $j96
    } else {
        $sum96 = @($open96 | Where-Object { $_.wat_er_staat -like 'Post meer dan 100%*' }); $line96 = @($open96 | Where-Object { $_.wat_er_staat -like 'Aangerekend*' })
        Test-That "TASK-96 $($c.code) a real overcharge is not hidden: the sum row of 353,22 and the line row of 207,97 are both open" (
            $sum96.Count -eq 1 -and $sum96[0].bedrag_cent -eq 35322 -and $line96.Count -eq 1 -and $line96[0].bedrag_cent -eq 20797) $j96
    }
}

# ---- TASK-96 fix round 1 (reviewer): a line row is covered only through a line that the covered sum is made of, and only a row about too much
# Offerte: Dakwerken 10.000,00; Extra goot 500,00 (a meerwerk Post linked to Dakwerken). Vordering 4: Dakwerken 5.000,00. Vordering 5
# (page 1): Dakwerken 6.000,00 and Extra goot 900,00. Dakwerken: 11.000,00 against 10.000,00, sum row 1.000,00 (the Expert holds a Fout of
# 1.000,00 on Vordering 5 page 1 that names it). Extra goot is held against its own Post (500,00): its line row of 400,00 is another
# money, so it stays open; the sum row of Dakwerken is closed behind the Fout of the Expert.
$pc96g = 'TS96G-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Een punt een rij meerwerk', '-Code', $pc96g))
$g96o = 'd967' * 16; $g96a = 'd977' * 16; $g96b = 'd987' * 16; $g96m = 'd997' * 16
foreach ($d in @(@($g96o, 'Offertes\offerte-g.pdf', '2026-01-10'), @($g96a, 'Vorderingen\vordering-g4.pdf', '2026-03-01'), @($g96b, 'Vorderingen\vordering-g5.pdf', '2026-04-01'), @($g96m, 'Offertes\meerwerk-g.pdf', '2026-02-01'))) {
    [void](Invoke-Werkmap 'document' @('-Project', $pc96g, '-Vingerafdruk', $d[0], '-Kopie', $d[1], '-Datum', $d[2]))
}
$g1 = Save-Lezing "{ `"vingerafdruk`": `"$g96o`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Dakwerken`", `"prijs_cent`": 1000000, `"btw_bp`": 600 } ] }" @('-TeltNietOp')
$g1m = Save-Lezing "{ `"vingerafdruk`": `"$g96m`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Extra goot`", `"prijs_cent`": 50000, `"btw_bp`": 600, `"soort`": `"meerwerk`" } ] }" @('-TeltNietOp')
$g2 = Save-Lezing "{ `"vingerafdruk`": `"$g96a`", `"vordering`": { `"project`": `"$pc96g`", `"nummer`": 4, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Dakwerken`", `"bedrag_cent`": 500000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
$g3 = Save-Lezing "{ `"vingerafdruk`": `"$g96b`", `"vordering`": { `"project`": `"$pc96g`", `"nummer`": 5, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Dakwerken`", `"bedrag_cent`": 600000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Extra goot`", `"bedrag_cent`": 90000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
$wg = Get-Waarden $pc96g
$postsG = @($wg.documenten | Where-Object { $_.vingerafdruk -in @($g96o, $g96m) } | ForEach-Object { @($_.posten) })
$tG = @($postsG | Where-Object { $_.tekst -eq 'Dakwerken' })[0].id; $mG = @($postsG | Where-Object { $_.tekst -eq 'Extra goot' })[0].id
$rkG = 0
foreach ($l in @($wg.documenten | Where-Object { $_.vordering } | ForEach-Object { @($_.vordering.regels) })) {
    $rkG += (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$l.id, '-Post', [string]$(if ($l.tekst -eq 'Extra goot') { $mG } else { $tG }), '-Door', 'Claude')).code
}
# The line is linked to the meerwerk Post first; the Post is linked to Dakwerken after (the verb refuses that order, a chain read in the earlier order stays).
[void](Invoke-Bulk "UPDATE posten SET post_id = $tG WHERE id = $mG;")
$rfG = Invoke-Werkmap 'fout' @('-Vingerafdruk', $g96b, '-Pagina', '1', '-WatErStaat', 'Dakwerken is voor 11.000,00 aangerekend', '-Bedrag', '100000', '-Waarom', 'Budget overschreden', '-Zekerheid', 'vermoeden', '-Tekst', 'Meerwerk afgesproken?')
$rG = Invoke-Excel $pc96g
$allG = @(Get-Fouten $pc96g); $jG = $allG | ConvertTo-Json -Compress
$sumT = @($allG | Where-Object { $_.wat_er_staat -like 'Post meer dan 100% aangerekend: 1 Dakwerken*' })
$lineM = @($allG | Where-Object { $_.wat_er_staat -like 'Aangerekend bedrag wijkt af van de Post: Extra goot*' })
Test-That 'setup TASK-96 round 1: the meerwerk Post is linked to Dakwerken, the lines to their Posts, the Fout of the Expert is stored' (($g1.code + $g1m.code + $g2.code + $g3.code + $rkG + $rfG.code + $rG.code) -eq 0) "$($g1.code) $($g2.code) $($g3.code) $rkG $(Show $rfG) $(Show $rG)"
Test-That 'TASK-96 round 1 the sum row of Dakwerken (1.000,00) is closed behind the Fout of the Expert' ($sumT.Count -eq 1 -and $sumT[0].bedrag_cent -eq 100000 -and $sumT[0].afhandeling -match '^gesloten door het script: dezelfde bevinding als Fout') $jG
Test-That 'TASK-96 round 1 the line row of the meerwerk line Extra goot (900,00 against its own Post 500,00: 400,00) is no part of that sum and stays open' ($lineM.Count -eq 1 -and $lineM[0].bedrag_cent -eq 40000 -and -not $lineM[0].afhandeling) $jG

# ---- TASK-96 rounding (the nit of the TASK-95 re-review): the allowance of 0,02 per line counts the lines that charge an amount, in both checks
# Offerte: Plafond 100,00. Vordering 1: Plafond 50,00 + 50,05 (no shares) and a line of 0,00, all linked to it. 100,05 against 100,00:
# two charging lines allow 0,04 (the line check does), so 0,05 over is raised; the zero line adds no allowance. 100,04 is within it.
$cases96r = @(@{ code = 'TS96E-PRO'; tag = '65'; second = 5005; rows = 1 }, @{ code = 'TS96F-PRO'; tag = '66'; second = 5004; rows = 0 })
foreach ($c in $cases96r) {
    [void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', "Afronding $($c.tag)", '-Code', $c.code))
    $o = ('d96' + $c.tag[1]) * 16; $a = ('d97' + $c.tag[1]) * 16
    foreach ($d in @(@($o, "Offertes\offerte-$($c.tag).pdf", '2026-01-10'), @($a, "Vorderingen\vordering-$($c.tag).pdf", '2026-03-01'))) {
        [void](Invoke-Werkmap 'document' @('-Project', $c.code, '-Vingerafdruk', $d[0], '-Kopie', $d[1], '-Datum', $d[2]))
    }
    $s1 = Save-Lezing "{ `"vingerafdruk`": `"$o`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Plafond`", `"prijs_cent`": 10000, `"btw_bp`": 600 } ] }" @('-TeltNietOp')
    $s2 = Save-Lezing "{ `"vingerafdruk`": `"$a`", `"vordering`": { `"project`": `"$($c.code)`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Plafond deel een`", `"bedrag_cent`": 5000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Plafond deel twee`", `"bedrag_cent`": $($c.second), `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Plafond deel nul`", `"bedrag_cent`": 0, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
    $wx = Get-Waarden $c.code
    $post = @($wx.documenten | Where-Object { $_.vingerafdruk -eq $o } | ForEach-Object { @($_.posten) })[0].id
    $rk = 0
    foreach ($l in @($wx.documenten | Where-Object { $_.vordering } | ForEach-Object { @($_.vordering.regels) })) {
        $rk += (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$l.id, '-Post', [string]$post, '-Door', 'Claude')).code
    }
    $r = Invoke-Excel $c.code
    $rows = @(Get-Open96 $c.code); $jr = (Get-Fouten $c.code) | ConvertTo-Json -Compress
    Test-That "TASK-96 rounding $($c.code) ($($c.second) cent on the second line): $($c.rows) row(s) of the script" (($s1.code + $s2.code + $rk + $r.code) -eq 0 -and $rows.Count -eq $c.rows -and ($c.rows -eq 0 -or $rows[0].bedrag_cent -eq 5)) $jr
}

# ---- TASK-103 (EXP-20, EXP-10): the btw rate of a counted Vordering line and Factuur line against the rate of its linked Post
# Offerte (Posten at 6% unless said): Werf 1.000,00; Container 500,00; Plafond 300,00 (voorwaarden: only for a home older than 10 years);
# Sloop 200,00 (no rate); Isolatie 200,00 at 21%; Dak 400,00; Afvoer 100,00.
# ABR 875,50 and Inname 145,25 (both 6%). Vordering 1 (every line linked to the Post of its name): Werf 1.000,00, ABR and Inname at 21%: ONE Vermoeden
#   (same Document, page and rates), the lines added up before rounding: (1.000,00 + 875,50 + 145,25) x 15% = 303,1125 = 303,11 (never 150,00 + 131,33 + 21,79 = 303,12).
#   Container at 6%: nothing. Plafond 300,00 at 21%: Vermoeden (conditional rate), 45,00. Sloop 200,00 at 21%: the Post has no rate: nothing.
#   Isolatie 200,00 at 6% (Post 21%): Zeker, 200,00 x 15% = 30,00 less. Dak 400,00 with no rate on the line: nothing.
#   Afvoer 100,00 at 21% but Niet meegeteld: nothing. A line linked to no Post (Los werk at 21%): nothing.
# Factuur (copy name starts with Factuur): Werf 1.000,00 at 21%, linked to the Post Werf: Zeker 150,00 on the Factuur.
$f103o = 'a1b0' * 16; $f103v = 'a2b0' * 16; $f103f = 'a3b0' * 16
$code103 = 'TS103-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Btw tarief', '-Code', $code103))
foreach ($d in @(@($f103o, 'Offertes\offerte-btw.pdf', '2026-01-10'), @($f103v, 'Vorderingen\vordering-btw.pdf', '2026-03-01'), @($f103f, 'Facturen\2026-03-05 - Factuur 25700031 - Vordering 1.pdf', '2026-03-05'))) {
    [void](Invoke-Werkmap 'document' @('-Project', $code103, '-Vingerafdruk', $d[0], '-Kopie', $d[1], '-Datum', $d[2]))
}
$o103 = @"
{ "vingerafdruk": "$f103o", "posten": [
  { "pagina": 1, "nummer": "1", "tekst": "Werf", "prijs_cent": 100000, "btw_bp": 600 },
  { "pagina": 1, "nummer": "2", "tekst": "Container", "prijs_cent": 50000, "btw_bp": 600 },
  { "pagina": 1, "nummer": "3", "tekst": "Plafond", "prijs_cent": 30000, "btw_bp": 600, "voorwaarden": "6% enkel voor een woning ouder dan 10 jaar" },
  { "pagina": 1, "nummer": "4", "tekst": "Sloop", "prijs_cent": 20000 },
  { "pagina": 1, "nummer": "5", "tekst": "Isolatie", "prijs_cent": 20000, "btw_bp": 2100 },
  { "pagina": 1, "nummer": "6", "tekst": "Dak", "prijs_cent": 40000, "btw_bp": 600 },
  { "pagina": 1, "nummer": "7", "tekst": "Afvoer", "prijs_cent": 10000, "btw_bp": 600 },
  { "pagina": 1, "nummer": "8", "tekst": "ABR", "prijs_cent": 87550, "btw_bp": 600 },
  { "pagina": 1, "nummer": "9", "tekst": "Inname", "prijs_cent": 14525, "btw_bp": 600 },
  { "pagina": 1, "nummer": "10", "tekst": "Verf", "prijs_cent": 100000, "btw_bp": 1200 },
  { "pagina": 1, "nummer": "11", "tekst": "Plamuur", "prijs_cent": 60000, "btw_bp": 1200 },
  { "pagina": 1, "nummer": "12", "tekst": "Gevel", "prijs_cent": 40000, "btw_bp": 600 } ] }
"@
$v103 = @"
{ "vingerafdruk": "$f103v", "vordering": { "project": "$code103", "nummer": 1, "datum": "2026-03-01", "regels": [
  { "pagina": 1, "tekst": "Werf", "aandeel_bp": 10000, "bedrag_cent": 100000, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Container", "aandeel_bp": 10000, "bedrag_cent": 50000, "btw_bp": 600 },
  { "pagina": 1, "tekst": "Plafond", "aandeel_bp": 10000, "bedrag_cent": 30000, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Sloop", "aandeel_bp": 10000, "bedrag_cent": 20000, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Isolatie", "aandeel_bp": 10000, "bedrag_cent": 20000, "btw_bp": 600 },
  { "pagina": 1, "tekst": "Dak", "aandeel_bp": 10000, "bedrag_cent": 40000 },
  { "pagina": 1, "tekst": "Afvoer", "aandeel_bp": 10000, "bedrag_cent": 10000, "btw_bp": 2100, "meegeteld": false, "waarom_niet": "zit in Dak" },
  { "pagina": 1, "tekst": "Los werk", "bedrag_cent": 12300, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "ABR", "aandeel_bp": 10000, "bedrag_cent": 87550, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Inname", "aandeel_bp": 10000, "bedrag_cent": 14525, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Verf", "aandeel_bp": 10000, "bedrag_cent": 100000, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Verf korting", "bedrag_cent": -20000, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Plamuur", "aandeel_bp": 5000, "btw_bp": 2100 },
  { "pagina": 1, "tekst": "Gevel", "aandeel_bp": 10000, "bedrag_cent": 40000, "btw_bp": 0 } ] } }
"@
$fa103 = "{ `"vingerafdruk`": `"$f103f`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Werf`", `"prijs_cent`": 100000, `"btw_bp`": 2100 } ] }"
$s1 = Save-Lezing $o103 @('-TeltNietOp'); $s2 = Save-Lezing $v103 @('-TeltNietOp'); $s3 = Save-Lezing $fa103 @('-TeltNietOp')
$w103 = Get-Waarden $code103
$posts103 = @{}
foreach ($p in @($w103.documenten | Where-Object { $_.vingerafdruk -eq $f103o } | ForEach-Object { @($_.posten) })) { $posts103[[string]$p.tekst] = $p.id }
$rk103 = 0
foreach ($l in @($w103.documenten | Where-Object { $_.vordering } | ForEach-Object { @($_.vordering.regels) })) {
    $pn103 = if ([string]$l.tekst -eq 'Verf korting') { 'Verf' } else { [string]$l.tekst }
    if ($posts103.ContainsKey($pn103)) { $rk103 += (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$l.id, '-Post', [string]$posts103[$pn103], '-Door', 'Claude')).code }
}
foreach ($p in @($w103.documenten | Where-Object { $_.vingerafdruk -eq $f103f } | ForEach-Object { @($_.posten) })) {
    $rk103 += (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string]$p.id, '-Post', [string]$posts103['Werf'], '-Door', 'Claude')).code
}
$r103 = Invoke-Excel $code103
Test-That 'setup TASK-103: the Offerte, the Vordering, the Factuur and the links are stored' (($s1.code + $s2.code + $s3.code + $rk103 + $r103.code) -eq 0) "$(Show $s1) $(Show $s2) $(Show $s3) $rk103 $(Show $r103)"
$b103 = @(Get-Regel $code103 'Btw-tarief wijkt af van de Post'); $bj103 = $b103 | ConvertTo-Json -Compress
Test-That 'TASK-110.15 AC1 a differing rate gives one Vermoeden of the lines Werf, ABR and Inname with both rates, the amount 303,11 more (rounded once) and the question Is 21% hier juist?' (
    @($b103 | Where-Object { $_.zekerheid -eq 'vermoeden' -and $_.vraag -match 'Is 21% hier juist\?$' -and $_.bedrag_cent -eq 30311 -and $_.waarom -match 'offerte 6% btw, Vordering 1 21% btw: 303,11 meer' -and $_.waarom -match 'Werf' -and $_.waarom -match 'ABR' -and $_.waarom -match 'Inname' }).Count -eq 1) $bj103
Test-That 'TASK-103 AC1 the same difference on a Factuur line is a Vermoeden of its own on the Factuur with the question: 150,00 more' (
    @($b103 | Where-Object { $_.zekerheid -eq 'vermoeden' -and $_.vraag -match 'Is 21% hier juist\?$' -and $_.bedrag_cent -eq 15000 -and $_.waarom -match 'Factuur 25700031' -and $_.waarom -match '150,00 meer' }).Count -eq 1) $bj103
Test-That 'TASK-103 AC1 a line charged at a lower rate than its Post: Vermoeden with the question Is 6% hier juist?, amount 30,00 and the text says less' (
    @($b103 | Where-Object { $_.wat_er_staat -match '6% btw \(Post 21%\)' -and $_.zekerheid -eq 'vermoeden' -and $_.vraag -match 'Is 6% hier juist\?$' -and $_.bedrag_cent -eq 3000 -and $_.waarom -match '30,00 minder' }).Count -eq 1) $bj103
Test-That 'TASK-103 AC1 a rate the Offerte ties to a condition gives a Vermoeden with a question, amount 45,00' (
    @($b103 | Where-Object { $_.wat_er_staat -match 'onder voorwaarde' -and $_.zekerheid -eq 'vermoeden' -and $_.bedrag_cent -eq 4500 -and $_.vraag }).Count -eq 1) $bj103
Test-That 'TASK-103 AC1 same rate, a Post with no rate, a line with no rate, a line not counted, a line with no Post: nothing' (
    @($b103 | Where-Object { $_.waarom -match 'Container|Sloop|Dak|Afvoer|Los werk' }).Count -eq 0 -and $b103.Count -eq 6) $bj103
$r103b = Invoke-Excel $code103
Test-That 'TASK-103 AC1 run again stores no second Fout' ($r103b.code -eq 0 -and @(Get-Regel $code103 'Btw-tarief wijkt af van de Post').Count -eq 6) (Show $r103b)

# TASK-103 fix round 1 (reviewer)
# Signed sum and amount from the share: Verf 1.000,00 and Verf korting -200,00 (both 21%, Post 12%) and Plamuur at 50% of 600,00 = 300,00 (no
# amount stated): (1.000,00 - 200,00 + 300,00) x 9% = 99,00 more, one Vermoeden. Gevel at 0% against a Post at 6% (btw verlegd?): Vermoeden, 24,00.
Test-That 'TASK-103 fix 3 and 7 the money of the lines is their signed sum (a Korting line counts negative) and a line with only a share counts that share of its Post: 99,00 more' (
    @($b103 | Where-Object { $_.zekerheid -eq 'vermoeden' -and $_.vraag -match 'Is 21% hier juist\?$' -and $_.bedrag_cent -eq 9900 -and $_.wat_er_staat -match '21% btw \(Post 12%\)' -and $_.waarom -match '99,00 meer' }).Count -eq 1) $bj103
Test-That 'TASK-103 fix 4 a line at 0% against a Post rate is a Vermoeden with a question (btw verlegd?), never Zeker: 24,00' (
    @($b103 | Where-Object { $_.zekerheid -eq 'vermoeden' -and $_.bedrag_cent -eq 2400 -and $_.wat_er_staat -match '0% btw' -and $_.vraag -match 'verlegd' }).Count -eq 1 -and @($b103 | Where-Object { $_.zekerheid -eq 'zeker' -and $_.wat_er_staat -match '0% btw \(Post 6%' }).Count -eq 0) $bj103
Test-That 'TASK-110.15 AC1 the excel answer counts all 6 btw rows as Vermoeden and stores no Zeker row' (
    $r103.out -match 'Regelcontrole: 6 Vermoeden bewaard \(6 nieuw' -and $r103.out -notmatch 'Zeker bewaard' -and @($b103 | Where-Object { $_.zekerheid -eq 'zeker' }).Count -eq 0) (Show $r103)
# Fix 1: the Document is read again with the Isolatie line at the rate of its Post (21%): the row closes by script.
$v103b = $v103.Replace('"tekst": "Isolatie", "aandeel_bp": 10000, "bedrag_cent": 20000, "btw_bp": 600', '"tekst": "Isolatie", "aandeel_bp": 10000, "bedrag_cent": 20000, "btw_bp": 2100')
$s4 = Save-Lezing $v103b @('-TeltNietOp')
$r103c = Invoke-Excel $code103
$b103c = @(Get-Regel $code103 'Btw-tarief wijkt af van de Post'); $bj103c = $b103c | ConvertTo-Json -Compress
Test-That 'TASK-103 fix 1 a row whose line is read again at the rate of its Post is closed by the script (no answer of the user), the other rows stay open' (
    ($s4.code + $r103c.code) -eq 0 -and @($b103c | Where-Object { $_.wat_er_staat -match '6% btw \(Post 21%\)' -and $_.afhandeling -match '^gesloten door het script' }).Count -eq 1 -and @($b103c | Where-Object { -not $_.afhandeling }).Count -eq 5) $bj103c
# Fix 2: an open Fout of the Expert on the Factuur (same page and amount, names the line) is the same money: the row of the script closes behind it.
$rfe = Invoke-Werkmap 'fout' @('-Vingerafdruk', $f103f, '-Pagina', '1', '-WatErStaat', 'Werf: btw 21% in plaats van 6%', '-Bedrag', '15000', '-Waarom', 'Offerte 6%, factuur 21%', '-Zekerheid', 'vermoeden', '-Tekst', 'Is 21% btw juist?')
$r103d = Invoke-Excel $code103
$b103d = @(Get-Regel $code103 'Btw-tarief wijkt af van de Post'); $bj103d = $b103d | ConvertTo-Json -Compress
Test-That 'TASK-103 fix 2 an open Fout of the Expert on the same page and amount covers the row of the script: it closes behind that Fout, the money shows once' (
    ($rfe.code + $r103d.code) -eq 0 -and @($b103d | Where-Object { $_.waarom -match 'Factuur 25700031' -and $_.afhandeling -match '^gesloten door het script: dezelfde bevinding als Fout \d+ van de Expert' }).Count -eq 1) "$bj103d $(Show $rfe)"
# ---- TASK-110.15 fix round 1
# 1) The reason by direction: a higher rate than the Offerte is never "het verlaagde tarief voor een renovatie"; a lower one is.
Test-That 'TASK-110.15 fix 1 the question of a rate higher than the Offerte (21% against 6%) does not offer the lowered renovation rate as the reason' (
    @($b103 | Where-Object { $_.wat_er_staat -match '^Btw-tarief wijkt af van de Post: 21% btw \(Post 6%\)$' -and $_.vraag -match 'Is 21% hier juist\?$' -and $_.vraag -notmatch 'verlaagde' }).Count -ge 1 -and @($b103 | Where-Object { $_.wat_er_staat -match '^Btw-tarief wijkt af van de Post: 21% btw \(Post 6%\)$' -and $_.vraag -match 'verlaagde' }).Count -eq 0) $bj103
Test-That 'TASK-110.15 fix 1 the question of a rate lower than the Offerte (6% against 21%) names the lowered renovation rate as a possible reason' (
    @($b103 | Where-Object { $_.wat_er_staat -match '6% btw \(Post 21%\)' -and $_.vraag -match 'verlaagde tarief voor een renovatie' -and $_.vraag -match 'Is 6% hier juist\?$' }).Count -eq 1) $bj103
# 2) An old Zeker row of the script (no answer, no proof of bevestig -Waarom: no "(bron: ") becomes the Vermoeden with the question on the next excel, one row, also with an amount read again.
$f110o = 'a7b0' * 16; $f110v = 'a8b0' * 16; $code110 = 'TS11015-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Oude Zeker btw', '-Code', $code110))
[void](Invoke-Werkmap 'document' @('-Project', $code110, '-Vingerafdruk', $f110o, '-Kopie', 'Offertes\offerte-oud.pdf', '-Datum', '2026-01-10'))
[void](Invoke-Werkmap 'document' @('-Project', $code110, '-Vingerafdruk', $f110v, '-Kopie', 'Vorderingen\vordering-oud.pdf', '-Datum', '2026-03-01'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f110o`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Werf`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f110v`", `"vordering`": { `"project`": `"$code110`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Werf`", `"aandeel_bp`": 10000, `"bedrag_cent`": 100000, `"btw_bp`": 2100 } ] } }" @('-TeltNietOp'))
$w110 = Get-Waarden $code110
$p110 = @($w110.documenten | Where-Object { $_.vingerafdruk -eq $f110o } | ForEach-Object { @($_.posten) })[0].id
$rk110 = 0
foreach ($l in @($w110.documenten | Where-Object { $_.vordering } | ForEach-Object { @($_.vordering.regels) })) { $rk110 += (Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', [string]$l.id, '-Post', [string]$p110, '-Door', 'Claude')).code }
# The old row: Zeker, the text and page of today, another amount (as when the line was read again), no proof.
[void](Invoke-Bulk "INSERT INTO fouten (document_id, pagina, wat_er_staat, bedrag_cent, waarom, zekerheid) SELECT id, 1, 'Btw-tarief wijkt af van de Post: 21% btw (Post 6%)', 1000, 'offerte 6% btw, Vordering 1 21% btw: 10,00 meer btw op een oud bedrag', 'zeker' FROM documenten WHERE vingerafdruk = '$f110v';")
$old110 = @{ code = 0; out = '' }
$before110 = @(Get-Regel $code110 'Btw-tarief wijkt af van de Post')
Test-That 'setup TASK-110.15 fix 2: an old Zeker btw row is stored' (($rk110 + $old110.code) -eq 0 -and $before110.Count -eq 1 -and $before110[0].zekerheid -eq 'zeker') "$rk110 $(Show $old110) $($before110 | ConvertTo-Json -Compress)"
$r110 = Invoke-Excel $code110
$after110 = @(Get-Regel $code110 'Btw-tarief wijkt af van de Post'); $aj110 = $after110 | ConvertTo-Json -Compress
Test-That 'TASK-110.15 fix 2 the old Zeker btw row is one Vermoeden with the question and the amount read now (150,00 more = 15000 cent) after the next excel, no second row, no Zeker left' (
    $r110.code -eq 0 -and $after110.Count -eq 1 -and $after110[0].zekerheid -eq 'vermoeden' -and $after110[0].vraag -match 'Is 21% hier juist\?$' -and $after110[0].bedrag_cent -eq 15000 -and -not $after110[0].afhandeling) "$aj110 $(Show $r110)"
# ---- TASK-90 (EXP-05, EXP-18): the 25700088 shape. A Factuur of three lines, all linked to their Offerte Post at 6%; only Werfgebonden kosten
# is printed at 21%. The sums fit, so no sum check can see it: Get-BtwAfwijkingen (TASK-103) must give one Vermoeden on that Factuur and page,
# 1.000,00 x 15% = 150,00 more, and none for the two lines at 6%. (Covered since TASK-103/110.15; the replay of t67-r3 is not needed, no paid run.)
$f90o = 'a9b0' * 16; $f90f = 'aab0' * 16; $code90 = 'TS90-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Btw factuur 25700088', '-Code', $code90))
[void](Invoke-Werkmap 'document' @('-Project', $code90, '-Vingerafdruk', $f90o, '-Kopie', 'Offertes\offerte-werf.pdf', '-Datum', '2026-01-10'))
[void](Invoke-Werkmap 'document' @('-Project', $code90, '-Vingerafdruk', $f90f, '-Kopie', 'Facturen\2026-03-05 - Factuur 25700088 - Vordering 1.pdf', '-Datum', '2026-03-05'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f90o`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Werfgebonden kosten`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Ruwbouw`", `"prijs_cent`": 500000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Afwerking`", `"prijs_cent`": 300000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f90f`", `"posten`": [ { `"pagina`": 2, `"tekst`": `"Werfgebonden kosten`", `"prijs_cent`": 100000, `"btw_bp`": 2100 }, { `"pagina`": 2, `"tekst`": `"Ruwbouw`", `"prijs_cent`": 500000, `"btw_bp`": 600 }, { `"pagina`": 2, `"tekst`": `"Afwerking`", `"prijs_cent`": 300000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$w90 = Get-Waarden $code90
$posts90 = @{}
foreach ($p in @($w90.documenten | Where-Object { $_.vingerafdruk -eq $f90o } | ForEach-Object { @($_.posten) })) { $posts90[[string]$p.tekst] = $p.id }
$rk90 = 0
foreach ($p in @($w90.documenten | Where-Object { $_.vingerafdruk -eq $f90f } | ForEach-Object { @($_.posten) })) {
    $rk90 += (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string]$p.id, '-Post', [string]$posts90[[string]$p.tekst], '-Door', 'Claude')).code
}
$r90 = Invoke-Excel $code90
$b90 = @(Get-Regel $code90 'Btw-tarief wijkt af van de Post'); $bj90 = $b90 | ConvertTo-Json -Compress
Test-That 'TASK-90 AC1+AC2 a Factuur line (Werfgebonden kosten, 21%) linked to its Offerte Post at 6%: one Vermoeden on that Factuur and page with the btw difference 150,00 and the question; the two lines at 6% raise nothing' (
    ($rk90 + $r90.code) -eq 0 -and $b90.Count -eq 1 -and $b90[0].zekerheid -eq 'vermoeden' -and $b90[0].bedrag_cent -eq 15000 -and $b90[0].pagina -eq 2 -and $b90[0].vraag -match 'Is 21% hier juist\?$' -and $b90[0].waarom -match 'Factuur 25700088' -and $b90[0].waarom -match 'Werfgebonden kosten' -and $b90[0].waarom -notmatch 'Ruwbouw|Afwerking') "$bj90 $rk90 $(Show $r90)"
# ---- TASK-105 (EXP-21, EXP-05, EXP-10): quantity x unit price of each Post against its amount
# Margin (EXP-21) = quantity x 0,5 ct + 1 ct, plus unit price x half of the last printed digit when the quantity is printed with decimals ("10,00": 0,005); a whole number ("3") adds nothing.
# Offerte Posten (all counted): Poort 1,00 x 1.990,00 printed 1.895,00 (95,00 less, margin 9,96 + 0,5: Vermoeden); Tegel 3,33 x 12,34 = 41,09 printed 41,10
# (nothing); Lat 10,00 x 10,00 printed 100,12 (12 ct > margin 5 + 1 + 5 = 11 ct: Vermoeden 0,12); Plank 10,00 x 10,00 printed 100,11 (11 ct = margin: nothing);
# Tegels Kasba 13,48 x 66,07 vs 890,29 (0,33 < margin 0,41), 1,00 x 1.395,70 vs 1.395,75 and 1,00 x 8.898,90 vs 8.898,96: nothing; 3 st x 10,00 printed 30,03 (3 ct > 2,5 ct: Vermoeden) and 30,02 (nothing); Een stuk 1 st x 1.990,00 printed 1.895,00 (Vermoeden); Nul 0 x 50,00 printed 20,00 (quantity 0: nothing); Zonder eenheidsprijs (nothing); Korting-Post with korting_bp (nothing);

# Minwerk -500,00 with 1 x 500,00 (signs aside: nothing); Gesplitst 2.000 x 1,50 = 3.000,00 printed 3.000,00 (thousands point: nothing).
$f105 = 'a5b0' * 16; $code105 = 'TS105-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Aantal maal prijs', '-Code', $code105))
[void](Invoke-Werkmap 'document' @('-Project', $code105, '-Vingerafdruk', $f105, '-Kopie', 'Offertes\offerte-aantal.pdf', '-Datum', '2026-01-10'))
$o105 = @"
{ "vingerafdruk": "$f105", "posten": [
  { "pagina": 2, "nummer": "1", "tekst": "Poort", "hoeveelheid": "1,00 st", "eenheidsprijs_cent": 199000, "prijs_cent": 189500, "btw_bp": 600 },
  { "pagina": 2, "nummer": "2", "tekst": "Tegel", "hoeveelheid": "3,33 m2", "eenheidsprijs_cent": 1234, "prijs_cent": 4110, "btw_bp": 600 },
  { "pagina": 2, "nummer": "3", "tekst": "Lat", "hoeveelheid": "10,00 m", "eenheidsprijs_cent": 1000, "prijs_cent": 10012, "btw_bp": 600 },
  { "pagina": 2, "nummer": "4", "tekst": "Plank", "hoeveelheid": "10,00 m", "eenheidsprijs_cent": 1000, "prijs_cent": 10011, "btw_bp": 600 },
  { "pagina": 2, "nummer": "5", "tekst": "Nul", "hoeveelheid": "0 st", "eenheidsprijs_cent": 5000, "prijs_cent": 2000, "btw_bp": 600 },
  { "pagina": 2, "nummer": "6", "tekst": "Zonder eenheidsprijs", "hoeveelheid": "4 st", "prijs_cent": 2000, "btw_bp": 600 },
  { "pagina": 2, "nummer": "7", "tekst": "Korting-Post", "hoeveelheid": "10 m2", "eenheidsprijs_cent": 5000, "prijs_cent": 45000, "korting_bp": 1000, "btw_bp": 600 },
  { "pagina": 2, "nummer": "8", "tekst": "Minwerk muur", "hoeveelheid": "1 st", "eenheidsprijs_cent": 50000, "prijs_cent": -50000, "soort": "minwerk", "btw_bp": 600 },
  { "pagina": 2, "nummer": "9", "tekst": "Gesplitst", "hoeveelheid": "2.000 m", "eenheidsprijs_cent": 150, "prijs_cent": 300000, "btw_bp": 600 },
  { "pagina": 2, "nummer": "10", "tekst": "Tegels Kasba", "hoeveelheid": "13,48 m2", "eenheidsprijs_cent": 6607, "prijs_cent": 89029, "btw_bp": 600 },
  { "pagina": 2, "nummer": "11", "tekst": "Werfkosten", "hoeveelheid": "1,00", "eenheidsprijs_cent": 139570, "prijs_cent": 139575, "btw_bp": 600 },
  { "pagina": 2, "nummer": "12", "tekst": "Afbraakwerken", "hoeveelheid": "1,00", "eenheidsprijs_cent": 889890, "prijs_cent": 889896, "btw_bp": 600 },
  { "pagina": 2, "nummer": "13", "tekst": "Boven stap", "hoeveelheid": "3 st", "eenheidsprijs_cent": 1000, "prijs_cent": 3003, "btw_bp": 600 },
  { "pagina": 2, "nummer": "14", "tekst": "Op stap", "hoeveelheid": "3 st", "eenheidsprijs_cent": 1000, "prijs_cent": 3002, "btw_bp": 600 },
  { "pagina": 3, "nummer": "15", "tekst": "Een stuk", "hoeveelheid": "1 st", "eenheidsprijs_cent": 199000, "prijs_cent": 189500, "btw_bp": 600 } ] }
"@
$s105 = Save-Lezing $o105 @('-TeltNietOp')
$r105 = Invoke-Excel $code105
$b105 = @(Get-Regel $code105 'Hoeveelheid maal eenheidsprijs wijkt af'); $bj105 = $b105 | ConvertTo-Json -Compress
Test-That 'setup TASK-105: the Offerte is stored and the excel step runs' (($s105.code + $r105.code) -eq 0) "$(Show $s105) $(Show $r105)"
Test-That 'TASK-105 AC1 a difference above the margin gives one Vermoeden with both amounts and a question: Poort 1,00 x 1.990,00 = 1.990,00, printed 1.895,00, amount 95,00' (
    @($b105 | Where-Object { $_.zekerheid -eq 'vermoeden' -and $_.bedrag_cent -eq 9500 -and $_.pagina -eq 2 -and $_.waarom -match '1990,00' -and $_.waarom -match '1895,00' -and $_.vraag -match '1,00 st x 1990,00 = 1990,00' -and $_.vraag -match '1895,00' -and $_.vraag -match '\?' }).Count -eq 1) $bj105
Test-That 'TASK-105 AC1 above the margin: Lat 12 ct on 10,00 x 10,00 (margin 11 ct), Boven stap 3 ct on 3 x 10,00 (a whole number gets no quantity part: margin 2,5 ct), Een stuk 1 st x 1990,00 printed 1895,00' (
    @($b105 | Where-Object { $_.bedrag_cent -eq 12 -and $_.waarom -match 'Lat' }).Count -eq 1 -and @($b105 | Where-Object { $_.bedrag_cent -eq 3 -and $_.waarom -match 'Boven stap' }).Count -eq 1 -and @($b105 | Where-Object { $_.bedrag_cent -eq 9500 -and $_.pagina -eq 3 -and $_.waarom -match 'Een stuk' }).Count -eq 1) $bj105
Test-That 'TASK-105 AC1 within the margin (Tegel 1 ct, Plank 11 ct, Op stap 2 ct, Tegels Kasba 0,33, 1,00 x 1395,70 vs 1395,75, 1,00 x 8898,90 vs 8898,96), quantity 0, no unit price, a Post with a korting, minwerk with the sign aside, a thousands point: nothing; never a Zeker' (
    $b105.Count -eq 4 -and @($b105 | Where-Object { $_.zekerheid -eq 'zeker' }).Count -eq 0) $bj105
Test-That 'TASK-105 AC1 the excel answer counts the rows' ($r105.out -match 'Regelcontrole: 4 Vermoeden bewaard \(4 nieuw') (Show $r105)
$r105b = Invoke-Excel $code105
Test-That 'TASK-105 AC1 run again stores no second row' ($r105b.code -eq 0 -and @(Get-Regel $code105 'Hoeveelheid maal eenheidsprijs wijkt af').Count -eq 4) (Show $r105b)
# A Fout of the Expert on the same page and amount that names the Post covers the row of the script: it closes behind that Fout (money shows once).
$rfe105 = Invoke-Werkmap 'fout' @('-Vingerafdruk', $f105, '-Pagina', '2', '-WatErStaat', 'Poort: aantal maal prijs klopt niet', '-Bedrag', '9500', '-Waarom', 'Poort 1 x 1.990,00, gedrukt 1.895,00', '-Zekerheid', 'vermoeden', '-Tekst', 'Was korting afgesproken?')
$r105c = Invoke-Excel $code105
$b105c = @(Get-Regel $code105 'Hoeveelheid maal eenheidsprijs wijkt af'); $bj105c = $b105c | ConvertTo-Json -Compress
Test-That 'TASK-105 fix an open Fout of the Expert on the same page and amount covers the row of the script: it closes behind that Fout' (
    ($rfe105.code + $r105c.code) -eq 0 -and @($b105c | Where-Object { $_.bedrag_cent -eq 9500 -and $_.afhandeling -match '^gesloten door het script: dezelfde bevinding als Fout \d+ van de Expert' }).Count -eq 1) "$bj105c $(Show $rfe105)"
# Read again with the Lat printed right (100,10): its open row (no Expert Fout) closes by the script itself; the Boven stap row stays open.
$s105b = Save-Lezing ($o105.Replace('"prijs_cent": 10012', '"prijs_cent": 10010')) @('-TeltNietOp')
$r105d = Invoke-Excel $code105
$b105d = @(Get-Regel $code105 'Hoeveelheid maal eenheidsprijs wijkt af'); $bj105d = $b105d | ConvertTo-Json -Compress
Test-That 'TASK-105 fix a row whose Post is read again with the right amount is closed by the script itself (its own text), the Boven stap row stays open' (
    ($s105b.code + $r105d.code) -eq 0 -and @($b105d | Where-Object { $_.bedrag_cent -eq 12 -and $_.afhandeling -match '^gesloten door het script: de regel klopt inmiddels' }).Count -eq 1 -and @($b105d | Where-Object { $_.bedrag_cent -eq 3 -and -not $_.afhandeling }).Count -eq 1) $bj105d
# Fix: a Factuur Post is checked too (a Factuur is a Document that is no Vordering).
$f105f = 'a6b0' * 16
[void](Invoke-Werkmap 'document' @('-Project', $code105, '-Vingerafdruk', $f105f, '-Kopie', 'Facturen\2026-03-05 - Factuur 25700099 - Vordering 1.pdf', '-Datum', '2026-03-05'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f105f`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Factuurpost`", `"hoeveelheid`": `"2 st`", `"eenheidsprijs_cent`": 5000, `"prijs_cent`": 9000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$r105e = Invoke-Excel $code105
Test-That 'TASK-105 fix a Factuur Post is checked too: 2 st x 50,00 printed 90,00 gives a Vermoeden of 10,00 on the Factuur' (
    $r105e.code -eq 0 -and @(Get-Regel $code105 'Hoeveelheid maal eenheidsprijs wijkt af' | Where-Object { $_.bedrag_cent -eq 1000 -and $_.kopie -match 'Factuur 25700099' }).Count -eq 1) (Show $r105e)
# ---- TASK-110.20 (EXP-10, EXP-18, EXP-21; S22, S34): an option-word line, a breakdown line and a korting Post that the script cannot work out are questions
# with their amount, never a silent skip. Offerte (page 2): Optie plinten 320,00 and Optie keuken 15.515,02 (not counted, "optie", no Vordering); Optie dakraam
# 500,00 (not counted, "optie") that Vordering 1 charges by name -> stays a Vermoeden as today; Kort fout 10,00 x 50,00 printed 400,00 with 10% korting
# (before the korting 500,00 or after 450,00: 50,00 apart: Vermoeden 50,00); Kort bruto 500,00 and Kort netto 450,00 (nothing); Kort forfait (quantity with
# no number, 80,00, korting 5%) and Kort volledig (korting 100%, 200,00): a question each, never a skip.
$f1120 = 'c1d0' * 16; $fv1120 = 'c2d0' * 16; $code1120 = 'TS11020-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Opties en kortingen', '-Code', $code1120))
[void](Invoke-Werkmap 'document' @('-Project', $code1120, '-Vingerafdruk', $f1120, '-Kopie', 'Offertes\offerte-opties.pdf', '-Datum', '2026-01-10'))
[void](Invoke-Werkmap 'document' @('-Project', $code1120, '-Vingerafdruk', $fv1120, '-Kopie', 'Vorderingen\vordering-o1.pdf', '-Datum', '2026-03-01'))
$o1120 = @"
{ "vingerafdruk": "$f1120", "posten": [
  { "pagina": 2, "nummer": "1", "tekst": "Hoofdwerk", "prijs_cent": 100000, "btw_bp": 600 },
  { "pagina": 2, "nummer": "2", "tekst": "Optie plinten", "prijs_cent": 32000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optie" },
  { "pagina": 2, "nummer": "3", "tekst": "Optie keuken", "prijs_cent": 1551502, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optie" },
  { "pagina": 2, "nummer": "4", "tekst": "Optie dakraam", "prijs_cent": 50000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optie" },
  { "pagina": 3, "nummer": "5", "tekst": "Kort fout", "hoeveelheid": "10 m2", "eenheidsprijs_cent": 5000, "prijs_cent": 40000, "korting_bp": 1000, "btw_bp": 600 },
  { "pagina": 3, "nummer": "6", "tekst": "Kort bruto", "hoeveelheid": "10 m2", "eenheidsprijs_cent": 5000, "prijs_cent": 50000, "korting_bp": 1000, "btw_bp": 600 },
  { "pagina": 3, "nummer": "7", "tekst": "Kort netto", "hoeveelheid": "10 m2", "eenheidsprijs_cent": 5000, "prijs_cent": 45000, "korting_bp": 1000, "btw_bp": 600 },
  { "pagina": 3, "nummer": "8", "tekst": "Kort forfait", "hoeveelheid": "forfait", "eenheidsprijs_cent": 8000, "prijs_cent": 8000, "korting_bp": 500, "btw_bp": 600 },
  { "pagina": 2, "nummer": "10", "tekst": "Kraanwerk", "prijs_cent": 45000, "btw_bp": 600 },
  { "pagina": 2, "nummer": "11", "tekst": "Dienst A", "prijs_cent": 15000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "uitsplitsing" },
  { "pagina": 2, "nummer": "12", "tekst": "Dienst B", "prijs_cent": 30000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "uitsplitsing" },
  { "pagina": 2, "nummer": "13", "tekst": "Pomp", "prijs_cent": 20000, "btw_bp": 600 },
  { "pagina": 2, "nummer": "14", "tekst": "Pomp een", "prijs_cent": 12000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "uitsplitsing" },
  { "pagina": 2, "nummer": "15", "tekst": "Pomp twee", "prijs_cent": 8000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "uitsplitsing" },
  { "pagina": 3, "nummer": "9", "tekst": "Kort volledig", "hoeveelheid": "2 st", "eenheidsprijs_cent": 10000, "prijs_cent": 20000, "korting_bp": 10000, "btw_bp": 600 } ] }
"@
$s1120 = Save-Lezing $o1120 @('-TeltNietOp')
$v1120 = Save-Lezing "{ `"vingerafdruk`": `"$fv1120`", `"vordering`": { `"project`": `"$code1120`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Optie dakraam`", `"aandeel_bp`": 10000, `"bedrag_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Pomp twee`", `"aandeel_bp`": 10000, `"bedrag_cent`": 8000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
$r1120 = Invoke-Excel $code1120
$q1120 = @(Get-Fouten $code1120); $qj1120 = $q1120 | ConvertTo-Json -Compress
Test-That 'setup TASK-110.20: the Offerte and the Vordering are stored and the excel step runs' (($s1120.code + $v1120.code + $r1120.code) -eq 0) "$(Show $s1120) $(Show $v1120) $(Show $r1120)"
$opt1120 = @($q1120 | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*' -and $_.wat_er_staat -match 'Optie plinten|Optie keuken' })
Test-That 'TASK-110.20 AC1 (EXP-10, EXP-18) a priced not-counted Post with an option word is a question (vraag) on its Offerte and page with its amount 320,00 and 15.515,02, never a skip' (
    $opt1120.Count -eq 2 -and @($opt1120 | Where-Object { $_.zekerheid -eq 'vraag' -and $_.pagina -eq 2 -and -not $_.afhandeling }).Count -eq 2 -and (@($opt1120 | ForEach-Object { [long]$_.bedrag_cent } | Sort-Object) -join ',') -eq '32000,1551502' -and
    @($opt1120 | Where-Object { $_.vraag -match 'optie' -and $_.vraag -match 'vergeten' -and $_.vraag -match '320,00|15515,02' }).Count -eq 2) $qj1120
$bil1120 = @($q1120 | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*' -and $_.wat_er_staat -match 'Optie dakraam' })
Test-That 'TASK-110.20 AC1 (EXP-10, EXP-18) an option Post that a Vordering bills behaves as today: a Vermoeden (not a question) that names the Vordering' (
    $bil1120.Count -eq 1 -and $bil1120[0].zekerheid -eq 'vermoeden' -and $bil1120[0].bedrag_cent -eq 50000 -and $bil1120[0].vraag -match 'Vordering 1') $qj1120
$kf1120 = @(Get-Regel $code1120 'Hoeveelheid maal eenheidsprijs wijkt af')
$kfError = @($kf1120 | Where-Object { $_.wat_er_staat -match 'Kort fout' })
Test-That 'TASK-110.20 AC3 (EXP-21) a korting Post whose quantity x price is off beyond the margin, before and after the korting, is a Vermoeden with the difference (50,00) and both readings' (
    $kfError.Count -eq 1 -and $kfError[0].zekerheid -eq 'vermoeden' -and $kfError[0].bedrag_cent -eq 5000 -and $kfError[0].pagina -eq 3 -and $kfError[0].vraag -match 'korting' -and $kfError[0].vraag -match '500,00' -and $kfError[0].vraag -match '400,00') ($kf1120 | ConvertTo-Json -Compress)
Test-That 'TASK-110.20 AC3 (EXP-21) a korting Post that fits before the korting (500,00) or after it (450,00) raises nothing' (@($kf1120 | Where-Object { $_.wat_er_staat -match 'Kort bruto|Kort netto' }).Count -eq 0) ($kf1120 | ConvertTo-Json -Compress)
$kq1120 = @($kf1120 | Where-Object { $_.wat_er_staat -match 'Kort forfait|Kort volledig' })
Test-That 'TASK-110.20 AC4 (EXP-21) a korting Post that cannot be worked out (a quantity with no number; a korting of 100%) is a question (vraag) with the Post amount (80,00; 200,00), never a skip' (
    $kq1120.Count -eq 2 -and @($kq1120 | Where-Object { $_.zekerheid -eq 'vraag' }).Count -eq 2 -and (@($kq1120 | ForEach-Object { [long]$_.bedrag_cent } | Sort-Object) -join ',') -eq '8000,20000' -and @($kq1120 | Where-Object { $_.vraag -match 'korting' }).Count -eq 2) ($kf1120 | ConvertTo-Json -Compress)
$grp1120 = @($q1120 | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*' -and $_.wat_er_staat -match 'Dienst A' })
Test-That 'TASK-110.20 fix 3 (EXP-10, EXP-18) a breakdown is ONE question for its head Post Kraanwerk, amount its price 450,00 (not 150,00 and 300,00 apart: one sum, one answer)' (
    $grp1120.Count -eq 1 -and $grp1120[0].zekerheid -eq 'vraag' -and $grp1120[0].bedrag_cent -eq 45000 -and $grp1120[0].wat_er_staat -match 'Dienst B' -and @($q1120 | Where-Object { $_.wat_er_staat -match 'Dienst B' }).Count -eq 1) $qj1120
$pomp1120 = @($q1120 | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*' -and $_.wat_er_staat -match 'Pomp' })
$pompBill = @($pomp1120 | Where-Object { $_.wat_er_staat -match 'Pomp twee' -and $_.zekerheid -eq 'vermoeden' })
$pompGrp = @($pomp1120 | Where-Object { $_.zekerheid -eq 'vraag' })
Test-That 'TASK-110.20 fix 4 (EXP-10, EXP-18) a breakdown line that a Vordering bills (Pomp twee 80,00) is a Vermoeden naming the Vordering, as a billed option; the group question holds the other line only (Pomp een, 120,00)' (
    $pompBill.Count -eq 1 -and $pompBill[0].bedrag_cent -eq 8000 -and $pompBill[0].vraag -match 'Vordering 1' -and $pompGrp.Count -eq 1 -and $pompGrp[0].bedrag_cent -eq 12000 -and $pompGrp[0].wat_er_staat -match 'Pomp een' -and $pompGrp[0].wat_er_staat -notmatch 'Pomp twee') ($pomp1120 | ConvertTo-Json -Compress)
$rv1120 = Invoke-Werkmap 'vragen-schrijven' @('-Project', $code1120)
$pg1120 = ([regex]::Match($rv1120.out, "'([^']+vragen\.html)'")).Groups[1].Value
$html1120 = if ($pg1120 -and [IO.File]::Exists($pg1120)) { [IO.File]::ReadAllText($pg1120, [Text.Encoding]::UTF8) } else { '' }
$ix1120 = @($opt1120 + $kq1120 + $grp1120 | Sort-Object { [long]$_.bedrag_cent } -Descending | ForEach-Object { $html1120.IndexOf("data-key=`"F$($_.id)`"") })
Test-That 'TASK-110.20 AC5 (EXP-23) the questions show on vragen.html, one card each, ranked by amount (the biggest first: 15.515,02 before 450,00 before 200,00 before 80,00)' (
    $rv1120.code -eq 0 -and $html1120.Length -gt 1000 -and @($ix1120 | Where-Object { $_ -lt 0 }).Count -eq 0 -and $ix1120.Count -eq 5 -and (($ix1120 | Sort-Object) -join ',') -eq ($ix1120 -join ',')) "$(Show $rv1120) idx=$($ix1120 -join ',')"
# Fix 1: the question has its own text. The user answers nee (a real option); a Vordering that bills it later is a NEW open Vermoeden, never folded into the closed row.
$qp1120 = @($opt1120 | Where-Object { $_.wat_er_staat -match 'Optie plinten' })[0]
$rn1120 = Invoke-Werkmap 'beantwoord' @('-Fout', [string]$qp1120.id, '-Antwoord', 'nee')
$fv1120b = 'c3d0' * 16
[void](Invoke-Werkmap 'document' @('-Project', $code1120, '-Vingerafdruk', $fv1120b, '-Kopie', 'Vorderingen\vordering-o2.pdf', '-Datum', '2026-04-01'))
$v1120b = Save-Lezing "{ `"vingerafdruk`": `"$fv1120b`", `"vordering`": { `"project`": `"$code1120`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Optie plinten`", `"aandeel_bp`": 10000, `"bedrag_cent`": 32000, `"btw_bp`": 600 } ] } }" @('-TeltNietOp')
$r1120b = Invoke-Excel $code1120
$pl1120 = @(Get-Fouten $code1120 | Where-Object { $_.wat_er_staat -like 'Post met prijs telt niet mee:*' -and $_.wat_er_staat -match 'Optie plinten' })
Test-That 'TASK-110.20 fix 1 (EXP-10, EXP-18) after the user answered nee to the option question, a Vordering that bills the Post later gives a NEW open Vermoeden; the answered question row stays closed' (
    ($rn1120.code + $v1120b.code + $r1120b.code) -eq 0 -and $pl1120.Count -eq 2 -and @($pl1120 | Where-Object { $_.zekerheid -eq 'vraag' -and $_.afhandeling -match '^Antwoord van de gebruiker: nee' }).Count -eq 1 -and
    @($pl1120 | Where-Object { $_.zekerheid -eq 'vermoeden' -and -not $_.afhandeling -and $_.bedrag_cent -eq 32000 -and $_.vraag -match 'Vordering 2' }).Count -eq 1) "$(Show $rn1120) $(Show $r1120b) $($pl1120 | ConvertTo-Json -Compress)"
# Fix 2: a ja on a korting question that cannot be worked out never makes the whole Post amount a Zeker Fout.
$kfo1120 = @($kq1120 | Where-Object { $_.wat_er_staat -match 'Kort forfait' })[0]
$kvo1120 = @($kq1120 | Where-Object { $_.wat_er_staat -match 'Kort volledig' })[0]
$rl1120 = Invoke-Werkmap 'vragen-lezen' @('-Project', $code1120, '-Tekst', "F$($kfo1120.id) ja")
$kfo1120b = @(Get-Fouten $code1120 | Where-Object { $_.id -eq $kfo1120.id })[0]
Test-That 'TASK-110.20 fix 2 (EXP-21) a ja from the page on a korting question goes to Claude (the amount is worked out from the Document): nothing stored, the question stays open with its amount' (
    $rl1120.code -eq 0 -and $rl1120.out -match "Voor Claude: F$($kfo1120.id)" -and $kfo1120b.zekerheid -eq 'vraag' -and -not $kfo1120b.antwoord -and $kfo1120b.bedrag_cent -eq 8000) "$(Show $rl1120) $($kfo1120b | ConvertTo-Json -Compress)"
$rb1120 = Invoke-Werkmap 'beantwoord' @('-Fout', [string]$kvo1120.id, '-Antwoord', 'ja')
$kvo1120b = @(Get-Fouten $code1120 | Where-Object { $_.id -eq $kvo1120.id })[0]
Test-That 'TASK-110.20 fix 2 (EXP-21) a ja through the verb on a korting question stores no amount: never a Zeker Fout of the whole Post amount (200,00)' (
    $rb1120.code -eq 0 -and $kvo1120b.zekerheid -eq 'zeker' -and $null -eq $kvo1120b.bedrag_cent) "$(Show $rb1120) $($kvo1120b | ConvertTo-Json -Compress)"
# ---- TASK-111 (EXP-10, EXP-18): a Document with a korting on a line is checked for a Post outside the printed total too, never a silent skip.
# Offerte Kort weg: Werk 1.000,00 (korting 10%: 900,00), Plaat 500,00, Kast 300,00; printed Totaal excl. 1.400,00 = 900 + 500, so Kast is left out:
# a Vermoeden of 300,00. Offerte Kort niet af: Werk 1.000,00 (korting 10%), Plaat 500,00; printed 1.500,00 = the lines with the korting NOT taken
# off: a question (vraag) with the korting amount 100,00. Offerte Kort goed: the same lines, printed 1.400,00 (korting taken off): nothing.
$fk1 = 'c4d1' * 16; $fk2 = 'c4d2' * 16; $fk3 = 'c4d3' * 16; $code111 = 'TS111-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Korting en totaal', '-Code', $code111))
$fk4 = 'c4d4' * 16; $fk5 = 'c4d5' * 16; $fk6 = 'c4d6' * 16; $fk7 = 'c4d7' * 16; $fk8 = 'c4d8' * 16
foreach ($pair in @(@($fk1, 'offerte-kort-weg'), @($fk2, 'offerte-kort-niet-af'), @($fk3, 'offerte-kort-goed'), @($fk4, 'offerte-kort-twee-totalen'), @($fk5, 'offerte-kort-korting-totaal'), @($fk6, 'offerte-kort-dubbel'), @($fk7, 'offerte-kort-slecht'), @($fk8, 'offerte-kort-beide'))) {
    [void](Invoke-Werkmap 'document' @('-Project', $code111, '-Vingerafdruk', $pair[0], '-Kopie', "Offertes\$($pair[1]).pdf", '-Datum', '2026-01-10'))
}
$s111a = Save-Lezing "{ `"vingerafdruk`": `"$fk1`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Werk`", `"prijs_cent`": 100000, `"korting_bp`": 1000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plaat`", `"prijs_cent`": 50000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"3`", `"tekst`": `"Kast`", `"prijs_cent`": 30000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. BTW`", `"gedrukt_cent`": 140000 } ] }" @('-TeltNietOp')
$s111b = Save-Lezing "{ `"vingerafdruk`": `"$fk2`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Werk`", `"prijs_cent`": 100000, `"korting_bp`": 1000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plaat`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. BTW`", `"gedrukt_cent`": 150000 } ] }" @('-TeltNietOp')
$s111c = Save-Lezing "{ `"vingerafdruk`": `"$fk3`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Werk`", `"prijs_cent`": 100000, `"korting_bp`": 1000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Plaat`", `"prijs_cent`": 50000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal excl. BTW`", `"gedrukt_cent`": 140000 } ] }" @('-TeltNietOp')
function Save-Kort($fp, $posten, $totalen) { Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $posten ], `"totalen`": [ $totalen ] }" @('-TeltNietOp') }
$kw = '{ "pagina": 1, "nummer": "1", "tekst": "Werk", "prijs_cent": 100000, "korting_bp": 1000, "btw_bp": 600 }'
$kp = '{ "pagina": 1, "nummer": "2", "tekst": "Plaat", "prijs_cent": 50000, "btw_bp": 600 }'
$kd = '{ "pagina": 1, "nummer": "3", "tekst": "Deur", "prijs_cent": 20000, "korting_bp": 500, "btw_bp": 600 }'
# the total printed before and after the korting; a printed Korting total of the korting amount; the gross total printed twice with two korting Posten;
# a korting of 100% (no reading); a left-out line that fits both readings (before and after the korting).
$s111d = Save-Kort $fk4 "$kw, $kp" '{ "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 150000 }, { "pagina": 1, "label": "Totaal excl. BTW na korting", "gedrukt_cent": 140000 }'
$s111e = Save-Kort $fk5 "$kw, $kp" '{ "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 150000 }, { "pagina": 1, "label": "Korting", "gedrukt_cent": -10000 }'
$s111f = Save-Kort $fk6 "$kw, $kd, $kp" '{ "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 170000 }, { "pagina": 2, "label": "Totaal excl. BTW", "gedrukt_cent": 170000 }'
$s111g = Save-Kort $fk7 '{ "pagina": 1, "nummer": "1", "tekst": "Werk", "prijs_cent": 100000, "korting_bp": 10000, "btw_bp": 600 }, { "pagina": 1, "nummer": "2", "tekst": "Plaat", "prijs_cent": 50000, "btw_bp": 600 }' '{ "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 150000 }'
$s111h = Save-Kort $fk8 "$kw, $kp" '{ "pagina": 1, "label": "Totaal excl. BTW", "gedrukt_cent": 50000 }'
$r111 = Invoke-Excel $code111
$w111 = @(Get-Regel $code111 'Post zit niet in het gedrukte totaal'); $wj111 = $w111 | ConvertTo-Json -Compress
$kq111 = @(Get-Regel $code111 'Korting niet van het totaal af'); $kqj111 = $kq111 | ConvertTo-Json -Compress
Test-That 'setup TASK-111: eight Offertes with a korting are stored and the excel step runs' (($s111a.code + $s111b.code + $s111c.code + $s111d.code + $s111e.code + $s111f.code + $s111g.code + $s111h.code + $r111.code) -eq 0) "$(Show $r111)"
$wa111 = @($w111 | Where-Object { $_.wat_er_staat -match 'Kast' })
Test-That 'TASK-111 AC1 a korting Document with a Post outside the printed total (Kast 300,00) gives a Vermoeden of 300,00 with the question, never a skip' (
    $wa111.Count -eq 1 -and $wa111[0].zekerheid -eq 'vermoeden' -and $wa111[0].bedrag_cent -eq 30000 -and $wa111[0].vraag -match '1400,00' -and $wa111[0].vraag -match 'optie') $wj111
$wb111 = @($kq111 | Where-Object { $_.kopie -match 'kort-niet-af' })
Test-That 'TASK-111 AC1 a printed total that equals the lines with the korting NOT taken off is a question (vraag) with its own label and the korting amount 100,00, never accepted silently' (
    $wb111.Count -eq 1 -and $wb111[0].zekerheid -eq 'vraag' -and $wb111[0].bedrag_cent -eq 10000 -and $wb111[0].vraag -match 'Moest de korting van 100,00 van dit totaal af\?' -and $wb111[0].vraag -match 'Werk') $kqj111
Test-That 'TASK-111 AC1 a korting Document whose printed total has the korting taken off raises nothing' (@(($w111 + $kq111) | Where-Object { $_.kopie -match 'kort-goed' }).Count -eq 0) "$wj111 $kqj111"
Test-That 'TASK-111 fix 1 a Document that prints the total before AND after the korting, or prints the korting itself, is correct: no question' (
    @($kq111 | Where-Object { $_.kopie -match 'twee-totalen|korting-totaal' }).Count -eq 0 -and @($w111 | Where-Object { $_.kopie -match 'twee-totalen|korting-totaal' }).Count -eq 0) "$wj111 $kqj111"
$wf111 = @($kq111 | Where-Object { $_.kopie -match 'kort-dubbel' })
Test-That 'TASK-111 fix 1+4 the gross total printed twice gives ONE question per Document; with two korting Posten (Werk 10%, Deur 5%) it names both and asks the sum 110,00' (
    $wf111.Count -eq 1 -and $wf111[0].bedrag_cent -eq 11000 -and $wf111[0].vraag -match 'Werk' -and $wf111[0].vraag -match 'Deur') $kqj111
Test-That 'TASK-111 fix 2 a korting of 100% is no reading: no korting question (and the total that is the plain sum raises nothing)' (
    @(($w111 + $kq111) | Where-Object { $_.kopie -match 'kort-slecht' }).Count -eq 0) "$wj111 $kqj111"
$wh111 = @($w111 | Where-Object { $_.kopie -match 'kort-beide' })
Test-That 'TASK-111 fix 3 a left-out line that fits before and after the korting is one Vermoeden with the amount after the korting (900,00), the amount the Document bills' (
    $wh111.Count -eq 1 -and $wh111[0].zekerheid -eq 'vermoeden' -and $wh111[0].bedrag_cent -eq 90000 -and $wh111[0].wat_er_staat -match 'Werk') $wj111
$rb111 = Invoke-Werkmap 'beantwoord' @('-Fout', [string]$wb111[0].id, '-Antwoord', 'ja')
$wb111b = @(Get-Fouten $code111 | Where-Object { $_.id -eq $wb111[0].id })[0]
Test-That 'TASK-111 fix 6 a ja through beantwoord on the korting question is a Zeker Fout of the korting amount 100,00' (
    $rb111.code -eq 0 -and $wb111b.zekerheid -eq 'zeker' -and $wb111b.bedrag_cent -eq 10000) "$(Show $rb111) $($wb111b | ConvertTo-Json -Compress)"
# ---- TASK-112 (EXP-05, EXP-18): the 25700088 shape left UNLINKED. A counted Factuur line with no Post is never skipped silently:
# the gate "regels zonder post" (also for Vordering lines) names it, so the Factuur cannot be closed with nagekeken and the sheet Niet nagekeken lists it.
$f112o = 'a1b2' * 16; $f112f = 'a1b3' * 16; $code112 = 'TS112-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Factuur zonder post', '-Code', $code112))
[void](Invoke-Werkmap 'document' @('-Project', $code112, '-Vingerafdruk', $f112o, '-Kopie', 'Offertes\offerte-werf.pdf', '-Datum', '2026-01-10'))
[void](Invoke-Werkmap 'document' @('-Project', $code112, '-Vingerafdruk', $f112f, '-Kopie', 'Facturen\2026-03-05 - Factuur 25700088 - Vordering 1.pdf', '-Datum', '2026-03-05'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f112o`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Werfgebonden kosten`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"2`", `"tekst`": `"Ruwbouw`", `"prijs_cent`": 500000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f112f`", `"posten`": [ { `"pagina`": 2, `"tekst`": `"Werfgebonden kosten`", `"prijs_cent`": 100000, `"btw_bp`": 2100 }, { `"pagina`": 2, `"tekst`": `"Ruwbouw`", `"prijs_cent`": 500000, `"btw_bp`": 600 }, { `"pagina`": 2, `"tekst`": `"Onverwacht werk`", `"prijs_cent`": 20000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$w112 = Get-Waarden $code112
$posts112 = @{}
foreach ($p in @($w112.documenten | Where-Object { $_.vingerafdruk -eq $f112o } | ForEach-Object { @($_.posten) })) { $posts112[[string]$p.tekst] = $p.id }
$fl112 = @($w112.documenten | Where-Object { $_.vingerafdruk -eq $f112f } | ForEach-Object { @($_.posten) })
$n112 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $f112f)
Test-That 'TASK-112 AC1+AC2 a Factuur with three unlinked counted lines (the 25700088 shape, plus one with no look-alike): nagekeken refuses and names all three and that they have no Post' (
    $fl112.Count -eq 3 -and $n112.code -ne 0 -and $n112.out -match 'niet af te sluiten' -and $n112.out -match 'regel\(s\) niet aan een Post gekoppeld' -and $n112.out -match '3 regel\(s\) niet aan een Post gekoppeld' -and $n112.out -match 'pagina 2, Werfgebonden kosten' -and $n112.out -match 'pagina 2, Ruwbouw' -and $n112.out -match 'pagina 2, Onverwacht werk') (Show $n112)
$rk112 = (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string]$fl112[0].id, '-Post', [string]$posts112[[string]$fl112[0].tekst], '-Door', 'Claude')).code
$n112b = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $f112f)
Test-That 'TASK-112 AC1 linking a line takes it off the list: 2 left, the linked one not named by the gate' (
    $rk112 -eq 0 -and $n112b.code -ne 0 -and $n112b.out -match '2 regel\(s\) niet aan een Post gekoppeld' -and $n112b.out -notmatch 'pagina 2, Werfgebonden kosten' -and $n112b.out -match 'pagina 2, Ruwbouw' -and $n112b.out -match 'pagina 2, Onverwacht werk') (Show $n112b)
$rk112b = (Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', [string]$fl112[1].id, '-Post', [string]$posts112[[string]$fl112[1].tekst], '-Door', 'Claude')).code
$n112c = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $f112f)
Test-That 'TASK-112 AC1 with the two look-alike lines linked only the unmatched line is named' ($rk112b -eq 0 -and $n112c.out -match '1 regel\(s\) niet aan een Post gekoppeld' -and $n112c.out -match 'Onverwacht werk') (Show $n112c)
# TASK-112 fix round 1: the gate asks only for links that can be made.
# (a) a Factuur Post that a Vordering line counts as (TASK-95 path: koppel refuses to link it) is not asked about;
# (b) a Project with no counted Offerte Post to link to (only Facturen) has no gate; (c) an open question and a tied Fout cover a Factuur line.
$f112a = 'a2b2' * 16; $f112b = 'a2b3' * 16; $f112v = 'a2b4' * 16; $code112b = 'TS112B-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Factuur gedekt', '-Code', $code112b))
[void](Invoke-Werkmap 'document' @('-Project', $code112b, '-Vingerafdruk', $f112a, '-Kopie', 'Offertes\offerte-b.pdf', '-Datum', '2026-01-10'))
[void](Invoke-Werkmap 'document' @('-Project', $code112b, '-Vingerafdruk', $f112b, '-Kopie', 'Facturen\2026-03-05 - Factuur 25700099 - Vordering 1.pdf', '-Datum', '2026-03-05'))
[void](Invoke-Werkmap 'document' @('-Project', $code112b, '-Vingerafdruk', $f112v, '-Kopie', 'Vorderingen\vordering-1.pdf', '-Datum', '2026-03-01'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f112a`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Dakwerk`", `"prijs_cent`": 300000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f112b`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Gedekte regel`", `"prijs_cent`": 111100, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Gevraagde regel`", `"prijs_cent`": 222200, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Fout regel`", `"prijs_cent`": 333300, `"btw_bp`": 600 }, { `"pagina`": 1, `"tekst`": `"Open regel`", `"prijs_cent`": 444400, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f112v`", `"vordering`": { `"project`": `"$code112b`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1`", `"tekst`": `"Gedekte vorderregel`", `"aandeel_bp`": 10000, `"bedrag_cent`": 111100, `"btw_bp`": 600 } ] } }" @('-TeltNietOp'))
$wb112 = Get-Waarden $code112b
$fb112 = @($wb112.documenten | Where-Object { $_.vingerafdruk -eq $f112b } | ForEach-Object { @($_.posten) })
$id112 = @{}; foreach ($p in $fb112) { $id112[[string]$p.tekst] = [string]$p.id }
$vr112 = [string](@($wb112.documenten | Where-Object { $_.vingerafdruk -eq $f112v } | ForEach-Object { @($_.vordering.regels) })[0].id)
$nb0 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $f112b)
Test-That 'TASK-112 fix 1 setup: before anything covers them all four Factuur lines are named by the gate' ($nb0.code -ne 0 -and $nb0.out -match '4 regel\(s\) niet aan een Post gekoppeld') (Show $nb0)
# (a) the Vordering line counts as the Factuur Post: koppel on that Factuur Post is refused, so the gate does not name it
$rkv = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $vr112, '-Post', $id112['Gedekte regel'], '-Door', 'Claude')
$rkf = Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', $id112['Gedekte regel'], '-Post', [string](@(@($wb112.documenten | Where-Object { $_.vingerafdruk -eq $f112a })[0].posten)[0].id), '-Door', 'Claude')
$nb1 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $f112b)
Test-That 'TASK-112 fix 1 a Factuur Post that a Vordering line counts as cannot be linked (koppel refuses) and is not named by the gate' (
    $rkv.code -eq 0 -and $rkf.code -ne 0 -and $rkf.out -match 'andere regels tellen al' -and $nb1.out -match '3 regel\(s\) niet aan een Post gekoppeld' -and $nb1.out -notmatch 'pagina 1, Gedekte regel') "$(Show $rkv) $(Show $rkf) $(Show $nb1)"
# (c) an open question on a Factuur line covers it
$qf = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $f112b, '-Tekst', 'Bij welke post hoort Gevraagde regel: Dakwerk (3.000,00), een nieuwe post, of weet je het niet?', '-Tabel', 'posten', '-Rij', $id112['Gevraagde regel'])
# (c) a Fout of the same Document, page and amount covers a Factuur line
$ff = Invoke-Werkmap 'fout' @('-Vingerafdruk', $f112b, '-Pagina', '1', '-WatErStaat', 'Fout regel is niet besteld', '-Bedrag', '333300', '-Waarom', 'x', '-Zekerheid', 'vermoeden', '-Tekst', 'Is dit besteld?')
$nb2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $f112b)
Test-That 'TASK-112 fix 4 an open question on a Factuur line and a Fout tied to it (same Document, page, amount) take those lines off the gate: only Open regel is named' (
    $qf.code -eq 0 -and $ff.code -eq 0 -and $nb2.out -match '1 regel\(s\) niet aan een Post gekoppeld' -and $nb2.out -match 'pagina 1, Open regel' -and $nb2.out -notmatch 'pagina 1, (Gevraagde|Fout) regel') "$(Show $qf) $(Show $ff) $(Show $nb2)"
# (b) a Project with only a Factuur (a voorschot, or an invoice of a third party): no Offerte Post to link to, so no gate
$f112c = 'a2b5' * 16; $code112c = 'TS112C-PRO'
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Alleen factuur', '-Code', $code112c))
[void](Invoke-Werkmap 'document' @('-Project', $code112c, '-Vingerafdruk', $f112c, '-Kopie', 'Facturen\2026-03-05 - Factuur 25700100 - Voorschot.pdf', '-Datum', '2026-03-05'))
[void](Save-Lezing "{ `"vingerafdruk`": `"$f112c`", `"posten`": [ { `"pagina`": 1, `"tekst`": `"Voorschot`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }" @('-TeltNietOp'))
$nc = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $f112c)
Test-That 'TASK-112 fix 2 a Project with only a Factuur (nothing to link to) has no "niet aan een Post gekoppeld" gate' ($nc.out -notmatch 'niet aan een Post gekoppeld') (Show $nc)
# ---- AC4: what only the model can see is in the Expert text, and the Expert text says what the script stores by itself
$skill = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\plugins\assistent-expertise\skills\expert\SKILL.md'), [Text.Encoding]::UTF8)
Test-That 'TASK-47 AC4 the Expert text says the excel step stores the line checks itself as Vermoeden (amount against its Post, meerwerk without a Post, a Post left out of a printed total) and the Expert stores none of them again' (
    $skill -match '(?is)bewaart daarbij zelf.{0,600}vorderingsregel[^.]*bedrag[^.]*post met dezelfde naam.{0,200}meerwerk zonder post.{0,200}weglaat.{0,200}jij bewaart (ze|dat) niet') ''
Test-That 'TASK-47 AC4 the Expert text names what the script cannot see (a line with another name than its Post) and tells the Expert to check it, also when the script says nothing: a quantity or unit that differs is a Vermoeden with both quantities' (
    $skill -match '(?is)het script ziet alleen.{0,400}andere naam.{0,600}hoeveelheid of eenheid.{0,300}vermoeden.{0,200}beide hoeveelheden.{0,400}ook als het script niets meldt') ''
Test-That 'TASK-71 (EXP-10, EXP-18) the Expert text links a line to the most specific Post, asks the user when a line charges a whole group or fits no Post, never links it to one member or to a newer version, and no longer defines a group Post' (
    $skill -match '(?is)meest specifieke post die bij haar tekst en bedrag past.{0,300}hele groep.{0,100}geen enkele post.{0,60}vraag aan de gebruiker.{0,100}nooit aan .{0,10}deelpost.{0,20}nooit aan een nieuwere versie' -and $skill -notmatch 'verzamelpost') ''
Test-That 'TASK-47 AC4 the Expert text stays under the 120 lines of a skill' (@($skill -split "`n").Count -le 120) "$(@($skill -split "`n").Count) lines"

"Failed: $fail"
Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
if ($fail -gt 0) { exit 1 }
