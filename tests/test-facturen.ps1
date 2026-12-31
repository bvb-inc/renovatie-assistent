# Tests the store verbs of scripts\assistent.ps1 of the expertise plugin at seam S2 for a Factuur (factuur), a company's
# role on a Project (rol), a Document's company (documentfirma) and the Akkoord of a meerwerk or minwerk Post
# (akkoord), and how the Excel report shows them (XLS-02, plan section 9: Facturen with Van, Meer- en minprijzen with
# the Akkoord). Every value here is made up; no dossier data. Windows PowerShell 5.1 compatible; ASCII only.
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
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
# The long form of the temp folder: an 8.3 name (with ~) is no full path for the script, so it would refuse it.
Add-Type -Namespace TestFacturen -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestFacturen.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('facturen-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
[void][IO.Directory]::CreateDirectory($w)
$db = Join-Path $w 'assistent.db'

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
$n = 0
function Save-Lezing([string]$json) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' @('-Bestand', $path)
}
# Every row of every table, as text: a refusal must leave it the same.
function Get-AllRows {
    $tables = @(("SELECT name FROM sqlite_schema WHERE type = 'table' AND name NOT LIKE 'sqlite_%' ORDER BY name;" | & $env:ASSISTENT_SQLITE3 -batch $db) | Where-Object { $_ })
    return (@($tables | ForEach-Object { "== $_`n" + (("SELECT * FROM $_ ORDER BY rowid;" | & $env:ASSISTENT_SQLITE3 -batch $db) -join "`n") }) -join "`n")
}
# The rows of a table tab as the read script sees them: the row whose column A holds $first is the header.
function Get-Rows([string]$path, [string]$blad, [string]$first) {
    $r = Invoke-Ps $Lees @($path, '-Json')
    $byRow = @{}
    $list = $r.out | ConvertFrom-Json
    foreach ($c in $list) {
        if ($c.blad -ne $blad) { continue }
        $null = $c.cel -match '^([A-Z]+)([0-9]+)$'
        $row = [int]$Matches[2]
        if (-not $byRow.ContainsKey($row)) { $byRow[$row] = @{} }
        $byRow[$row][$Matches[1]] = $c.waarde
    }
    $header = @($byRow.Keys | Where-Object { $byRow[$_]['A'] -eq $first } | Sort-Object)[0]
    $out = @()
    foreach ($row in @($byRow.Keys | Where-Object { $_ -gt $header } | Sort-Object)) {
        $named = @{ rij = $row }
        foreach ($col in $byRow[$header].Keys) { $named[$byRow[$header][$col]] = $byRow[$row][$col] }
        $out += $named
    }
    return , $out
}
# The hyperlinks of one sheet (3 = Meer- en minprijzen): column letter + row -> target.
function Get-Links([string]$path, [int]$sheet) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $read = { param($name) $e = $zip.GetEntry($name); if (-not $e) { return $null }; $sr = New-Object IO.StreamReader ($e.Open()); try { [xml]$sr.ReadToEnd() } finally { $sr.Dispose() } }
        $sx = & $read "xl/worksheets/sheet$sheet.xml"; $rx = & $read "xl/worksheets/_rels/sheet$sheet.xml.rels"
        $targets = @{}; if ($rx) { foreach ($rel in $rx.Relationships.Relationship) { $targets[$rel.Id] = $rel.Target } }
        $links = @{}
        if ($sx.worksheet.hyperlinks) { foreach ($h in $sx.worksheet.hyperlinks.hyperlink) { $links[$h.ref] = $targets[$h.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')] } }
        return $links
    } finally { $zip.Dispose() }
}

# ---- made-up Project: an Offerte, Vordering 1 and 2, a Factuur document, a Derde's document
[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', 'TS26-PRO'))
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Tweede werk', '-Code', 'TS26-TWE'))
$fpO = 'a1' * 32; $fpV1 = 'b1' * 32; $fpV2 = 'b2' * 32; $fpF1 = 'c1' * 32; $fpD = 'd1' * 32; $fpA = 'e1' * 32; $fpX = 'f1' * 32
foreach ($d in @(@($fpO, 'Offertes\offerte-a.pdf'), @($fpV1, 'Vorderingen\vordering-1.pdf'), @($fpV2, 'Vorderingen\vordering-2.pdf'),
        @($fpF1, 'Facturen\factuur-1.pdf'), @($fpD, 'Derden\keuken.pdf'), @($fpA, 'Akkoorden\akkoord-mail.eml'))) {
    [void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $d[0], '-Kopie', $d[1]))
}
# A Document of the other Project.
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-TWE', '-Vingerafdruk', $fpX, '-Kopie', 'Offertes\ander.pdf'))
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 2, `"nummer`": `"3.1`", `"tekst`": `"Extra stopcontact`", `"prijs_cent`": 12000, `"btw_bp`": 600, `"soort`": `"meerwerk`" }, { `"pagina`": 2, `"nummer`": `"3.2`", `"tekst`": `"Geen plint`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"soort`": `"minwerk`" } ] }"
$r1 = Save-Lezing "{ `"vingerafdruk`": `"$fpV1`", `"vordering`": { `"project`": `"TS26-PRO`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 6000, `"bedrag_cent`": 60000, `"btw_bp`": 600 } ] } }"
$r2 = Save-Lezing "{ `"vingerafdruk`": `"$fpV2`", `"vordering`": { `"project`": `"TS26-PRO`", `"nummer`": 2, `"datum`": `"2026-04-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"aandeel_bp`": 2000, `"bedrag_cent`": 20000, `"btw_bp`": 600 } ] } }"
Test-That 'setup: the made-up Offerte and Vorderingen are stored' (($r.code + $r1.code + $r2.code) -eq 0) "$(Show $r) $(Show $r1) $(Show $r2)"
$bouw = [regex]::Match((Invoke-Werkmap 'firma' @('-Naam', 'Bouwbedrijf Test')).out, '(\d+)').Groups[1].Value
$keuken = [regex]::Match((Invoke-Werkmap 'firma' @('-Naam', 'Keukenzaak Test')).out, '(\d+)').Groups[1].Value
$xlsx = Join-Path $w 'rapport.xlsx'

# ---- AC2: a company and its role on a Project are stored, a Document gets its company; Van shows both
$r = Invoke-Werkmap 'rol' @('-Project', 'TS26-PRO', '-Firma', $bouw, '-Rol', 'eigen bedrijf')
Test-That 'AC2 rol stores the role of a company on a Project' ($r.code -eq 0 -and $r.out -match 'eigen bedrijf') (Show $r)
$r = Invoke-Werkmap 'documentfirma' @('-Vingerafdruk', $fpV1, '-Firma', $bouw)
Test-That 'AC2 documentfirma gives a Document its company' ($r.code -eq 0) (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$v1 = @((Get-Rows $xlsx 'Facturen' 'Vordering') | Where-Object { $_['Vordering'] -eq 'Vordering 1' })
Test-That 'AC2 XLS-02 Van shows the company of the Vordering''s Document and its role' ($v1.Count -eq 1 -and $v1[0]['Van'] -eq 'Bouwbedrijf Test (eigen bedrijf)') "$($v1 | ConvertTo-Json -Compress)"

# ---- AC1: a Factuur is stored and linked to its Vordering; Facturen shows it
[void](Invoke-Werkmap 'documentfirma' @('-Vingerafdruk', $fpF1, '-Firma', $bouw))
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-001', '-Vordering', '1', '-Bedrag', '60000', '-Btw', '3600')
Test-That 'AC1 factuur stores a Factuur linked to Vordering 1' ($r.code -eq 0 -and $r.out -match 'F-001' -and $r.out -match 'Vordering 1\b') (Show $r)
# A Derde invoices the Klant directly: a Factuur of no Vordering, that does not count in the total.
[void](Invoke-Werkmap 'rol' @('-Project', 'TS26-PRO', '-Firma', $keuken, '-Rol', 'Derde'))
[void](Invoke-Werkmap 'documentfirma' @('-Vingerafdruk', $fpD, '-Firma', $keuken))
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpD, '-Nummer', 'K-77', '-Bedrag', '200000', '-Btw', '42000', '-TeltMee', 'nee')
Test-That 'AC1 factuur stores a Factuur of a Derde without a Vordering' ($r.code -eq 0) (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$fac = Get-Rows $xlsx 'Facturen' 'Vordering'
$v1 = @($fac | Where-Object { $_['Vordering'] -eq 'Vordering 1' })
Test-That 'AC1 XLS-02 Facturen shows the Factuur on the row of its Vordering, with Van and telt mee' ($v1.Count -eq 1 -and $v1[0]['Factuur'] -eq 'F-001' -and $v1[0]['Factuur excl. btw'] -eq '600.00' -and
    $v1[0]['Factuur btw'] -eq '36.00' -and $v1[0]['Factuurdocument'] -eq 'factuur-1.pdf' -and $v1[0]['Van'] -eq 'Bouwbedrijf Test (eigen bedrijf)' -and $v1[0]['Telt mee'] -eq 'ja') "$($fac | ConvertTo-Json -Compress)"
$derde = @($fac | Where-Object { $_['Factuur'] -eq 'K-77' })
Test-That 'AC1 AC2 XLS-02 the Factuur of a Derde has its own row: Van "Keukenzaak Test (derde)", telt mee nee' ($derde.Count -eq 1 -and $derde[0]['Vordering'] -eq 'geen' -and
    $derde[0]['Van'] -eq 'Keukenzaak Test (derde)' -and $derde[0]['Telt mee'] -eq 'nee' -and $derde[0]['Factuur excl. btw'] -eq '2000.00') "$($fac | ConvertTo-Json -Compress)"
# The same Factuur stored again (same Document and number) is updated, never stored twice.
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-001', '-Vordering', '2', '-Bedrag', '20000', '-Btw', '1200')
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$fac = Get-Rows $xlsx 'Facturen' 'Vordering'
$f1 = @($fac | Where-Object { $_['Factuur'] -eq 'F-001' })
Test-That 'AC1 the same Factuur stored again is updated: one row, now on Vordering 2' ($r.code -eq 0 -and $r.out -match 'bijgewerkt' -and $f1.Count -eq 1 -and $f1[0]['Vordering'] -eq 'Vordering 2' -and
    $f1[0]['Factuur excl. btw'] -eq '200.00' -and -not @($fac | Where-Object { $_['Vordering'] -eq 'Vordering 1' })[0]['Factuur']) "$(Show $r) $($fac | ConvertTo-Json -Compress)"
# A role stored again replaces the old one: one role per company and Project.
$r = Invoke-Werkmap 'rol' @('-Project', 'TS26-PRO', '-Firma', $keuken, '-Rol', 'onderaannemer')
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$derde = @((Get-Rows $xlsx 'Facturen' 'Vordering') | Where-Object { $_['Factuur'] -eq 'K-77' })
Test-That 'AC2 a new role of the same company on the same Project replaces the old one' ($r.code -eq 0 -and $derde[0]['Van'] -eq 'Keukenzaak Test (onderaannemer)') "$(Show $r) $($derde | ConvertTo-Json -Compress)"
[void](Invoke-Werkmap 'rol' @('-Project', 'TS26-PRO', '-Firma', $keuken, '-Rol', 'derde'))

# ---- AC3: a meerwerk or minwerk Post is linked to its Akkoord Document; Meer- en minprijzen shows it, or geen Akkoord
function Get-PostId([string]$nummer) {
    $wd = (Invoke-Werkmap 'waarden' @('-Project', 'TS26-PRO')).out | ConvertFrom-Json
    return [string](@(@($wd.documenten | Where-Object { $_.vingerafdruk -eq $fpO })[0].posten | Where-Object { $_.nummer -eq $nummer })[0].id)
}
$meer = Get-PostId '3.1'; $min = Get-PostId '3.2'
$r = Invoke-Werkmap 'akkoord' @('-Rij', $meer, '-Vingerafdruk', $fpA)
Test-That 'AC3 akkoord links a meerwerk Post to its Akkoord Document' ($r.code -eq 0 -and $r.out -match 'akkoord-mail\.eml') (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$mm = Get-Rows $xlsx 'Meer- en minprijzen' 'Document'
$mmLinks = Get-Links $xlsx 3
$extra = @($mm | Where-Object { $_['Post'] -eq 'Extra stopcontact' })
$akkCol = @($mm | ForEach-Object { $_.Keys } | Select-Object -Unique) -contains 'Akkoord'
Test-That 'AC3 Meer- en minprijzen shows the Akkoord of a meerwerk Post, linked to its copy' ($akkCol -and $extra.Count -eq 1 -and $extra[0]['Akkoord'] -eq 'akkoord-mail.eml' -and
    $mmLinks["I$($extra[0].rij)"] -eq (New-Object Uri (Join-Path $w 'Akkoorden\akkoord-mail.eml')).AbsoluteUri) "$($mm | ConvertTo-Json -Compress) $($mmLinks | ConvertTo-Json -Compress)"
$plint = @($mm | Where-Object { $_['Post'] -eq 'Geen plint' })
Test-That 'AC3 a minwerk Post without an Akkoord shows geen Akkoord' ($plint.Count -eq 1 -and $plint[0]['Akkoord'] -eq 'geen Akkoord' -and -not $mmLinks.ContainsKey("I$($plint[0].rij)")) "$($plint | ConvertTo-Json -Compress)"
# An Akkoord without a copy in the work folder shows its name, without a link (the link rules of the report).
$fpA2 = 'a2' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $fpA2))
$r = Invoke-Werkmap 'akkoord' @('-Rij', $min, '-Vingerafdruk', $fpA2)
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$plint = @((Get-Rows $xlsx 'Meer- en minprijzen' 'Document') | Where-Object { $_['Post'] -eq 'Geen plint' })
Test-That 'AC3 an Akkoord without a copy shows its name, without a link' ($r.code -eq 0 -and $plint[0]['Akkoord'] -eq 'Document a2a2a2a2a2a2' -and -not (Get-Links $xlsx 3).ContainsKey("I$($plint[0].rij)")) "$(Show $r) $($plint | ConvertTo-Json -Compress)"
$r = Invoke-Werkmap 'akkoord' @('-Rij', (Get-PostId '1.1'), '-Vingerafdruk', $fpA)
Test-That 'AC3 an Akkoord on a Post of the Offerte itself (no meerwerk or minwerk) is refused' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*meerwerk of minwerk') (Show $r)
# DB-09: the Akkoord is a decision: a re-read that keeps the line keeps it; a line that goes leaves one question.
$offerte = "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 2, `"nummer`": `"3.1`", `"tekst`": `"Extra stopcontact`", `"prijs_cent`": 12000, `"btw_bp`": 600, `"soort`": `"meerwerk`" }LAST ] }"
$r = Save-Lezing ($offerte.Replace('LAST', ", { `"pagina`": 2, `"nummer`": `"3.2`", `"tekst`": `"Geen plint`", `"prijs_cent`": 5000, `"btw_bp`": 600, `"soort`": `"minwerk`" }"))
$wd = (Invoke-Werkmap 'waarden' @('-Project', 'TS26-PRO')).out | ConvertFrom-Json
$kept = @(@($wd.documenten | Where-Object { $_.vingerafdruk -eq $fpO })[0].posten | Where-Object { $_.nummer -eq '3.1' })[0]
Test-That 'AC3 DB-09 a re-read that keeps the line keeps its Akkoord (waarden shows it)' ($r.code -eq 0 -and $kept.akkoord.vingerafdruk -eq $fpA -and $kept.akkoord.kopie -eq 'Akkoorden\akkoord-mail.eml') "$(Show $r) $($kept | ConvertTo-Json -Compress)"
$r = Save-Lezing ($offerte.Replace('LAST', ''))
$vragen = @(((Invoke-Werkmap 'vragen' @('-Project', 'TS26-PRO')).out | ConvertFrom-Json) | ForEach-Object { $_ })
$q = @($vragen | Where-Object { $_.soort -eq 'akkoord' })
Test-That 'AC3 DB-09 a re-read without the line asks one question about its Akkoord' ($r.code -eq 0 -and $q.Count -eq 1 -and $q[0].vraag -match 'Geen plint' -and $q[0].vraag -match 'Akkoord') "$(Show $r) $($vragen | ConvertTo-Json -Compress -Depth 6)"
$r = Invoke-Werkmap 'beantwoord' @('-Vraag', [string]$q[0].id, '-Antwoord', 'de plint blijft toch')
Test-That 'AC3 that question is answered like the others' ($r.code -eq 0 -and @(((Invoke-Werkmap 'vragen' @('-Project', 'TS26-PRO')).out | ConvertFrom-Json) | ForEach-Object { $_ } | Where-Object { $_.soort -eq 'akkoord' }).Count -eq 0) (Show $r)
# A Post of the Offerte with a linked minwerk line of a later Document: the row shows the Akkoord of that line.
$fpM = 'e2' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $fpM, '-Kopie', 'Offertes\meetstaat.pdf', '-Datum', '2026-05-01'))
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpM`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1b`", `"tekst`": `"Sloopwerk kleiner`", `"prijs_cent`": 10000, `"btw_bp`": 600, `"soort`": `"minwerk`" } ] }"
$wd = (Invoke-Werkmap 'waarden' @('-Project', 'TS26-PRO')).out | ConvertFrom-Json
$kleiner = [string]@(@($wd.documenten | Where-Object { $_.vingerafdruk -eq $fpM })[0].posten)[0].id
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', $kleiner, '-Post', (Get-PostId '1.1'), '-Door', 'Claude'))
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$sloop = @((Get-Rows $xlsx 'Meer- en minprijzen' 'Document') | Where-Object { $_['Post'] -eq 'Sloopwerk' })
Test-That 'AC3 a Post whose linked minwerk line has no Akkoord shows geen Akkoord' ($r.code -eq 0 -and $sloop.Count -eq 1 -and $sloop[0]['Type'] -eq 'Min' -and $sloop[0]['Akkoord'] -eq 'geen Akkoord') "$(Show $r) $($sloop | ConvertTo-Json -Compress)"
$r = Invoke-Werkmap 'akkoord' @('-Rij', $kleiner, '-Vingerafdruk', $fpA)
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$sloop = @((Get-Rows $xlsx 'Meer- en minprijzen' 'Document') | Where-Object { $_['Post'] -eq 'Sloopwerk' })
Test-That 'AC3 a Post whose linked minwerk line has an Akkoord shows it, linked' ($r.code -eq 0 -and $sloop[0]['Akkoord'] -eq 'akkoord-mail.eml' -and (Get-Links $xlsx 3)["I$($sloop[0].rij)"] -match 'akkoord-mail\.eml$') "$(Show $r) $($sloop | ConvertTo-Json -Compress)"

# ---- Review fix 1: a Factuur stored again changes only the fields the call gives
function Get-Factuur([string]$nummer) {
    [void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
    return , @((Get-Rows $xlsx 'Facturen' 'Vordering') | Where-Object { $_['Factuur'] -eq $nummer })
}
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-001', '-TeltMee', 'nee')
$f1 = Get-Factuur 'F-001'
Test-That 'AC1 a Factuur stored again with only -TeltMee keeps its Vordering and amounts, and the reply names what changed' ($r.code -eq 0 -and $r.out -match 'telt mee' -and $r.out -notmatch 'bedrag' -and
    $f1.Count -eq 1 -and $f1[0]['Vordering'] -eq 'Vordering 2' -and $f1[0]['Factuur excl. btw'] -eq '200.00' -and $f1[0]['Factuur btw'] -eq '12.00' -and $f1[0]['Telt mee'] -eq 'nee') "$(Show $r) $($f1 | ConvertTo-Json -Compress)"
[void](Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-001', '-TeltMee', 'ja'))

# ---- Review fix 3: no money twice; a Factuur number can be corrected; the number is trimmed; a credit note is named
$fpF2 = 'c2' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $fpF2, '-Kopie', 'Facturen\factuur-2.pdf'))
$before = Get-AllRows
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'F-002', '-Vordering', '2', '-Bedrag', '20000')
Test-That 'AC1 a second counting Factuur on a Vordering that has one is refused with one Dutch line naming it, nothing changed' ($r.code -eq 1 -and @($r.out -split "`r?`n" | Where-Object { $_ }).Count -eq 1 -and
    $r.out -match '^Niet gedaan: .*F-001' -and (Get-AllRows) -ceq $before) (Show $r)
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'F-002', '-Vordering', '2', '-Bedrag', '20000', '-TeltMee', 'nee')
Test-That 'AC1 a second Factuur on that Vordering that does not count is stored' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'F-002', '-TeltMee', 'ja')
Test-That 'AC1 making it count while the other one counts is refused too' ($r.code -eq 1 -and $r.out -match 'F-001') (Show $r)
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-001', '-NieuwNummer', 'F-01')
$f1 = Get-Factuur 'F-01'
Test-That 'AC1 -NieuwNummer renames a stored Factuur and keeps the rest' ($r.code -eq 0 -and $f1.Count -eq 1 -and $f1[0]['Factuur excl. btw'] -eq '200.00' -and (Get-Factuur 'F-001').Count -eq 0) "$(Show $r) $($f1 | ConvertTo-Json -Compress)"
[void](Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-003', '-TeltMee', 'nee'))
$before = Get-AllRows
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-01', '-NieuwNummer', 'F-003')
Test-That 'AC4 a new number that this Document already has is refused, nothing changed' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*F-003' -and (Get-AllRows) -ceq $before) (Show $r)
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-404', '-NieuwNummer', 'F-405')
Test-That 'AC4 renaming a Factuur that is not there is refused, nothing changed' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*F-404' -and (Get-AllRows) -ceq $before) (Show $r)
$r1 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'F-9 ', '-TeltMee', 'nee')
$r2 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'F-9', '-Bedrag', '500')
Test-That 'AC1 the number is stored trimmed: "F-9 " and "F-9" are one Factuur' ($r1.code -eq 0 -and $r2.code -eq 0 -and $r2.out -match 'bijgewerkt' -and (Get-Factuur 'F-9').Count -eq 1) "$(Show $r1) $(Show $r2)"
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'C-1', '-Bedrag', '-5000', '-Btw', '-300', '-TeltMee', 'nee')
Test-That 'AC1 a negative amount is stored, and the reply says creditnota' ($r.code -eq 0 -and $r.out -match 'creditnota' -and (Get-Factuur 'C-1')[0]['Factuur excl. btw'] -eq '-50.00') (Show $r)

# TASK-110.10 fix round 1: two copies of one voorschot (no Vordering) must not both count: the compare is NULL-safe.
$fpP1 = 'c3' * 32; $fpP2 = 'c4' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $fpP1, '-Kopie', 'Facturen\voorschot-a.pdf'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $fpP2, '-Kopie', 'Facturen\voorschot-b.pdf'))
$r1 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpP1, '-Nummer', 'V-1', '-Bedrag', '10000')
$before = Get-AllRows
$r2 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpP2, '-Nummer', 'V-1', '-Bedrag', '10000')
Test-That 'TASK-110.10 a second counting Factuur without a Vordering is refused naming the first, nothing changed' ($r1.code -eq 0 -and $r2.code -eq 1 -and $r2.out -match '^Niet gedaan: .*V-1' -and (Get-AllRows) -ceq $before) "$(Show $r1) $(Show $r2)"
$r3 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpP2, '-Nummer', 'V-1', '-Bedrag', '10000', '-TeltMee', 'nee')
Test-That 'TASK-110.10 the second copy of a voorschot is stored when it does not count' ($r3.code -eq 0) (Show $r3)
# Two different voorschot invoices (other numbers, no Vordering) are normal: both count.
$r4 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpP2, '-Nummer', 'V-2', '-Bedrag', '20000')
$cnt = ("SELECT count(*) FROM facturen WHERE vordering_id IS NULL AND telt_mee = 1 AND nummer IN ('V-1', 'V-2');" | & $env:ASSISTENT_SQLITE3 -batch $db) -join ''
Test-That 'TASK-110.10 two voorschot Facturen with different numbers both count' ($r4.code -eq 0 -and $cnt -eq '2') "$(Show $r4) counting=$cnt"

# ---- Review fix 2: a kept line that is no longer meerwerk or minwerk loses its Akkoord, with one question
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 2, `"nummer`": `"3.1`", `"tekst`": `"Extra stopcontact`", `"prijs_cent`": 12000, `"btw_bp`": 600 } ] }"
$wd = (Invoke-Werkmap 'waarden' @('-Project', 'TS26-PRO')).out | ConvertFrom-Json
$line = @(@($wd.documenten | Where-Object { $_.vingerafdruk -eq $fpO })[0].posten | Where-Object { $_.nummer -eq '3.1' })[0]
$q = @(@(((Invoke-Werkmap 'vragen' @('-Project', 'TS26-PRO')).out | ConvertFrom-Json) | ForEach-Object { $_ }) | Where-Object { $_.soort -eq 'akkoord' })
Test-That 'AC3 DB-09 a re-read that makes a meerwerk line an Offerte line clears its Akkoord and asks one question' ($r.code -eq 0 -and $line.id -eq [long]$meer -and $line.soort -eq 'offerte' -and $null -eq $line.akkoord -and
    $q.Count -eq 1 -and $q[0].vraag -match 'Extra stopcontact') "$(Show $r) $($line | ConvertTo-Json -Compress) $($q | ConvertTo-Json -Compress -Depth 6)"
[void](Invoke-Werkmap 'beantwoord' @('-Vraag', [string]$q[0].id, '-Antwoord', 'geen meerwerk meer'))

# ---- Review fix 4: an Akkoord link can be removed; a Vervangen Document is no Akkoord
$r = Invoke-Werkmap 'akkoord' @('-Rij', $kleiner, '-Geen')
[void](Invoke-Werkmap 'excel' @('-Project', 'TS26-PRO', '-Bestand', $xlsx))
$sloop = @((Get-Rows $xlsx 'Meer- en minprijzen' 'Document') | Where-Object { $_['Post'] -eq 'Sloopwerk' })
Test-That 'AC3 akkoord -Geen removes the link: the row shows geen Akkoord again' ($r.code -eq 0 -and $sloop[0]['Akkoord'] -eq 'geen Akkoord') "$(Show $r) $($sloop | ConvertTo-Json -Compress)"
$fpA3 = 'a3' * 32; $fpA4 = 'a4' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $fpA3, '-Kopie', 'Akkoorden\oud.eml'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $fpA4, '-Kopie', 'Akkoorden\nieuw.eml'))
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpA3, '-Nieuw', $fpA4))
$before = Get-AllRows
$r = Invoke-Werkmap 'akkoord' @('-Rij', $kleiner, '-Vingerafdruk', $fpA3)
Test-That 'AC4 a Vervangen Document as Akkoord is refused with one Dutch line, nothing changed' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*vervangen' -and (Get-AllRows) -ceq $before) (Show $r)
$r = Invoke-Werkmap 'akkoord' @('-Rij', $kleiner, '-Vingerafdruk', $fpA4, '-Geen')
Test-That 'AC4 akkoord with both a Document and -Geen is refused' ($r.code -eq 1 -and $r.out -match '^Niet gedaan' -and (Get-AllRows) -ceq $before) (Show $r)

# ---- TASK-110.12: a wrong Factuur blocks the real one; its Vordering link can be cleared (-Geen) or it can be marked not counted (-TeltMee nee)
$fpW1 = 'd1' * 32; $fpW2 = 'd2' * 32; $fpW3 = 'd3' * 32
foreach ($d in @(@($fpW1, 'Facturen\fout.pdf'), @($fpW2, 'Facturen\echt.pdf'), @($fpW3, 'Facturen\nog-een.pdf'))) { [void](Invoke-Werkmap 'document' @('-Project', 'TS26-PRO', '-Vingerafdruk', $d[0], '-Kopie', $d[1])) }
[void](Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpW1, '-Nummer', 'W-1', '-Vordering', '1', '-Bedrag', '100'))
$before = Get-AllRows
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpW2, '-Nummer', 'W-2', '-Vordering', '1', '-Bedrag', '60000')
Test-That 'TASK-110.12 setup: the wrong Factuur on Vordering 1 blocks the real one' ($r.code -eq 1 -and $r.out -match 'W-1' -and (Get-AllRows) -ceq $before) (Show $r)
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpW1, '-Nummer', 'W-1', '-Geen', '-Vordering', '1')
Test-That 'TASK-110.12 AC1 -Geen together with -Vordering is refused with one Dutch line, nothing changed' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: ' -and @($r.out -split "`r?`n" | Where-Object { $_ }).Count -eq 1 -and (Get-AllRows) -ceq $before) (Show $r)
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpW1, '-Nummer', 'W-1', '-Geen')
$w1 = Get-Factuur 'W-1'
Test-That 'TASK-110.12 AC1 factuur -Geen clears the Vordering link and keeps amount and telt mee, the reply says so' ($r.code -eq 0 -and $r.out -match 'zonder Vordering' -and $w1.Count -eq 1 -and $w1[0]['Vordering'] -eq 'geen' -and
    $w1[0]['Factuur excl. btw'] -eq '1.00' -and $w1[0]['Telt mee'] -eq 'ja') "$(Show $r) $($w1 | ConvertTo-Json -Compress)"
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpW2, '-Nummer', 'W-2', '-Vordering', '1', '-Bedrag', '60000')
Test-That 'TASK-110.12 AC1 after the link is cleared the real Factuur is stored on Vordering 1' ($r.code -eq 0 -and (Get-Factuur 'W-2')[0]['Vordering'] -eq 'Vordering 1') (Show $r)
# Not counted: a wrong Factuur marked telt mee nee frees its Vordering, and the row stays (reversible).
$r = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpW2, '-Nummer', 'W-2', '-TeltMee', 'nee')
$r2 = Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpW3, '-Nummer', 'W-3', '-Vordering', '1', '-Bedrag', '60000')
Test-That 'TASK-110.12 AC2 a wrong Factuur marked not counted no longer blocks the real one, and its row stays' ($r.code -eq 0 -and $r2.code -eq 0 -and (Get-Factuur 'W-2')[0]['Telt mee'] -eq 'nee' -and (Get-Factuur 'W-3')[0]['Vordering'] -eq 'Vordering 1') "$(Show $r) $(Show $r2)"

# ---- AC4: wrong input is refused with one Dutch line and changes nothing
$unknownFp = '9' * 64
$wrong = @(
    @('factuur of an unknown Document', 'factuur', @('-Vingerafdruk', $unknownFp, '-Nummer', 'F-9', '-Bedrag', '100'), 'geen Document'),
    @('factuur with an unknown Vordering', 'factuur', @('-Vingerafdruk', $fpF1, '-Nummer', 'F-9', '-Vordering', '9'), 'geen Vordering 9'),
    @('factuur with a Vordering of another Project', 'factuur', @('-Vingerafdruk', $fpX, '-Nummer', 'F-9', '-Vordering', '1'), 'geen Vordering 1'),
    @('factuur with a Vordering number that is none', 'factuur', @('-Vingerafdruk', $fpF1, '-Nummer', 'F-9', '-Vordering', '1.0'), 'geen Vorderingnummer'),
    @('factuur without a number', 'factuur', @('-Vingerafdruk', $fpF1), 'Factuurnummer'),
    @('factuur with telt mee other than ja or nee', 'factuur', @('-Vingerafdruk', $fpF1, '-Nummer', 'F-9', '-TeltMee', 'misschien'), 'ja of nee'),
    @('factuur with an amount that is no whole number', 'factuur', @('-Vingerafdruk', $fpF1, '-Nummer', 'F-9', '-Bedrag', '12,50'), 'geen geheel getal'),
    @('rol of an unknown company', 'rol', @('-Project', 'TS26-PRO', '-Firma', '999', '-Rol', 'derde'), 'geen Firma 999'),
    @('rol on an unknown Project', 'rol', @('-Project', 'XX99-NIE', '-Firma', $bouw, '-Rol', 'derde'), 'geen Project'),
    @('rol that is no role', 'rol', @('-Project', 'TS26-PRO', '-Firma', $bouw, '-Rol', 'leverancier'), 'eigen bedrijf, onderaannemer of derde'),
    @('documentfirma of an unknown Document', 'documentfirma', @('-Vingerafdruk', $unknownFp, '-Firma', $bouw), 'geen Document'),
    @('documentfirma with an unknown company', 'documentfirma', @('-Vingerafdruk', $fpD, '-Firma', '999'), 'geen Firma 999'),
    @('akkoord with an unknown Document', 'akkoord', @('-Rij', $kleiner, '-Vingerafdruk', $unknownFp), 'geen Document'),
    @('akkoord on an unknown Post', 'akkoord', @('-Rij', '99999', '-Vingerafdruk', $fpA), 'geen Post'),
    @('akkoord -Geen on an unknown Post', 'akkoord', @('-Rij', '99999', '-Geen'), 'geen Post'),
    @('akkoord with a Document of another Project', 'akkoord', @('-Rij', $kleiner, '-Vingerafdruk', $fpX), 'ander Project'),
    @('factuur with an empty new number', 'factuur', @('-Vingerafdruk', $fpF1, '-Nummer', 'F-01', '-NieuwNummer', ' '), 'nieuwe Factuurnummer')
)
foreach ($c in $wrong) {
    $before = Get-AllRows
    $r = Invoke-Werkmap $c[1] $c[2]
    $lines = @($r.out -split "`r?`n" | Where-Object { $_ })
    Test-That "AC4 $($c[0]) is refused with one Dutch line and changes nothing" ($r.code -eq 1 -and $lines.Count -eq 1 -and $lines[0] -match '^Niet gedaan: ' -and $lines[0] -match [regex]::Escape($c[3]) -and
        -not $r.err -and $before -match 'K-77' -and (Get-AllRows) -ceq $before) (Show $r)
}

# ---- TASK-110.10: the Expert text names factuur and akkoord, so a live run stores the Factuur and the Akkoord.
# Replay: take the command of the Expert's table as written, fill its placeholders, run it, read the table and the tab.
$skillText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\plugins\assistent-expertise\skills\expert\SKILL.md'), [Text.Encoding]::UTF8)
function Get-TextCommand([string]$verb) {
    $m = [regex]::Match($skillText, '\|[^\r\n|]*\|\s*`(' + $verb + ' -[^`\r\n]*)`')
    if (-not $m.Success) { return $null }
    return $m.Groups[1].Value
}
# The text command as an argument list: each -Name '<placeholder>' takes its value from $values.
function ConvertTo-ReplayArgs([string]$command, [hashtable]$values) {
    $list = @()
    foreach ($m in [regex]::Matches($command, "-(\w+) '<[^>]*>'")) {
        if (-not $values.ContainsKey($m.Groups[1].Value)) { throw "text option -$($m.Groups[1].Value) has no test value" }
        $list += @("-$($m.Groups[1].Value)", $values[$m.Groups[1].Value])
    }
    return $list
}
$fpTO = '71' * 32; $fpTV = '72' * 32; $fpTF = '73' * 32; $fpTA = '74' * 32
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Teksten', '-Code', 'TS26-TXT'))
foreach ($d in @(@($fpTO, 'Offertes\o.pdf'), @($fpTV, 'Vorderingen\v.pdf'), @($fpTF, 'Facturen\f.pdf'), @($fpTA, 'Akkoorden\a.eml'))) {
    [void](Invoke-Werkmap 'document' @('-Project', 'TS26-TXT', '-Vingerafdruk', $d[0], '-Kopie', $d[1]))
}
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpTO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Dakwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 }, { `"pagina`": 2, `"nummer`": `"3.1`", `"tekst`": `"Extra raam`", `"prijs_cent`": 12000, `"btw_bp`": 600, `"soort`": `"meerwerk`" } ] }")
[void](Save-Lezing "{ `"vingerafdruk`": `"$fpTV`", `"vordering`": { `"project`": `"TS26-TXT`", `"nummer`": 1, `"datum`": `"2026-05-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Dakwerk`", `"aandeel_bp`": 5000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }")
$wdT = (Invoke-Werkmap 'waarden' @('-Project', 'TS26-TXT')).out | ConvertFrom-Json
$raam = [string](@(@($wdT.documenten | Where-Object { $_.vingerafdruk -eq $fpTO })[0].posten | Where-Object { $_.nummer -eq '3.1' })[0].id)
$cmdF = Get-TextCommand 'factuur'
Test-That 'TASK-110.10 AC1 the Expert text names the verb factuur in a command with its options' ($null -ne $cmdF -and $cmdF -match '-Vingerafdruk' -and $cmdF -match '-Nummer' -and $cmdF -match '-Vordering' -and $cmdF -match '-Bedrag' -and $cmdF -match '-Btw') "$cmdF"
$factuurRow = [regex]::Match($skillText, '(?m)^\|[^\r\n]*`factuur -[^\r\n]*$').Value
Test-That 'TASK-110.10 fix 1 the factuur row names -NieuwNummer for a number fix and says a repeat call never changes the number' ($factuurRow -match "-NieuwNummer '<juist nummer>'" -and $factuurRow -match 'nooit het nummer' -and $factuurRow -notmatch 'verbetert ze') $factuurRow
Test-That 'TASK-110.10 fix 2 SKILL.md stays within the 120 line limit' (@($skillText -split "`n").Count -le 120) "$(@($skillText -split "`n").Count)"
$cmdA = Get-TextCommand 'akkoord'
Test-That 'TASK-110.10 AC1 the Expert text names the verb akkoord in a command with its options' ($null -ne $cmdA -and $cmdA -match '-Rij' -and $cmdA -match '-Vingerafdruk') "$cmdA"
Test-That 'TASK-110.10 AC1 step 3 of the Expert text tells the Expert to store each Factuur' ($skillText -match '(?m)^3\. [^\r\n]*`factuur`') ''
if ($cmdF) {
    $r = Invoke-Werkmap 'factuur' (ConvertTo-ReplayArgs $cmdF @{ Vingerafdruk = $fpTF; Nummer = 'T-1'; Vordering = '1'; Bedrag = '50000'; Btw = '3000' })
    Test-That 'TASK-110.10 AC2 replay: the factuur command of the text stores a Factuur' ($r.code -eq 0 -and $r.out -match 'T-1') (Show $r)
    $rows = ("SELECT nummer || '|' || excl_btw_cent || '|' || btw_cent FROM facturen;" | & $env:ASSISTENT_SQLITE3 -batch $db) -join ','
    Test-That 'TASK-110.10 AC2 replay: the facturen table has the row of the text command' ($rows -match 'T-1\|50000\|3000') $rows
    [void](Invoke-Werkmap 'excel' @('-Project', 'TS26-TXT', '-Bestand', $xlsx))
    $tab = @((Get-Rows $xlsx 'Facturen' 'Vordering') | Where-Object { $_['Factuur'] -eq 'T-1' })
    Test-That 'TASK-110.10 AC2 replay: the Facturen tab shows the Factuur on its Vordering' ($tab.Count -eq 1 -and $tab[0]['Vordering'] -eq 'Vordering 1' -and $tab[0]['Factuur excl. btw'] -eq '500.00') "$($tab | ConvertTo-Json -Compress)"
}
if ($cmdA) {
    $r = Invoke-Werkmap 'akkoord' (ConvertTo-ReplayArgs $cmdA @{ Rij = $raam; Vingerafdruk = $fpTA })
    $akk = ("SELECT akkoord_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpTA') FROM posten WHERE id = $raam;" | & $env:ASSISTENT_SQLITE3 -batch $db) -join ','
    Test-That 'TASK-110.10 AC1 replay: the akkoord command of the text stores the Akkoord of a meerwerk Post' ($raam -match '^\d+$' -and $r.code -eq 0 -and $r.out -match 'a\.eml' -and $akk -eq '1') "$(Show $r) akkoord=$akk raam=$raam"
}

if ($fail -gt 0) { "$fail failed (test folder kept: $base)"; exit 1 }
[void][IO.Directory]::Delete($base, $true)
'all passed'
