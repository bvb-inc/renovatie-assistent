# Tests the Excel report (verb excel) in scripts\assistent.ps1 of the expertise plugin at seam S2 (XLS-01 to XLS-05,
# DB-04, EXP-06): a made-up work folder. Every value here is made up; no dossier data. Expected amounts are worked
# out by hand in the comments. The file is read back with the package's own read script (lees.ps1) and checked part by
# part, the way Excel checks it before it opens a file without a repair message.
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
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
# The long form of the temp folder: an 8.3 name (with ~) is no full path for the script, so it would refuse it.
Add-Type -Namespace TestExcel -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestExcel.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('excel-test-' + [guid]::NewGuid().ToString('N'))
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
$n = 0
function Save-Lezing([string]$json, [string[]]$extra = @()) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' (@('-Bestand', $path) + $extra)
}
# The cells of a workbook as the read script sees them: blad, cel -> @{ soort; waarde }.
function Read-Cells([string]$path) {
    $r = Invoke-Ps $Lees @($path, '-Json')
    $cells = @{}
    if ($r.code -ne 0) { return $null }
    $list = $r.out | ConvertFrom-Json
    foreach ($c in $list) { $cells["$($c.blad)!$($c.cel)"] = $c }
    return $cells
}
function Get-Text([string]$path) { return (Invoke-Ps $Lees @($path, '-MaxTekens', '200000')).out }

# The strict check of a workbook package, part by part (what Excel checks before it opens a file without a repair
# message): every part is well-formed XML without a DTD, every part has a content type and every Override a part,
# every relationship target exists, sheet names are valid, rows and cells are in order with valid references, a text
# cell is an inline string (or a valid shared string), no cell holds a formula, every style index exists, and the
# worksheet elements are in the order of the schema. Returns the problems found (none: an empty list).
function Test-Package([string]$path) {
    $problems = New-Object Collections.ArrayList
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $xml = @{}
        $names = @($zip.Entries | ForEach-Object { $_.FullName })
        if (@($names | Sort-Object -Unique).Count -ne $names.Count) { [void]$problems.Add('a part name is in the zip twice') }
        foreach ($e in $zip.Entries) {
            $settings = New-Object Xml.XmlReaderSettings
            $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit; $settings.XmlResolver = $null
            $stream = $e.Open()
            try { $d = New-Object Xml.XmlDocument; $d.Load([Xml.XmlReader]::Create($stream, $settings)); $xml[$e.FullName] = $d }
            catch { [void]$problems.Add("$($e.FullName): no well-formed XML: $($_.Exception.Message)") }
            finally { $stream.Dispose() }
        }
        $ns = New-Object Xml.XmlNamespaceManager (New-Object Xml.NameTable)
        $ns.AddNamespace('ct', 'http://schemas.openxmlformats.org/package/2006/content-types')
        $ns.AddNamespace('pr', 'http://schemas.openxmlformats.org/package/2006/relationships')
        $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $types = $xml['[Content_Types].xml']
        if (-not $types) { [void]$problems.Add('no [Content_Types].xml'); return , $problems }
        $defaults = @{}; $overrides = @{}
        foreach ($d in $types.SelectNodes('/ct:Types/ct:Default', $ns)) { $defaults[$d.Extension.ToLowerInvariant()] = $d.ContentType }
        foreach ($o in $types.SelectNodes('/ct:Types/ct:Override', $ns)) {
            $overrides[$o.PartName.TrimStart('/')] = $o.ContentType
            if ($names -notcontains $o.PartName.TrimStart('/')) { [void]$problems.Add("content type for a missing part $($o.PartName)") }
        }
        foreach ($name in $names) {
            if ($name -eq '[Content_Types].xml') { continue }
            $ext = [IO.Path]::GetExtension($name).TrimStart('.').ToLowerInvariant()
            if (-not $overrides.ContainsKey($name) -and -not $defaults.ContainsKey($ext)) { [void]$problems.Add("no content type for $name") }
        }
        # Relationships: unique ids, every internal target exists.
        $rels = @{}
        foreach ($name in @($names | Where-Object { $_ -like '*.rels' })) {
            $folder = ($name -replace '_rels/[^/]*\.rels$', '')
            $map = @{}
            foreach ($rel in $xml[$name].SelectNodes('/pr:Relationships/pr:Relationship', $ns)) {
                if ($map.ContainsKey($rel.Id)) { [void]$problems.Add("$name has the id $($rel.Id) twice") }
                $map[$rel.Id] = $rel
                if ($rel.GetAttribute('TargetMode') -eq 'External') { continue }
                $target = if ($rel.Target.StartsWith('/')) { $rel.Target.TrimStart('/') } else { $folder + $rel.Target }
                if ($names -notcontains $target) { [void]$problems.Add("$name points to a missing part $target") }
            }
            $rels[$name] = $map
        }
        $wbRel = @($rels['_rels/.rels'].Values | Where-Object { $_.Type -like '*/officeDocument' })
        if ($wbRel.Count -ne 1 -or $wbRel[0].Target -ne 'xl/workbook.xml') { [void]$problems.Add('the package does not point to xl/workbook.xml'); return , $problems }
        $wb = $xml['xl/workbook.xml']
        $wbMap = $rels['xl/_rels/workbook.xml.rels']
        $sheetNames = @{}
        $sheetParts = @()
        foreach ($s in $wb.SelectNodes('/m:workbook/m:sheets/m:sheet', $ns)) {
            $sheetName = $s.GetAttribute('name')
            if ($sheetName.Length -lt 1 -or $sheetName.Length -gt 31 -or $sheetName -match "[\[\]:*?/\\]" -or $sheetName -match "^'|'$") { [void]$problems.Add("invalid sheet name '$sheetName'") }
            if ($sheetNames.ContainsKey($sheetName.ToLowerInvariant())) { [void]$problems.Add("sheet name '$sheetName' twice") }
            $sheetNames[$sheetName.ToLowerInvariant()] = $true
            $id = $s.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            if (-not $wbMap.ContainsKey($id) -or $wbMap[$id].Type -notlike '*/worksheet') { [void]$problems.Add("sheet '$sheetName' has no worksheet relationship"); continue }
            $sheetParts += 'xl/' + $wbMap[$id].Target
        }
        $styles = $xml['xl/styles.xml']
        $xfCount = 0
        if ($styles) {
            foreach ($list in @('fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles')) {
                $node = $styles.SelectSingleNode("/m:styleSheet/m:$list", $ns)
                if ($node -and $node.GetAttribute('count') -and [int]$node.GetAttribute('count') -ne $node.ChildNodes.Count) { [void]$problems.Add("styles.xml: $list count is wrong") }
            }
            $xfCount = $styles.SelectNodes('/m:styleSheet/m:cellXfs/m:xf', $ns).Count
            foreach ($xf in $styles.SelectNodes('/m:styleSheet/m:cellXfs/m:xf', $ns)) {
                if ([int]$xf.fontId -ge $styles.SelectNodes('/m:styleSheet/m:fonts/m:font', $ns).Count -or [int]$xf.fillId -ge $styles.SelectNodes('/m:styleSheet/m:fills/m:fill', $ns).Count) { [void]$problems.Add('styles.xml: a cell style points to a missing font or fill') }
            }
        }
        $sharedCount = 0
        if ($xml['xl/sharedStrings.xml']) { $sharedCount = $xml['xl/sharedStrings.xml'].SelectNodes('/m:sst/m:si', $ns).Count }
        $order = @('sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios',
            'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks')
        foreach ($part in $sheetParts) {
            $sheet = $xml[$part]
            $last = -1
            foreach ($child in $sheet.DocumentElement.ChildNodes) {
                if ($child.NodeType -ne 'Element') { continue }
                $at = [array]::IndexOf($order, $child.LocalName)
                if ($at -lt $last) { [void]$problems.Add("${part}: element $($child.LocalName) out of order") }
                if ($at -ge 0) { $last = $at }
            }
            if ($sheet.SelectNodes('//m:f', $ns).Count -gt 0) { [void]$problems.Add("${part}: a cell holds a formula") }
            $rowBefore = 0
            foreach ($row in $sheet.SelectNodes('/m:worksheet/m:sheetData/m:row', $ns)) {
                $rn = [int]$row.GetAttribute('r')
                if ($rn -le $rowBefore -or $rn -gt 1048576) { [void]$problems.Add("${part}: row $rn out of order") }
                $rowBefore = $rn
                $colBefore = 0
                foreach ($c in $row.SelectNodes('m:c', $ns)) {
                    $ref = $c.GetAttribute('r')
                    if ($ref -notmatch '^([A-Z]{1,3})([0-9]+)$' -or [int]$Matches[2] -ne $rn) { [void]$problems.Add("${part}: cell $ref not in row $rn"); continue }
                    $col = 0; foreach ($ch in $Matches[1].ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
                    if ($col -le $colBefore -or $col -gt 16384) { [void]$problems.Add("${part}: cell $ref out of order") }
                    $colBefore = $col
                    $s = $c.GetAttribute('s')
                    if ($s -and [int]$s -ge $xfCount) { [void]$problems.Add("${part}: cell $ref has a missing style $s") }
                    $t = $c.GetAttribute('t')
                    switch ($t) {
                        'inlineStr' { if (-not $c.SelectSingleNode('m:is/m:t', $ns) -or $c.SelectSingleNode('m:v', $ns)) { [void]$problems.Add("${part}: cell $ref is no valid inline string") } }
                        's' { $v = $c.SelectSingleNode('m:v', $ns); if (-not $v -or [int]$v.InnerText -ge $sharedCount) { [void]$problems.Add("${part}: cell $ref points to a missing shared string") } }
                        '' {
                            $v = $c.SelectSingleNode('m:v', $ns)
                            $num = 0.0
                            if ($v -and -not [double]::TryParse($v.InnerText, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$num)) { [void]$problems.Add("${part}: cell $ref holds no number") }
                        }
                        default { [void]$problems.Add("${part}: cell $ref has the type $t") }
                    }
                }
            }
            $sheetRels = $part -replace '^(.*)/([^/]+)$', '$1/_rels/$2.rels'
            foreach ($h in $sheet.SelectNodes('/m:worksheet/m:hyperlinks/m:hyperlink', $ns)) {
                $id = $h.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
                if (-not $rels.ContainsKey($sheetRels) -or -not $rels[$sheetRels].ContainsKey($id) -or $rels[$sheetRels][$id].GetAttribute('TargetMode') -ne 'External') { [void]$problems.Add("${part}: hyperlink $id has no external target") }
            }
        }
    } finally { $zip.Dispose() }
    return , $problems
}

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', 'TS17-PRO'))
$xlsx = Join-Path $w 'rapport.xlsx'

# ---- XLS-01: the five tabs, read back by the read script
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
Test-That 'XLS-01 excel writes the file' ($r.code -eq 0 -and [IO.File]::Exists($xlsx)) (Show $r)
$text = Get-Text $xlsx
$tabs = @([regex]::Matches($text, '=== Blad \d+: (.+?) ===') | ForEach-Object { $_.Groups[1].Value }) -join '|'
Test-That 'XLS-01 the file has the tabs Overzicht, Posten, Meer- en minprijzen, Facturen, Fouten' ($tabs -eq 'Overzicht|Posten|Meer- en minprijzen|Facturen|Fouten') $text
$problems = Test-Package $xlsx
Test-That 'AC6 an empty report passes the strict package check' ($problems.Count -eq 0) ($problems -join '; ')

# ---- made-up data: an Offerte, a Vordering, a Factuur, a Fout and a Correctie
$fpO = 'a1' * 32; $fpV1 = 'b1' * 32; $fpF1 = 'c1' * 32; $fpD = 'd1' * 32
$kopieO = Join-Path $w 'Offertes\offerte-a.pdf'
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpO, '-Kopie', $kopieO, '-Datum', '2026-01-10'))
# A relative copy path is taken from the work folder.
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpV1, '-Kopie', 'Vorderingen\vordering-1.pdf', '-Datum', '2026-03-01'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpF1, '-Kopie', 'Facturen\factuur-1.pdf', '-Datum', '2026-03-05'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpD, '-Kopie', 'Derden\keuken.pdf', '-Datum', '2026-04-01'))
# Offerte, excl. VAT: 1.000,00 + 333,33 + 120,00 (meerwerk) - 50,00 (minwerk) + 1,00 = 1.404,33; the option of
# 999,99 is Niet meegeteld. A text that looks like a formula, holds XML marks, a control character and _x0041_.
$weird = '=SOM(A1)+1 <b>&"x" _x0041_ ' + [char]1
$weirdJson = '=SOM(A1)+1 <b>&\"x\" _x0041_ \u0001'
$offerte = @"
{ "vingerafdruk": "$fpO",
  "posten": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Sloopwerk", "prijs_cent": 100000, "btw_bp": 600, "voorwaarden": "25% na plaatsing" },
    { "pagina": 1, "nummer": "1.2", "tekst": "Muur", "prijs_cent": 33333, "btw_bp": 600 },
    { "pagina": 2, "nummer": "2.1", "tekst": "Optie dakraam", "prijs_cent": 99999, "btw_bp": 600, "meegeteld": false, "waarom_niet": "optie, vervangen door 2.2" },
    { "pagina": 2, "nummer": "3.1", "tekst": "Extra stopcontact", "prijs_cent": 12000, "btw_bp": 2100, "soort": "meerwerk" },
    { "pagina": 2, "nummer": "3.2", "tekst": "Geen plint", "prijs_cent": 5000, "btw_bp": 600, "soort": "minwerk" },
    { "pagina": 3, "nummer": "4.1", "tekst": "$weirdJson", "prijs_cent": 100, "btw_bp": 600 } ] }
"@
$r = Save-Lezing $offerte
Test-That 'setup: the made-up Offerte is stored' ($r.code -eq 0) (Show $r)
$vordering = @"
{ "vingerafdruk": "$fpV1", "vordering": { "project": "TS17-PRO", "nummer": 1, "datum": "2026-03-01", "regels": [
    { "pagina": 1, "nummer": "1.1", "tekst": "Sloopwerk", "aandeel_bp": 6000, "bedrag_cent": 60000, "btw_bp": 600 },
    { "pagina": 1, "nummer": "9.9", "tekst": "Kraan", "aandeel_bp": 10000, "bedrag_cent": 50000, "btw_bp": 600, "meegeteld": false, "waarom_niet": "niet in het totaal van de Vordering" } ] } }
"@
$r = Save-Lezing $vordering
Test-That 'setup: the made-up Vordering is stored' ($r.code -eq 0) (Show $r)
$waarden = (Invoke-Werkmap 'waarden' @('-Project', 'TS17-PRO')).out | ConvertFrom-Json
function Get-PostId([string]$fp, [string]$nummer) { return [string](@(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fp })[0].posten | Where-Object { $_.nummer -eq $nummer })[0].id) }
$sloopRegel = [string](@(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fpV1 })[0].vordering.regels | Where-Object { $_.nummer -eq '1.1' })[0].id)
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $sloopRegel, '-Post', (Get-PostId $fpO '1.1'), '-Door', 'Claude'))
# DB-04: the user's price of Muur is 300,00, so the Offerte is 1.371,00 excl.; VAT 6% of 1.251,00 = 75,06 and 21% of
# 120,00 = 25,20: VAT 100,26, incl. 1.471,26.
[void](Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpO '1.2'), '-Veld', 'prijs_cent', '-Waarde', '30000', '-Reden', 'afspraak op de werf'))
$r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpV1, '-Pagina', '1', '-WatErStaat', '60% van 1.000,00', '-Juist', '50%', '-Bedrag', '10000', '-Waarom', 'te veel aangerekend')
$foutId = [regex]::Match($r.out, 'Fout (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $foutId, '-Afhandeling', 'besproken, ok', '-Door', 'gebruiker'))
# Companies, their roles, the Documents' companies and the Facturen, through the store verbs (TASK-26).
$bouw = [regex]::Match((Invoke-Werkmap 'firma' @('-Naam', 'Bouwbedrijf Test')).out, '(\d+)').Groups[1].Value
$keuken = [regex]::Match((Invoke-Werkmap 'firma' @('-Naam', 'Keukenzaak Test')).out, '(\d+)').Groups[1].Value
$db = Join-Path $w 'assistent.db'
function Invoke-Db([string]$sql) { return ($sql | & $env:ASSISTENT_SQLITE3 -batch $db) }
$stored = @(
    (Invoke-Werkmap 'rol' @('-Project', 'TS17-PRO', '-Firma', $bouw, '-Rol', 'eigen bedrijf')),
    (Invoke-Werkmap 'rol' @('-Project', 'TS17-PRO', '-Firma', $keuken, '-Rol', 'derde')),
    (Invoke-Werkmap 'documentfirma' @('-Vingerafdruk', $fpV1, '-Firma', $bouw)),
    (Invoke-Werkmap 'documentfirma' @('-Vingerafdruk', $fpF1, '-Firma', $bouw)),
    (Invoke-Werkmap 'documentfirma' @('-Vingerafdruk', $fpD, '-Firma', $keuken)),
    (Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF1, '-Nummer', 'F-001', '-Vordering', '1', '-Bedrag', '60000', '-Btw', '3600')),
    (Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpD, '-Nummer', 'K-77', '-Bedrag', '200000', '-Btw', '42000', '-TeltMee', 'nee')))
Test-That 'setup: the companies, roles and Facturen are stored' (@($stored | Where-Object { $_.code -ne 0 }).Count -eq 0) (($stored | ForEach-Object { Show $_ }) -join ' / ')

# The rows of a table tab as the read script sees them: the row whose column A holds $first is the header.
function Get-Rows($cells, [string]$blad, [string]$first) {
    $byRow = @{}
    foreach ($key in $cells.Keys) {
        if (-not $key.StartsWith("$blad!")) { continue }
        $c = $cells[$key]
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
# The hyperlinks of one sheet (1 = Overzicht): cell -> target.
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

$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
Test-That 'XLS-01 excel writes the report of the made-up Project' ($r.code -eq 0) (Show $r)
$cells = Read-Cells $xlsx
$posten = Get-Rows $cells 'Posten' 'Document'
$sloop = @($posten | Where-Object { $_['Tekst'] -eq 'Sloopwerk' })[0]
$postLinks = Get-Links $xlsx 2
Test-That 'XLS-01 a Post row names its source Document and links to its copy' ($sloop['Document'] -eq 'offerte-a.pdf' -and $postLinks["A$($sloop.rij)"] -eq (New-Object Uri $kopieO).AbsoluteUri) "$($sloop | ConvertTo-Json -Compress) $($postLinks | ConvertTo-Json -Compress)"
$unlinked = @($posten | Where-Object { -not $postLinks.ContainsKey("A$($_.rij)") })
Test-That 'XLS-01 every row of Posten links to its source Document' ($posten.Count -ge 7 -and $unlinked.Count -eq 0) "$($posten.Count) rows; without a link: $(($unlinked | ForEach-Object { $_.rij }) -join ',')"
$fRows = Get-Rows $cells 'Fouten' 'Nr'
$foutLinks = Get-Links $xlsx 5
$fVord = @($fRows | Where-Object { $_['Document'] -eq 'vordering-1.pdf' })
Test-That 'XLS-01 Fouten shows the Afhandeling from the database, linked to its Document (and, TASK-110.20, the question for the option-word Post Optie dakraam, level Vraag)' ($fRows.Count -eq 2 -and @($fRows | Where-Object { $_['Zekerheid'] -eq 'Vraag' -and $_['Wat er staat'] -match 'Optie dakraam' }).Count -eq 1 -and $fVord.Count -eq 1 -and $fVord[0]['Afhandeling'] -eq 'Antwoord van de gebruiker: besproken, ok' -and $fVord[0]['Document'] -eq 'vordering-1.pdf' -and $foutLinks["B$($fVord[0].rij)"] -eq (New-Object Uri (Join-Path $w 'Vorderingen\vordering-1.pdf')).AbsoluteUri) "$($fRows | ConvertTo-Json -Compress)"
$mmRows = Get-Rows $cells 'Meer- en minprijzen' 'Document'
$mmLinks = Get-Links $xlsx 3
Test-That 'XLS-01 every row of Meer- en minprijzen links to its source Document' ($mmRows.Count -ge 1 -and @($mmRows | Where-Object { -not $mmLinks.ContainsKey("A$($_.rij)") }).Count -eq 0) "$($mmRows | ConvertTo-Json -Compress)"
$weirdRow = @($posten | Where-Object { $_['Nummer'] -eq '4.1' })[0]
Test-That 'AC6 a text with XML marks, _x0041_ and a control character reads back as text, without the control character' ($weirdRow['Tekst'] -eq $weird.Substring(0, $weird.Length - 1)) "[$($weirdRow['Tekst'])]"
Test-That 'AC6 a text that starts with = is stored as text, never as a formula' ($cells["Posten!D$($weirdRow.rij)"].soort -eq 'tekst' -and -not $cells["Posten!D$($weirdRow.rij)"].formule) "$($cells["Posten!D$($weirdRow.rij)"] | ConvertTo-Json -Compress)"
Test-That 'XLS-01 amounts are numbers with 2 decimals from whole cents' ($cells["Posten!F$($sloop.rij)"].soort -eq 'getal' -and $cells["Posten!F$($sloop.rij)"].waarde -eq '1000.00') "$($cells["Posten!F$($sloop.rij)"] | ConvertTo-Json -Compress)"

# XLS-01: a rebuild gives the same file, byte for byte; a decision in the database shows in the next file.
$first = [IO.File]::ReadAllBytes($xlsx)
[void](Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx))
$second = [IO.File]::ReadAllBytes($xlsx)
Test-That 'XLS-01 a rebuild gives the same file, byte for byte' ([Convert]::ToBase64String($first) -eq [Convert]::ToBase64String($second)) "$($first.Length) vs $($second.Length) bytes"
[void](Invoke-Db "UPDATE fouten SET afhandeling = NULL WHERE id = $foutId;")  # TASK-89: a close never overwrites one, so the test reopens the row first
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $foutId, '-Afhandeling', 'terugbetaald', '-Door', 'gebruiker'))
[void](Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx))
$fRows = Get-Rows (Read-Cells $xlsx) 'Fouten' 'Nr'
Test-That 'XLS-01 a changed Afhandeling shows in the rebuilt file' (@($fRows | Where-Object { $_['Document'] -eq 'vordering-1.pdf' })[0]['Afhandeling'] -eq 'Antwoord van de gebruiker: terugbetaald') "$($fRows | ConvertTo-Json -Compress)"

# ---- XLS-02: Facturen, one row per Vordering with its Factuur, Van and telt mee; Posten has Voorwaarden
$cells = Read-Cells $xlsx
$fac = Get-Rows $cells 'Facturen' 'Vordering'
$v1 = @($fac | Where-Object { $_['Vordering'] -eq 'Vordering 1' })
Test-That 'XLS-02 Facturen has one row for Vordering 1, with its Factuur' ($v1.Count -eq 1 -and $v1[0]['Factuur'] -eq 'F-001' -and $v1[0]['Factuur excl. btw'] -eq '600.00' -and $v1[0]['Factuur btw'] -eq '36.00') "$($fac | ConvertTo-Json -Compress)"
Test-That 'XLS-02 Facturen: Van names the company and its role, telt mee is ja' ($v1[0]['Van'] -eq 'Bouwbedrijf Test (eigen bedrijf)' -and $v1[0]['Telt mee'] -eq 'ja') "$($v1 | ConvertTo-Json -Compress)"
# Vordering 1 counts 600,00 (Sloopwerk); Kraan (500,00) is Niet meegeteld: excl. 600,00, VAT 36,00, incl. 636,00.
Test-That 'XLS-02 Facturen: the Vordering amounts leave a Niet meegeteld line out' ($v1[0]['Excl. btw'] -eq '600.00' -and $v1[0]['Btw'] -eq '36.00' -and $v1[0]['Incl. btw'] -eq '636.00') "$($v1 | ConvertTo-Json -Compress)"
$derde = @($fac | Where-Object { $_['Factuur'] -eq 'K-77' })
Test-That 'XLS-02 Facturen: a Factuur of a Derde without Vordering has its own row, telt mee nee' ($derde.Count -eq 1 -and $derde[0]['Van'] -eq 'Keukenzaak Test (derde)' -and $derde[0]['Telt mee'] -eq 'nee') "$($derde | ConvertTo-Json -Compress)"
$posten = Get-Rows $cells 'Posten' 'Document'
Test-That 'XLS-02 Posten has a Voorwaarden column with the stored Voorwaarde' (@($posten | Where-Object { $_['Tekst'] -eq 'Sloopwerk' -and $_['Voorwaarden'] -eq '25% na plaatsing' }).Count -eq 1) "$($posten | ConvertTo-Json -Compress)"
$ov = @{}; foreach ($key in $cells.Keys) { if ($key -like 'Overzicht!*') { $ov[$key.Substring(10)] = $cells[$key].waarde } }
$facRow = @($ov.Keys | Where-Object { $ov[$_] -eq 'Facturen die meetellen' })[0] -replace '^A', ''
Test-That 'XLS-02 Overzicht adds up only the Facturen that count' ($ov["B$facRow"] -eq '600.00' -and $ov["C$facRow"] -eq '36.00') "row $facRow"

# ---- XLS-04, EXP-06, DB-04: a Niet meegeteld line is grey, NIET MEEGETELD with its reason, in no total
# The font colour of one cell, from the package (grey: FF808080).
function Get-FontColor([string]$path, [int]$sheet, [string]$ref) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $read = { param($name) $sr = New-Object IO.StreamReader ($zip.GetEntry($name).Open()); try { [xml]$sr.ReadToEnd() } finally { $sr.Dispose() } }
        $sx = & $read "xl/worksheets/sheet$sheet.xml"; $st = & $read 'xl/styles.xml'
        $cell = @($sx.worksheet.sheetData.row | ForEach-Object { $_.c } | Where-Object { $_.r -eq $ref })[0]
        if (-not $cell) { return 'no cell' }
        $xf = @($st.styleSheet.cellXfs.xf)[[int]$cell.s]
        $font = @($st.styleSheet.fonts.font)[[int]$xf.fontId]
        if ($font.color) { return $font.color.rgb }
        return ''
    } finally { $zip.Dispose() }
}
$option = @($posten | Where-Object { $_['Tekst'] -eq 'Optie dakraam' })[0]
Test-That 'XLS-04 a Niet meegeteld Post shows NIET MEEGETELD with its reason in Waarom' ($option['Meegeteld'] -eq 'NIET MEEGETELD' -and $option['Waarom'] -eq 'optie, vervangen door 2.2') "$($option | ConvertTo-Json -Compress)"
$greyCells = @('A', 'D', 'F', 'N', 'O' | ForEach-Object { Get-FontColor $xlsx 2 "$_$($option.rij)" })
Test-That 'XLS-04 a Niet meegeteld Post is grey' (@($greyCells | Where-Object { $_ -ne 'FF808080' }).Count -eq 0) ($greyCells -join ',')
Test-That 'XLS-04 a counted Post is not grey' ((Get-FontColor $xlsx 2 "D$(@($posten | Where-Object { $_['Tekst'] -eq 'Sloopwerk' })[0].rij)") -ne 'FF808080')
$kraan = @($posten | Where-Object { $_['Tekst'] -eq 'Kraan' })[0]
Test-That 'XLS-04 a Niet meegeteld Vorderingsregel is listed on Posten too, grey, with its reason' ($kraan['Meegeteld'] -eq 'NIET MEEGETELD' -and $kraan['Waarom'] -eq 'niet in het totaal van de Vordering' -and (Get-FontColor $xlsx 2 "D$($kraan.rij)") -eq 'FF808080') "$($kraan | ConvertTo-Json -Compress)"
$countLines = @($ov.Values | Where-Object { $_ -match 'regels niet meegeteld, zie Posten' })
Test-That 'XLS-04 Overzicht has one line with the count of Niet meegeteld lines' ($countLines.Count -eq 1 -and $countLines[0] -eq '2 regels niet meegeteld, zie Posten') ($countLines -join ' | ')
# The Offerte, excl. VAT: 1.000,00 + 300,00 (the user's price) + 120,00 - 50,00 + 1,00 = 1.371,00, without the option
# (999,99); VAT 75,06 + 25,20 = 100,26; incl. 1.471,26.
$offRow = @($ov.Keys | Where-Object { $_ -like 'A*' -and $ov[$_] -eq 'offerte-a.pdf' })[0] -replace '^A', ''
Test-That 'XLS-04, DB-04 the Offerte total on Overzicht leaves the option out and takes the user''s price' ($ov["B$offRow"] -eq '1371.00' -and $ov["C$offRow"] -eq '100.26' -and $ov["D$offRow"] -eq '1471.26') "B=$($ov["B$offRow"]) C=$($ov["C$offRow"]) D=$($ov["D$offRow"])"
$totRow = @($ov.Keys | Where-Object { $ov[$_] -eq 'Totaal Vorderingen' })[0] -replace '^A', ''
Test-That 'XLS-04 Totaal Vorderingen leaves the Niet meegeteld Vorderingsregel out' ($ov["B$totRow"] -eq '600.00' -and $ov["D$totRow"] -eq '636.00') "B=$($ov["B$totRow"]) D=$($ov["D$totRow"])"
$muur = @($posten | Where-Object { $_['Tekst'] -eq 'Muur' })[0]
Test-That 'DB-04 Posten shows the user''s price and its source: gebruiker with the date' ($muur['Prijs excl. btw'] -eq '300.00' -and $muur['Bron'] -match '^gebruiker, \d{4}-\d{2}-\d{2} \(prijs_cent; Document: 333,33\)$') "$($muur | ConvertTo-Json -Compress)"

# ---- Meer- en minprijzen: a newer Meetstaat line that counts as Sloopwerk raises it from 1.000,00 to 1.100,00
$fpM = 'e1' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpM, '-Kopie', 'Offertes\meetstaat.pdf', '-Datum', '2026-05-01'))
# Its minwerk line "Muur kleiner" (20,00) counts as Muur: from the user's 300,00 to 280,00.
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpM`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 110000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"1.2b`", `"tekst`": `"Muur kleiner`", `"prijs_cent`": 2000, `"btw_bp`": 600, `"soort`": `"minwerk`" } ] }"
Test-That 'setup: the made-up Meetstaat is stored' ($r.code -eq 0) (Show $r)
$waarden = (Invoke-Werkmap 'waarden' @('-Project', 'TS17-PRO')).out | ConvertFrom-Json
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpM '1.1'), '-Post', (Get-PostId $fpO '1.1'), '-Door', 'Claude'))
[void](Invoke-Werkmap 'koppel' @('-Tabel', 'posten', '-Rij', (Get-PostId $fpM '1.2b'), '-Post', (Get-PostId $fpO '1.2'), '-Door', 'Claude'))
# Vordering 2, without a Factuur yet: Facturen shows it with Van from its own Document.
$fpV2 = 'b2' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpV2, '-Kopie', 'Vorderingen\vordering-2.pdf', '-Datum', '2026-06-01'))
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV2`", `"vordering`": { `"project`": `"TS17-PRO`", `"nummer`": 2, `"regels`": [ { `"pagina`": 1, `"nummer`": `"8.1`", `"tekst`": `"Opruimen werf`", `"bedrag_cent`": 25000, `"btw_bp`": 600 } ] } }"
Test-That 'setup: the made-up Vordering 2 is stored' ($r.code -eq 0) (Show $r)
[void](Invoke-Werkmap 'documentfirma' @('-Vingerafdruk', $fpV2, '-Firma', $bouw))
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
$cells = Read-Cells $xlsx
$mm = @((Get-Rows $cells 'Meer- en minprijzen' 'Document') | Where-Object { $_['Post'] -eq 'Sloopwerk' })
Test-That 'Meer- en minprijzen: the Offerte amount against the newest line that counts as the Post' ($mm.Count -eq 1 -and $mm[0]['Offerte'] -eq '1000.00' -and $mm[0]['Eindstand'] -eq '1100.00' -and $mm[0]['Verschil'] -eq '100.00' -and $mm[0]['Type'] -eq 'Meer' -and $mm[0]['Eindstand uit'] -eq 'meetstaat.pdf') "$($mm | ConvertTo-Json -Compress)"
$mmAll = Get-Rows $cells 'Meer- en minprijzen' 'Document'
Test-That 'Meer- en minprijzen: meerwerk and minwerk of their own' (@($mmAll | Where-Object { $_['Post'] -eq 'Extra stopcontact' -and $_['Type'] -eq 'Meer' -and $_['Verschil'] -eq '120.00' }).Count -eq 1 -and
    @($mmAll | Where-Object { $_['Post'] -eq 'Geen plint' -and $_['Type'] -eq 'Min' -and $_['Verschil'] -eq '-50.00' }).Count -eq 1) "$($mmAll | ConvertTo-Json -Compress)"
$muurMm = @($mmAll | Where-Object { $_['Post'] -eq 'Muur' })
Test-That 'Meer- en minprijzen: a linked minwerk line lowers the Post, from the user''s price (DB-04)' ($muurMm.Count -eq 1 -and $muurMm[0]['Offerte'] -eq '300.00' -and $muurMm[0]['Eindstand'] -eq '280.00' -and $muurMm[0]['Verschil'] -eq '-20.00' -and $muurMm[0]['Type'] -eq 'Min' -and $muurMm[0]['Eindstand uit'] -eq 'meetstaat.pdf') "$($muurMm | ConvertTo-Json -Compress)"
Test-That 'Meer- en minprijzen: an unchanged Post has no row' (@($mmAll | Where-Object { $_['Nummer'] -eq '4.1' }).Count -eq 0)
$v2 = @((Get-Rows $cells 'Facturen' 'Vordering') | Where-Object { $_['Vordering'] -eq 'Vordering 2' })
Test-That 'XLS-02 a Vordering without a Factuur has its row, with Van from its own Document' ($v2.Count -eq 1 -and $v2[0]['Van'] -eq 'Bouwbedrijf Test (eigen bedrijf)' -and -not $v2[0]['Factuur'] -and -not $v2[0]['Telt mee'] -and $v2[0]['Excl. btw'] -eq '250.00') "$($v2 | ConvertTo-Json -Compress)"
$linked = @((Get-Rows $cells 'Posten' 'Document') | Where-Object { $_['Document'] -eq 'meetstaat.pdf' })[0]
Test-That 'Posten: a line that counts as another Post names that Post' ($linked['Telt als Post'] -eq '1.1 Sloopwerk (offerte-a.pdf)') "$($linked | ConvertTo-Json -Compress)"

# ---- XLS-05: a failed check shows at the top of Overzicht
$text = Get-Text $xlsx
Test-That 'XLS-05 with every check passed, Overzicht says so at the top' ($text -match 'A2 = "CONTROLE NIET VOLLEDIG' -and $text -match 'A3 = "Controle: geen problemen gevonden\."') $text
$fpG = 'f1' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpG, '-Kopie', 'Offertes\schilder.pdf'))
# 80,00 + 30,00 = 110,00, but the page says 120,00: a gap of 10,00, stored on purpose with the mark telt niet op.
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpG`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Schilderwerk`", `"prijs_cent`": 8000, `"btw_bp`": 600 }, { `"pagina`": 1, `"nummer`": `"7.2`", `"tekst`": `"Behang`", `"prijs_cent`": 3000, `"btw_bp`": 600 } ], `"totalen`": [ { `"pagina`": 1, `"label`": `"Totaal`", `"gedrukt_cent`": 12000 } ] }" @('-TeltNietOp')
Test-That 'setup: a Document that does not add up is stored with the mark' ($r.code -eq 0) (Show $r)
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
Test-That 'XLS-05 the report is still written when the check fails, and says so' ($r.code -eq 0 -and $r.out -match 'de controle vond 1 probleem' -and $r.out -match 'bovenaan Overzicht') (Show $r)
$cells = Read-Cells $xlsx
$check = (Invoke-Werkmap 'controle' @('-Project', 'TS17-PRO')).out -split "`r?`n" | Where-Object { $_ -match 'telt niet op' }
Test-That 'XLS-05 a failed check shows at the top of Overzicht, with the same line as controle' ($cells['Overzicht!A2'].waarde -match '^CONTROLE NIET VOLLEDIG' -and $cells['Overzicht!A3'].waarde -match '^CONTROLE MISLUKT: 1 ' -and $cells['Overzicht!A4'].waarde -eq $check -and $cells['Overzicht!A4'].waarde -match 'verschil 1000\b') "A2=$($cells['Overzicht!A2'].waarde) A3=$($cells['Overzicht!A3'].waarde) A4=$($cells['Overzicht!A4'].waarde) controle=$check"
Test-That 'XLS-05 the failure lines are red' ((Get-FontColor $xlsx 1 'A3') -eq 'FFC00000' -and (Get-FontColor $xlsx 1 'A4') -eq 'FFC00000')

# ---- XLS-03: with the file open, excel returns bezet and writes nothing
[void](Invoke-Db "UPDATE fouten SET afhandeling = NULL WHERE id = $foutId;")  # TASK-89: a close never overwrites one, so the test reopens the row first
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $foutId, '-Afhandeling', 'nog te bespreken', '-Door', 'gebruiker'))
$before = [IO.File]::ReadAllBytes($xlsx)
$open = [IO.File]::Open($xlsx, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
try { $r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx) } finally { $open.Dispose() }
$after = [IO.File]::ReadAllBytes($xlsx)
Test-That 'XLS-03 with the file open, excel returns bezet and asks to close it' ($r.code -eq 1 -and $r.out -match '^Bezet: ' -and $r.out -match 'Sluit het bestand') (Show $r)
Test-That 'XLS-03 with the file open, the file stays as it was' ([Convert]::ToBase64String($before) -eq [Convert]::ToBase64String($after))
Test-That 'XLS-03 with the file open, no temp file is left' (@([IO.Directory]::GetFiles($w) | Where-Object { $_ -match '\.tmp$' }).Count -eq 0) (([IO.Directory]::GetFiles($w)) -join ', ')
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
Test-That 'XLS-03 after the file is closed, excel writes it with the change' ($r.code -eq 0 -and (Get-Rows (Read-Cells $xlsx) 'Fouten' 'Nr')[0]['Afhandeling'] -eq 'Antwoord van de gebruiker: nog te bespreken') (Show $r)
Test-That 'XLS-03 a written file leaves no temp file' (@([IO.Directory]::GetFiles($w) | Where-Object { $_ -match '\.tmp$' }).Count -eq 0) (([IO.Directory]::GetFiles($w)) -join ', ')
# A read-only file is not open: it is no "bezet", but a refusal that names the reason; it stays as it was.
[void](Invoke-Db "UPDATE fouten SET afhandeling = NULL WHERE id = $foutId;")  # TASK-89: a close never overwrites one, so the test reopens the row first
[void](Invoke-Werkmap 'afhandeling' @('-Fout', $foutId, '-Afhandeling', 'na de werf', '-Door', 'gebruiker'))
[IO.File]::SetAttributes($xlsx, [IO.FileAttributes]::ReadOnly)
$before = [IO.File]::ReadAllBytes($xlsx)
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
$after = [IO.File]::ReadAllBytes($xlsx)
[IO.File]::SetAttributes($xlsx, [IO.FileAttributes]::Normal)
Test-That 'XLS-03 a read-only file is refused with its reason, not as bezet, and stays as it was' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .* kon ik niet schrijven' -and [Convert]::ToBase64String($before) -eq [Convert]::ToBase64String($after)) (Show $r)
Test-That 'XLS-03 a refused write leaves no temp file' (@([IO.Directory]::GetFiles($w) | Where-Object { $_ -match '\.tmp$' }).Count -eq 0) (([IO.Directory]::GetFiles($w)) -join ', ')

# ---- the path of the file
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO')
Test-That 'excel without -Bestand writes Rapport <Projectcode>.xlsx in the work folder' ($r.code -eq 0 -and [IO.File]::Exists((Join-Path $w 'Rapport TS17-PRO.xlsx'))) (Show $r)
foreach ($bad in @('rapport.xlsx', (Join-Path $w 'rapport.txt'), (Join-Path $w 'geen-map\rapport.xlsx'))) {
    $r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $bad)
    Test-That "excel refuses the path '$([IO.Path]::GetFileName($bad))' that is no full .xlsx path in an existing folder" ($r.code -eq 1 -and $r.out -match '^Niet gedaan') (Show $r)
}
$r = Invoke-Werkmap 'excel' @('-Project', 'XX99-NIE', '-Bestand', $xlsx)
Test-That 'excel refuses an unknown Project' ($r.code -eq 1 -and $r.out -match 'geen Project') (Show $r)
# Only inside the work folder, never through a link, and only over a report of our own.
$outside = Join-Path $base 'buiten.xlsx'
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $outside)
Test-That 'excel refuses a path outside the work folder' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*buiten de werkmap' -and -not [IO.File]::Exists($outside)) (Show $r)
$elsewhere = Join-Path $base 'elders'
[void][IO.Directory]::CreateDirectory($elsewhere)
[void](New-Item -ItemType Junction -Path (Join-Path $w 'koppeling') -Target $elsewhere)
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', (Join-Path $w 'koppeling\rapport.xlsx'))
Test-That 'excel refuses a path through a link' ($r.code -eq 1 -and $r.out -match 'koppeling naar een andere map' -and -not [IO.File]::Exists((Join-Path $elsewhere 'rapport.xlsx'))) (Show $r)
[IO.Directory]::Delete((Join-Path $w 'koppeling'))
$own = Join-Path $w 'eigen werk.xlsx'
[IO.File]::WriteAllText($own, 'een eigen bestand van de gebruiker')
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $own)
Test-That 'excel does not overwrite an .xlsx that is no report of ours' ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*geen rapport' -and [IO.File]::ReadAllText($own) -eq 'een eigen bestand van de gebruiker') (Show $r)
# A real workbook with another creator is not ours either.
$other = Join-Path $w 'ander.xlsx'
[IO.File]::Copy($xlsx, $other)
$zip = [IO.Compression.ZipFile]::Open($other, [IO.Compression.ZipArchiveMode]::Update)
$e = $zip.GetEntry('docProps/core.xml'); $sr = New-Object IO.StreamReader ($e.Open()); $body = $sr.ReadToEnd(); $sr.Dispose(); $e.Delete()
$sw = New-Object IO.StreamWriter ($zip.CreateEntry('docProps/core.xml').Open()); $sw.Write($body.Replace('Renovatie-assistent', 'Iemand anders')); $sw.Dispose()
$zip.Dispose()
$otherBytes = [IO.File]::ReadAllBytes($other)
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $other)
Test-That 'excel does not overwrite a workbook made by someone else' ($r.code -eq 1 -and $r.out -match 'geen rapport' -and [Convert]::ToBase64String($otherBytes) -eq [Convert]::ToBase64String([IO.File]::ReadAllBytes($other))) (Show $r)
# TASK-66: the size of core.xml is what the zip really holds, not what its header says. Here the creator is ours, but the part
# is 2 MB and the header of the zip says 500 bytes: it is no report of ours, and the file stays as it was.
$big = Join-Path $w 'groot.xlsx'
[IO.File]::Copy($xlsx, $big)
$zip = [IO.Compression.ZipFile]::Open($big, [IO.Compression.ZipArchiveMode]::Update)
$zip.GetEntry('docProps/core.xml').Delete()
$sw = New-Object IO.StreamWriter ($zip.CreateEntry('docProps/core.xml').Open())
$sw.Write('<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Renovatie-assistent</dc:creator><!--' + ('x' * 2097152) + '--></cp:coreProperties>')
$sw.Dispose(); $zip.Dispose()
$bigBytes = [IO.File]::ReadAllBytes($big)
$patched = 0
for ($i = 0; $i -lt $bigBytes.Length - 63; $i++) {
    if ($bigBytes[$i] -eq 0x50 -and $bigBytes[$i + 1] -eq 0x4b -and $bigBytes[$i + 2] -eq 1 -and $bigBytes[$i + 3] -eq 2 -and [Text.Encoding]::ASCII.GetString($bigBytes, $i + 46, 17) -ceq 'docProps/core.xml') {
        $bigBytes[$i + 24] = 0xF4; $bigBytes[$i + 25] = 0x01; $bigBytes[$i + 26] = 0; $bigBytes[$i + 27] = 0; $patched++
    }
}
[IO.File]::WriteAllBytes($big, $bigBytes)
$zip = [IO.Compression.ZipFile]::OpenRead($big); $headerSize = $zip.GetEntry('docProps/core.xml').Length; $zip.Dispose()
Test-That 'TASK-66 setup: core.xml of ours, 2 MB, with a header that says 500 bytes' ($patched -eq 1 -and $headerSize -eq 500) "patched=$patched header=$headerSize"
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $big)
Test-That 'TASK-66 XLS-01 a part of 2 MB behind a header that says 500 bytes is no report of ours: not overwritten' ($r.code -eq 1 -and $r.out -match 'geen rapport' -and [Convert]::ToBase64String($bigBytes) -eq [Convert]::ToBase64String([IO.File]::ReadAllBytes($big))) (Show $r)
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
Test-That 'excel rebuilds a report of its own' ($r.code -eq 0) (Show $r)

# ---- source links: only to a copy inside the work folder, of a known document type
foreach ($bad in @('C:\Windows\System32\cmd.exe', (Join-Path $w 'Offertes\script.hta'), '\\server\deel\offerte.pdf', (Join-Path $base 'buiten.pdf'))) {
    $r = Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', ('9' * 64), '-Kopie', $bad)
    Test-That "document refuses the copy path '$bad'" ($r.code -eq 1 -and $r.out -match '^Niet gedaan: .*kopie') (Show $r)
}
$r = Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', ('9' * 64), '-Kopie', (Join-Path $w 'Offertes\goed.PDF'))
Test-That 'document takes a copy inside the work folder of a known type' ($r.code -eq 0) (Show $r)
# Older rows may hold any path: they get no link, and one odd path never stops the report.
$odd = @(@('8a', 'C:\Windows\System32\cmd.exe', 'cmd.exe'), @('8b', (Join-Path $w 'Offertes\script.hta'), 'script.hta'), @('8c', '\\server\deel\offerte.pdf', 'offerte.pdf'),
    @('8d', (Join-Path $w 'Offertes\a|b.pdf'), 'a|b.pdf'), @('8e', '\Offertes\wortel.pdf', 'wortel.pdf'))
foreach ($o in $odd) {
    $fpOdd = $o[0] * 32
    [void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpOdd))
    [void](Invoke-Db "UPDATE documenten SET kopie_pad = '$($o[1])' WHERE vingerafdruk = '$fpOdd';")
    [void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpOdd, '-WatErStaat', "pad $($o[0])", '-Waarom', 'test van de koppeling'))
}
$r = Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx)
Test-That 'excel writes the report with odd copy paths in the database' ($r.code -eq 0) (Show $r)
$fRows = Get-Rows (Read-Cells $xlsx) 'Fouten' 'Nr'
$foutLinks = Get-Links $xlsx 5
foreach ($o in $odd) {
    $row = @($fRows | Where-Object { $_['Wat er staat'] -eq "pad $($o[0])" })[0]
    Test-That "a copy path '$($o[1])' shows its name without a link" ($row['Document'] -eq $o[2] -and -not $foutLinks.ContainsKey("B$($row.rij)")) "$($row | ConvertTo-Json -Compress) link=$($foutLinks["B$($row.rij)"])"
}
$pdfRow = @($fRows | Where-Object { $_['Document'] -eq 'vordering-1.pdf' })[0]
Test-That 'a .pdf copy inside the work folder keeps its link' ($foutLinks.ContainsKey("B$($pdfRow.rij)"))

# ---- text: non-ASCII letters, chained _xHHHH_ escapes; the script itself is ASCII only
$fpT = '7a' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $fpT, '-Kopie', 'Offertes\tekst.pdf'))
$letters = 'ge' + [char]0xEF + 'soleerd ' + [char]0xBE + [char]0xBF + ' _x0041_x0042_'
$bs = [string][char]92
$r = Save-Lezing ('{ "vingerafdruk": "' + $fpT + '", "posten": [ { "pagina": 1, "nummer": "5.1", "tekst": "ge' + $bs + 'u00efsoleerd ' + $bs + 'u00be' + $bs +
    'u00bf _x0041_x0042_", "prijs_cent": 100, "btw_bp": 600 } ] }')
Test-That 'setup: a line with non-ASCII letters is stored' ($r.code -eq 0) (Show $r)
[void](Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx))
$tRow = @((Get-Rows (Read-Cells $xlsx) 'Posten' 'Document') | Where-Object { $_['Nummer'] -eq '5.1' })[0]
Test-That 'a text with an i with diaeresis, 3/4, an inverted ? and chained _xHHHH_ reads back unchanged' ($tRow['Tekst'] -eq $letters) "[$($tRow['Tekst'])]"
$nonAscii = @([IO.File]::ReadAllBytes($Script) | Where-Object { $_ -gt 127 }).Count
Test-That 'the script is ASCII only, so PowerShell 5.1 reads it the same on every code page' ($nonAscii -eq 0) "$nonAscii bytes above 127"

# ---- totals of Facturen: an empty amount leaves the total empty; a Vervangen Factuur is left out
$fpF2 = '6a' * 32; $fpF3 = '6b' * 32; $fpF4 = '6c' * 32
foreach ($x in @(@($fpF2, 'oud'), @($fpF3, 'nieuw'), @($fpF4, 'leeg'))) { [void](Invoke-Werkmap 'document' @('-Project', 'TS17-PRO', '-Vingerafdruk', $x[0], '-Kopie', "Facturen\$($x[1]).pdf")) }
[void](Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF2, '-Nummer', 'F-OUD', '-Bedrag', '99900', '-Btw', '9900'))
[void](Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF3, '-Nummer', 'F-NIEUW', '-Bedrag', '10000', '-Btw', '600'))
[void](Invoke-Werkmap 'vervangen' @('-Vingerafdruk', $fpF2, '-Nieuw', $fpF3))
[void](Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx))
$cells = Read-Cells $xlsx
$ov = @{}; foreach ($key in $cells.Keys) { if ($key -like 'Overzicht!*') { $ov[$key.Substring(10)] = $cells[$key].waarde } }
$facRow = @($ov.Keys | Where-Object { $ov[$_] -eq 'Facturen die meetellen' })[0] -replace '^A', ''
# 600,00 (F-001) + 100,00 (F-NIEUW) = 700,00; VAT 36,00 + 6,00 = 42,00; F-OUD is Vervangen.
Test-That 'Facturen die meetellen leaves a Factuur of a Vervangen Document out' ($ov["B$facRow"] -eq '700.00' -and $ov["C$facRow"] -eq '42.00' -and $ov["D$facRow"] -eq '742.00') "B=$($ov["B$facRow"]) C=$($ov["C$facRow"]) D=$($ov["D$facRow"])"
[void](Invoke-Werkmap 'factuur' @('-Vingerafdruk', $fpF4, '-Nummer', 'F-LEEG', '-Bedrag', '5000'))
[void](Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx))
$cells = Read-Cells $xlsx
Test-That 'Facturen die meetellen: an empty VAT leaves the VAT and incl. total empty' ($cells["Overzicht!B$facRow"].waarde -eq '750.00' -and -not $cells.ContainsKey("Overzicht!C$facRow") -and -not $cells.ContainsKey("Overzicht!D$facRow")) "B=$($cells["Overzicht!B$facRow"].waarde) C=$($cells["Overzicht!C$facRow"].waarde)"

# ---- DB-04: a Correctie on a Niet meegeteld Vorderingsregel shows its source
$waarden = (Invoke-Werkmap 'waarden' @('-Project', 'TS17-PRO')).out | ConvertFrom-Json
$kraanId = [string](@(@($waarden.documenten | Where-Object { $_.vingerafdruk -eq $fpV1 })[0].vordering.regels | Where-Object { $_.nummer -eq '9.9' })[0].id)
[void](Invoke-Werkmap 'correctie' @('-Tabel', 'vorderingsregels', '-Rij', $kraanId, '-Veld', 'bedrag_cent', '-Waarde', '45000', '-Reden', 'kraan korter gehuurd'))
[void](Invoke-Werkmap 'excel' @('-Project', 'TS17-PRO', '-Bestand', $xlsx))
$kraan = @((Get-Rows (Read-Cells $xlsx) 'Posten' 'Document') | Where-Object { $_['Tekst'] -eq 'Kraan' })[0]
Test-That 'DB-04 a Niet meegeteld Vorderingsregel shows the user''s amount and its source' ($kraan['Prijs excl. btw'] -eq '450.00' -and $kraan['Bron'] -match '^gebruiker, \d{4}-\d{2}-\d{2} \(bedrag_cent; Document: 500,00\)$') "$($kraan | ConvertTo-Json -Compress)"

# ---- AC6: the full report passes the strict package check; the check itself finds a broken file
$problems = Test-Package $xlsx
Test-That 'AC6 the full report passes the strict package check' ($problems.Count -eq 0) ($problems -join '; ')
Test-That 'AC6 the full report reads back with the read script, every tab' ((Get-Text $xlsx) -match '=== Blad 5: Fouten ===' -and (Get-Text $xlsx) -notmatch 'niet lezen') ''
# A copy with a formula, a sheet name of 32 characters and a cell style that does not exist must fail the check.
$broken = Join-Path $base 'kapot.xlsx'
[IO.File]::Copy($xlsx, $broken)
$zip = [IO.Compression.ZipFile]::Open($broken, [IO.Compression.ZipArchiveMode]::Update)
foreach ($change in @(@('xl/workbook.xml', 'name="Fouten"', ('name="' + ('F' * 32) + '"')), @('xl/worksheets/sheet1.xml', '<c r="A1" s="7"', '<c r="A1" s="99"'), @('xl/worksheets/sheet2.xml', '</row>', '<c r="Z1"><f>1+1</f></c></row>'))) {
    $e = $zip.GetEntry($change[0]); $sr = New-Object IO.StreamReader ($e.Open()); $body = $sr.ReadToEnd(); $sr.Dispose(); $e.Delete()
    $i = $body.IndexOf($change[1]); $body = $body.Substring(0, $i) + $change[2] + $body.Substring($i + $change[1].Length)
    $sw = New-Object IO.StreamWriter ($zip.CreateEntry($change[0]).Open()); $sw.Write($body); $sw.Dispose()
}
$zip.Dispose()
$problems = (Test-Package $broken) -join '; '
Test-That 'AC6 the strict check finds a long sheet name, a missing style and a formula' ($problems -match 'invalid sheet name' -and $problems -match 'missing style 99' -and $problems -match 'formula') $problems

if ($fail -gt 0) { "$fail failed (test folder kept: $base)"; exit 1 }
[void][IO.Directory]::Delete($base, $true)
'all passed'
