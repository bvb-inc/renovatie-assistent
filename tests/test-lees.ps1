# Tests scripts\lees.ps1 (LEE-01, LEE-02, LEE-04, LEE-05, LEE-06): builds made-up Excel and Word files, reads them,
# and checks the text. The check against real files (LEE-03) runs in a private place, because those files hold
# personal data. Windows PowerShell 5.1 compatible; ASCII only (non-ASCII letters are built from char codes).
param([string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\scripts\lees.ps1'), [switch]$Keep)
Add-Type -AssemblyName System.IO.Compression
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('lees-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
$e = [char]0x00E9; $euro = [char]0x20AC
$fail = 0
function Test-That([string]$name, [bool]$ok) { if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name" } }

function New-Zip([string]$path, [hashtable]$entries) {
    $fs = [IO.File]::Create($path)
    $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
    foreach ($k in $entries.Keys) {
        $w = New-Object IO.StreamWriter($zip.CreateEntry($k).Open(), (New-Object Text.UTF8Encoding $false))
        $w.Write($entries[$k]); $w.Close()
    }
    $zip.Dispose(); $fs.Close()
}

function Invoke-Lees([string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Script`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode; lines = @($out -split "`r?`n") }
}

$ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
$rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="x/worksheet" Target="/xl/worksheets/sheet2.xml"/></Relationships>'
$offerte = Join-Path $tmp 'offerte.xlsx'
New-Zip $offerte @{
    '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'
    'xl/workbook.xml' = "<workbook $ns><workbookPr/><sheets><sheet name=`"Offerte`" sheetId=`"1`" r:id=`"rId2`"/>" +
        "<sheet name=`"Geheim`" sheetId=`"2`" state=`"hidden`" r:id=`"rId1`"/></sheets></workbook>"
    'xl/_rels/workbook.xml.rels' = $rels
    'xl/sharedStrings.xml' = "<sst $ns><si><t>Post</t></si><si><t>Omschrijving</t></si>" +
        '<si><r><t>Dak</t></r><r><rPr><b/></rPr><t xml:space="preserve">pannen | "leggen"</t></r><rPh sb="0" eb="1"><t>XX</t></rPh></si>' +
        "<si><t>Caf$e $euro</t></si></sst>"
    'xl/styles.xml' = "<styleSheet $ns><numFmts count=`"1`"><numFmt numFmtId=`"164`" formatCode=`"dd/mm/yyyy hh:mm`"/></numFmts>" +
        '<cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="9"/><xf numFmtId="20"/></cellXfs></styleSheet>'
    'xl/worksheets/sheet2.xml' = "<worksheet $ns><sheetData>" +
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>' +
        '<row r="2"><c r="A2"><v>1</v></c><c r="B2" t="s"><v>2</v></c><c r="C2"><v>120</v></c><c r="D2"><v>18.5</v></c>' +
        '<c r="E2"><f t="shared" ref="E2:E3" si="0">C2*D2</f><v>2220</v></c>' +
        '<c r="F2"><f t="shared" ref="F2:F3" si="1">ROUND(E2*$C$5,2)+LOG10(C2)*0</f><v>466.2</v></c>' +
        '<c r="G2"><f t="shared" ref="G2:H2" si="2">C2+1</f><v>121</v></c><c r="H2"><f t="shared" si="2"/><v>19.5</v></c></row>' +
        '<row r="3" hidden="1"><c r="A3"><v>2</v></c><c r="B3" t="inlineStr"><is><t>Goten</t></is></c><c r="C3"><v>24</v></c><c r="D3"><v>42</v></c>' +
        '<c r="E3"><f t="shared" si="0"/><v>1008</v></c><c r="F3"><f t="shared" si="1"/><v>211.68</v></c></row>' +
        '<row r="4"><c r="A4" t="b"><v>1</v></c><c r="B4" t="e"><v>#DIV/0!</v></c><c r="C4" t="str"><f>"tot"&amp;"aal"</f><v>totaal</v></c>' +
        '<c r="E4"><f>SUM(E2:E3)</f><v>3228</v></c><c r="G4"><f>C2*2</f><v /></c></row>' +
        '<row r="5"><c r="A5" s="1"><v>46163</v></c><c r="B5" s="2"><v>46163.5</v></c><c r="C5" s="3"><v>0.21</v></c>' +
        '<c r="D5" s="4"><v>0.75</v></c><c r="E5" t="s"><v>3</v></c><c r="F5" s="1"/></row>' +
        '<row r="6"><c r="A6"><v>1.5E-3</v></c><c r="B6" t="inlineStr"><is><t>onzichtbaar</t></is></c></row>' +
        '</sheetData><mergeCells count="1"><mergeCell ref="A6:C6"/></mergeCells></worksheet>'
    'xl/worksheets/sheet1.xml' = "<worksheet $ns><sheetData><row r=`"1`"><c r=`"A1`" t=`"s`"><v>1</v></c></row></sheetData></worksheet>"
}
$r = Invoke-Lees @($offerte)
Test-That 'Excel: exit code 0' ($r.code -eq 0)
Test-That 'Excel: file line' ($r.lines -contains 'Bestand: offerte.xlsx (Excel, 2 bladen)')
Test-That 'Excel: sheet order from the workbook' ($r.out.IndexOf('Blad 1: Offerte') -ge 0 -and $r.out.IndexOf('Blad 1: Offerte') -lt $r.out.IndexOf('Blad 2: Geheim'))
Test-That 'Excel: hidden sheet marked' ($r.lines -contains '=== Blad 2: Geheim (verborgen) ===')
Test-That 'Excel: text cells' ($r.lines -contains 'Rij 1: A1 = "Post" | B1 = "Omschrijving"')
Test-That 'Excel: rich text, quotes doubled, phonetic text left out' ($r.out.Contains('B2 = "Dakpannen | ""leggen"""') -and -not $r.out.Contains('XX'))
Test-That 'Excel: number and formula with result' ($r.out.Contains('D2 = 18.5 | E2 = 2220 [=C2*D2]'))
Test-That 'Excel: shared formula filled in, down' ($r.out.Contains('E3 = 1008 [=C3*D3]'))
Test-That 'Excel: shared formula keeps $ and function names' ($r.out.Contains('F3 = 211.68 [=ROUND(E3*$C$5,2)+LOG10(C3)*0]'))
Test-That 'Excel: shared formula filled in, across' ($r.out.Contains('H2 = 19.5 [=D2+1]'))
Test-That 'Excel: hidden row marked' ((@($r.lines -match '^Rij 3 \(verborgen\): A3 = 2 \| B3 = "Goten"')).Count -eq 1)
Test-That 'Excel: true, error, text formula' ($r.out.Contains('A4 = WAAR | B4 = #DIV/0! | C4 = "totaal" [="tot"&"aal"]'))
Test-That 'Excel: formula never computed (empty result)' ($r.out.Contains('G4 = (niet berekend) [=C2*2]'))
Test-That 'Excel: date' ($r.out.Contains('A5 = 2026-05-21 |'))
Test-That 'Excel: date and time' ($r.out.Contains('B5 = 2026-05-21 12:00:00 |'))
Test-That 'Excel: percent' ($r.out.Contains('C5 = 0.21 (21%) |'))
Test-That 'Excel: time' ($r.out.Contains('D5 = 18:00:00 |'))
Test-That 'Excel: e and euro intact' ($r.out.Contains("E5 = `"Caf$e $euro`""))
Test-That 'Excel: empty styled cell left out' (-not $r.out.Contains('F5'))
Test-That 'Excel: number kept exact' ($r.out.Contains('A6 = 1.5E-3'))
Test-That 'Excel: merged cells listed' ($r.lines -contains 'Samengevoegd: A6:C6')
Test-That 'Excel: text hidden under a merged block left out' (-not $r.out.Contains('onzichtbaar') -and ($r.lines -contains 'Rij 6: A6 = 1.5E-3'))

$y1904 = Join-Path $tmp 'datum1904.xlsx'
New-Zip $y1904 @{
    'xl/workbook.xml' = "<workbook $ns><workbookPr date1904=`"1`"/><sheets><sheet name=`"Data`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
    'xl/_rels/workbook.xml.rels' = $rels
    'xl/styles.xml' = "<styleSheet $ns><cellXfs count=`"2`"><xf numFmtId=`"0`"/><xf numFmtId=`"14`"/></cellXfs></styleSheet>"
    'xl/worksheets/sheet1.xml' = "<worksheet $ns><sheetData><row r=`"1`"><c r=`"A1`" s=`"1`"><v>0</v></c><c r=`"B1`" s=`"1`"><v>366</v></c></row></sheetData></worksheet>"
}
$r = Invoke-Lees @($y1904)
Test-That 'Excel 1904: dates' ($r.out.Contains('A1 = 1904-01-01 | B1 = 1905-01-01'))

# Review 17 Dec: odd cells fall back to their stored value; elapsed time shows as hours
$raar = Join-Path $tmp 'raar.xlsx'
New-Zip $raar @{
    'xl/workbook.xml' = "<workbook $ns><sheets><sheet name=`"Data`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
    'xl/_rels/workbook.xml.rels' = $rels
    'xl/styles.xml' = "<styleSheet $ns><numFmts count=`"1`"><numFmt numFmtId=`"165`" formatCode=`"[h]:mm`"/></numFmts>" +
        '<cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="9"/><xf numFmtId="165"/><xf numFmtId="14"/><xf numFmtId="46"/></cellXfs></styleSheet>'
    'xl/worksheets/sheet1.xml' = "<worksheet $ns><sheetData><row r=`"1`"><c r=`"A1`" t=`"s`"><v>99</v></c><c r=`"B1`" s=`"1`"><v>1E+30</v></c>" +
        '<c r="C1" s="2"><v>1.5</v></c><c r="D1" s="3"><v>1E+10</v></c><c r="E1"><v>5</v></c><c r="F1" s="4"><v>1.5</v></c><c r="G1" s="2"><v>1E+30</v></c></row></sheetData></worksheet>'
}
$r = Invoke-Lees @($raar)
Test-That 'odd cells: file still read' ($r.code -eq 0 -and $r.out.Contains('E1 = 5'))
Test-That 'odd cells: missing shared text marked' ($r.out.Contains('A1 = (onleesbaar: 99)'))
Test-That 'odd cells: huge percent shown as stored' ($r.out.Contains('B1 = 1E+30'))
Test-That 'odd cells: elapsed time in hours' ($r.out.Contains('C1 = 36:00:00'))
Test-That 'odd cells: date out of range shown as stored' ($r.out.Contains('D1 = 1E+10'))
Test-That 'built-in elapsed format 46 in hours' ($r.out.Contains('F1 = 36:00:00'))
Test-That 'huge elapsed time shown as stored' ($r.out.Contains('G1 = 1E+30'))

# Review 17 Dec: a row or line longer than the limit is still shown, so reading always moves on
$long = 'x' * 600
$lang = Join-Path $tmp 'lang.xlsx'
New-Zip $lang @{
    'xl/workbook.xml' = "<workbook $ns><sheets><sheet name=`"Data`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
    'xl/_rels/workbook.xml.rels' = $rels
    'xl/worksheets/sheet1.xml' = "<worksheet $ns><sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>$long</t></is></c></row>" +
        '<row r="2"><c r="A2"><v>1</v></c></row></sheetData></worksheet>'
}
$r = Invoke-Lees @($lang, '-MaxTekens', '300')
Test-That 'long row: shown, then the next row to read' ($r.out.Contains("A1 = `"$long`"") -and ($r.lines -match "-Rijen 2-2$").Count -eq 1)
$langDoc = Join-Path $tmp 'lang.docx'
New-Zip $langDoc @{
    'word/document.xml' = "<w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`"><w:body>" +
        "<w:p><w:r><w:t>$long</w:t></w:r></w:p><w:p><w:r><w:t>kort</w:t></w:r></w:p></w:body></w:document>"
}
$r = Invoke-Lees @($langDoc, '-MaxTekens', '300')
Test-That 'long line: shown, then the next line to read' (($r.lines -contains $long) -and ($r.lines -match "-Rijen 2-2$").Count -eq 1)

# LEE-05: one sheet, a range of rows, and a limit that stops at a row and says how to go on
$r = Invoke-Lees @($offerte, '-Blad', 'Geheim')
Test-That 'one sheet only' ($r.out.Contains('Blad 2: Geheim') -and -not $r.out.Contains('Blad 1: Offerte'))
$r = Invoke-Lees @($offerte, '-Blad', 'Offerte', '-Rijen', '2-3')
Test-That 'rows 2-3 only' ($r.out.Contains('Rij 2:') -and $r.out.Contains('Rij 3') -and -not $r.out.Contains('Rij 1:') -and -not $r.out.Contains('Rij 4:'))
# Fourth review: a range from 0 printed the last Word line first; a range must start at 1 and not run backwards (LEE-05).
$r = Invoke-Lees @($langDoc, '-Rijen', '0-3')
Test-That 'range from 0: one Dutch line' ($r.code -eq 1 -and $r.out -match '-Rijen' -and -not $r.err)
$r = Invoke-Lees @($offerte, '-Rijen', '5-2')
Test-That 'range that runs backwards: one Dutch line' ($r.code -eq 1 -and $r.out -match '-Rijen' -and -not $r.err)
$r = Invoke-Lees @($offerte, '-MaxTekens', '420')
Test-That 'limit: stops with the next command' ($r.code -eq 0 -and ($r.lines -match "^AFGEKAPT na rij \d+ van blad 'Offerte'\. Lees verder met: -Blad 'Offerte' -Rijen \d+-6$").Count -eq 1)
Test-That 'limit: output stays under the limit' ($r.out.Length -lt 700)
$r = Invoke-Lees @($offerte, '-Blad', 'Bestaat niet')
Test-That 'unknown sheet: names the sheets' ($r.code -eq 1 -and $r.out.Contains('Offerte') -and $r.out.Contains('Geheim'))

# LEE-02: Word
$w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
$mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
$box = '<w:txbxContent><w:p><w:r><w:t>Tekst in vak</w:t></w:r></w:p></w:txbxContent>'
$meetstaat = Join-Path $tmp 'meetstaat.docx'
New-Zip $meetstaat @{
    'word/document.xml' = "<w:document $w $mc><w:body>" +
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Meetstaat</w:t></w:r></w:p>' +
        "<w:p><w:r><w:t xml:space=`"preserve`">Vloer </w:t></w:r><w:r><w:t>6,4 m2</w:t></w:r><w:r><w:tab/><w:t>caf$e $euro</w:t></w:r><w:r><w:br/><w:t>regel 2</w:t></w:r></w:p>" +
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Afvoer verleggen</w:t></w:r></w:p>' +
        '<w:p><w:r><w:t xml:space="preserve">Prijs </w:t></w:r><w:del><w:r><w:delText>100</w:delText></w:r></w:del><w:ins><w:r><w:t>120</w:t></w:r></w:ins></w:p>' +
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>blz 1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
        '<w:p><w:hyperlink><w:r><w:t>zie website</w:t></w:r></w:hyperlink></w:p>' +
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Post</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Bedrag</w:t></w:r></w:p></w:tc></w:tr>' +
        '<w:tr><w:tc><w:p><w:r><w:t>Tegels</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>1.250,00</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        "<w:p><w:r><mc:AlternateContent><mc:Choice Requires=`"wps`"><w:drawing>$box</w:drawing></mc:Choice><mc:Fallback><w:pict>$box</w:pict></mc:Fallback></mc:AlternateContent></w:r><w:r><w:t>Na het vak</w:t></w:r></w:p>" +
        '<w:p><w:r><w:t>Zie noot</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' +
        '</w:body></w:document>'
    'word/header1.xml' = "<w:hdr $w><w:p><w:r><w:t>Firma Test</w:t></w:r></w:p></w:hdr>"
    'word/footer1.xml' = "<w:ftr $w><w:p><w:r><w:t>Pagina onderaan</w:t></w:r></w:p></w:ftr>"
    'word/footnotes.xml' = "<w:footnotes $w><w:footnote w:type=`"separator`" w:id=`"-1`"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
        '<w:footnote w:id="1"><w:p><w:r><w:t>Exclusief btw</w:t></w:r></w:p></w:footnote></w:footnotes>'
    'word/comments.xml' = "<w:comments $w><w:comment w:id=`"0`" w:author=`"Jan`"><w:p><w:r><w:t>Nakijken</w:t></w:r></w:p></w:comment></w:comments>"
}
$r = Invoke-Lees @($meetstaat)
Test-That 'Word: exit code 0' ($r.code -eq 0)
Test-That 'Word: file line' ($r.lines -contains 'Bestand: meetstaat.docx (Word)')
Test-That 'Word: heading marked' ($r.lines -contains '# Meetstaat')
Test-That 'Word: runs joined, tab, e and euro' ($r.lines -contains "Vloer 6,4 m2`tcaf$e $euro")
Test-That 'Word: line break' ($r.lines -contains 'regel 2')
Test-That 'Word: list item marked' ($r.lines -contains '- Afvoer verleggen')
Test-That 'Word: deleted text left out, inserted kept' ($r.lines -contains 'Prijs 120')
Test-That 'Word: field result kept, field code left out' (($r.lines -contains 'blz 1') -and -not $r.out.Contains('PAGE'))
Test-That 'Word: hyperlink text' ($r.lines -contains 'zie website')
Test-That 'Word: table rows' (($r.lines -contains '| Post | Bedrag |') -and ($r.lines -contains '| Tegels | 1.250,00 |'))
Test-That 'Word: text box once' (($r.lines -match '^\[tekstvak\] Tekst in vak$').Count -eq 1 -and ($r.lines -contains 'Na het vak'))
Test-That 'Word: footnote mark' ($r.lines -contains 'Zie noot[1]')
Test-That 'Word: header and footer' (($r.lines -contains 'Firma Test') -and ($r.lines -contains 'Pagina onderaan'))
Test-That 'Word: footnote text' ($r.lines -contains '[1] Exclusief btw')
Test-That 'Word: comment with author' ($r.lines -contains '[Jan] Nakijken')

# LEE-04: nothing changes, also while another program holds the file open; a DTD is refused
$before = (Get-FileHash $offerte).Hash; $date = (Get-Item $offerte).LastWriteTimeUtc
$lock = [IO.File]::Open($offerte, 'Open', 'ReadWrite', 'Read')
$r = Invoke-Lees @($offerte)
$lock.Close()
Test-That 'reads while another program holds the file' ($r.code -eq 0 -and $r.out.Contains('E2 = 2220'))
Test-That 'file unchanged' ((Get-FileHash $offerte).Hash -eq $before -and (Get-Item $offerte).LastWriteTimeUtc -eq $date)
$secret = Join-Path $tmp 'geheim.txt'; [IO.File]::WriteAllText($secret, 'GEHEIME-INHOUD')
$dtd = Join-Path $tmp 'dtd.xlsx'
New-Zip $dtd @{
    'xl/workbook.xml' = "<workbook $ns><sheets><sheet name=`"Data`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
    'xl/_rels/workbook.xml.rels' = $rels
    'xl/sharedStrings.xml' = "<!DOCTYPE sst [<!ENTITY x SYSTEM `"file:///$($secret -replace '\\','/')`">]><sst $ns><si><t>&x;</t></si></sst>"
    'xl/worksheets/sheet1.xml' = "<worksheet $ns><sheetData><row r=`"1`"><c r=`"A1`" t=`"s`"><v>0</v></c></row></sheetData></worksheet>"
}
$r = Invoke-Lees @($dtd)
Test-That 'DTD refused, nothing read from outside' ($r.code -eq 1 -and -not $r.out.Contains('GEHEIME-INHOUD'))

# LEE-06: one plain Dutch line and exit code 1
$ole = [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1) + (New-Object byte[] 504)
[IO.File]::WriteAllBytes((Join-Path $tmp 'oud.xls'), $ole)
[IO.File]::WriteAllBytes((Join-Path $tmp 'oud.doc'), $ole)
[IO.File]::WriteAllBytes((Join-Path $tmp 'beveiligd.xlsx'), $ole)
[IO.File]::WriteAllText((Join-Path $tmp 'kapot.xlsx'), 'geen zip')
[IO.File]::WriteAllText((Join-Path $tmp 'notities.txt'), 'tekst')
foreach ($case in @(@('oud.xls', '\.xls'), @('oud.doc', '\.doc'), @('beveiligd.xlsx', 'wachtwoord'), @('kapot.xlsx', 'kapot'), @('weg.xlsx', 'niet gevonden'), @('notities.txt', '\.xlsx'))) {
    $r = Invoke-Lees @((Join-Path $tmp $case[0]))
    $text = $r.out.Trim()
    Test-That "one plain line: $($case[0])" ($r.code -eq 1 -and $text -notmatch "`n" -and $text -match $case[1] -and -not $r.err)
}

if ($Keep) { "files kept in $tmp" } else { Remove-Item -LiteralPath $tmp -Recurse -Force }
"$fail failed"
if ($fail) { exit 1 }
