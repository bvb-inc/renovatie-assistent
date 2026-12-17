# Reads an Excel (.xlsx, .xlsm) or Word (.docx) file and prints its content as plain text for Claude (LEE-01 to LEE-06).
# It only reads: the file is opened read-only and shared, so it also works while Excel or Word has it open.
# No Excel, Word or Python needed. XML is read without DTDs or outside entities.
# Use: lees.ps1 <bestand> [-Blad <naam>] [-Rijen <van>-<tot>] [-MaxTekens <n>] [-Json]
# Windows PowerShell 5.1 compatible; ASCII only.
param(
    [Parameter(Position = 0)][string]$Pad,
    [string]$Blad,
    [string]$Rijen,
    [int]$MaxTekens = 25000,
    [switch]$Json
)
$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
$script:fileName = ''
$script:written = 0
$script:rowsWritten = 0

function Stop-Lees([string]$message) { [Console]::Out.WriteLine($message); exit 1 }

function Get-Kids($node, [string]$name) {
    if ($node) { foreach ($k in $node.ChildNodes) { if ($k.LocalName -eq $name) { $k } } }
}
function Get-Kid($node, [string]$name) {
    if ($node) { foreach ($k in $node.ChildNodes) { if ($k.LocalName -eq $name) { return $k } } }
    return $null
}
function Get-Attr($node, [string]$name) {
    if (-not $node -or -not $node.Attributes) { return $null }
    foreach ($a in $node.Attributes) { if ($a.LocalName -eq $name) { return $a.Value } }
    return $null
}

function Read-Part($zip, [string]$name) {
    $entry = $zip.GetEntry($name)
    if (-not $entry) { return $null }
    if ($entry.Length -gt 256MB) { Stop-Lees "Ik lees '$script:fileName' niet: een deel ervan is groter dan 256 MB." }
    $settings = New-Object Xml.XmlReaderSettings
    $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $stream = $entry.Open()
    try {
        $doc = New-Object Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.PreserveWhitespace = $true
        $doc.Load([Xml.XmlReader]::Create($stream, $settings))
        return $doc
    } finally { $stream.Dispose() }
}

# Targets in a .rels part, by relationship id. A target is relative to the folder of the part it belongs to.
function Read-Rels($zip, [string]$relsName, [string]$baseFolder) {
    $map = @{}
    $doc = Read-Part $zip $relsName
    if (-not $doc) { return $map }
    foreach ($r in (Get-Kids $doc.DocumentElement 'Relationship')) {
        $target = Get-Attr $r 'Target'
        if ((Get-Attr $r 'TargetMode') -eq 'External' -or -not $target) { continue }
        if ($target.StartsWith('/')) { $path = $target.TrimStart('/') } else { $path = $baseFolder + $target }
        while ($path -match '[^/]+/\.\./') { $path = $path -replace '[^/]+/\.\./', '' }
        $map[(Get-Attr $r 'Id')] = @{ path = $path; type = (Get-Attr $r 'Type') }
    }
    return $map
}

# Office escapes some characters as _xHHHH_ in text.
function Convert-OfficeText([string]$text) {
    if ($text -notmatch '_x[0-9A-Fa-f]{4}_') { return $text }
    return [regex]::Replace($text, '_x([0-9A-Fa-f]{4})_', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
}

# --- Output with a limit: stop at a row and say how to go on (LEE-05) ---
function Write-Line([string]$line) {
    [Console]::Out.WriteLine($line)
    $script:written += $line.Length + 2
}
function Test-Room([string]$line) { return ($script:written + $line.Length + 2) -le $MaxTekens }

function Get-RowRange {
    if (-not $Rijen) { return @(1, [int]::MaxValue) }
    if ($Rijen -match '^\s*(\d+)\s*(-\s*(\d*))?\s*$') {
        $from = [int]$Matches[1]
        $to = $from
        if ($Matches[2]) { $to = if ($Matches[3]) { [int]$Matches[3] } else { [int]::MaxValue } }
        # Row 0 would read the last line first; a range never runs backwards.
        if ($from -ge 1 -and $to -ge $from) { return @($from, $to) }
    }
    Stop-Lees "Gebruik -Rijen zo: -Rijen 1-200 of -Rijen 201-"
}

# ================= Excel =================
$builtinDates = @(14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47)
$builtinTimes = @(18, 19, 20, 21, 45, 46, 47)

function Test-DateFormat([string]$code) {
    if (-not $code) { return $false }
    $first = ($code -split ';')[0]
    $plain = [regex]::Replace($first, '\[(?!(hh?|mm?|ss?)\])[^\]]*\]|"[^"]*"|\\.|_.|\*.', '')
    return $plain -match '[dmhysDMHYS]'
}
function Test-TimeOnlyFormat([string]$code) {
    $first = ($code -split ';')[0]
    $plain = [regex]::Replace($first, '\[[^\]]*\]|"[^"]*"|\\.|_.|\*.', '')
    return ($plain -match '[hsHS]') -and ($plain -notmatch '[dyDY]')
}
function Test-PercentFormat([string]$code) {
    if (-not $code) { return $false }
    $plain = [regex]::Replace(($code -split ';')[0], '"[^"]*"|\\.', '')
    return $plain.Contains('%')
}

function Read-Styles($zip, [string]$path) {
    $styles = New-Object 'System.Collections.Generic.List[object]'
    $doc = $null
    if ($path) { $doc = Read-Part $zip $path }
    if (-not $doc) { return ,$styles }
    $custom = @{}
    foreach ($f in (Get-Kids (Get-Kid $doc.DocumentElement 'numFmts') 'numFmt')) { $custom[[int](Get-Attr $f 'numFmtId')] = Get-Attr $f 'formatCode' }
    foreach ($xf in (Get-Kids (Get-Kid $doc.DocumentElement 'cellXfs') 'xf')) {
        $id = [int](Get-Attr $xf 'numFmtId')
        $kind = 'getal'
        if ($custom.ContainsKey($id)) {
            $code = $custom[$id]
            if ($code -match '\[(h+|m+|s+)\]') { $kind = 'duur' }
            elseif (Test-DateFormat $code) { if (Test-TimeOnlyFormat $code) { $kind = 'tijd' } else { $kind = 'datum' } }
            elseif (Test-PercentFormat $code) { $kind = 'procent' }
        } elseif ($id -eq 46) { $kind = 'duur'
        } elseif ($builtinDates -contains $id) {
            if ($builtinTimes -contains $id) { $kind = 'tijd' } else { $kind = 'datum' }
        } elseif ($id -eq 9 -or $id -eq 10) { $kind = 'procent' }
        $styles.Add($kind)
    }
    return ,$styles
}

function Get-RichText($node) {
    # Text of a shared or inline string: plain <t>, or the <t> of each run; phonetic hints (rPh) are left out.
    $sb = New-Object Text.StringBuilder
    foreach ($k in $node.ChildNodes) {
        if ($k.LocalName -eq 't') { [void]$sb.Append($k.InnerText) }
        elseif ($k.LocalName -eq 'r') { $t = Get-Kid $k 't'; if ($t) { [void]$sb.Append($t.InnerText) } }
    }
    return Convert-OfficeText $sb.ToString()
}

function ConvertTo-ColumnNumber([string]$letters) {
    $n = 0
    foreach ($ch in $letters.ToUpperInvariant().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
    return $n
}
function ConvertTo-ColumnLetters([int]$n) {
    $s = ''
    while ($n -gt 0) { $m = ($n - 1) % 26; $s = [string][char](65 + $m) + $s; $n = [int][math]::Floor(($n - $m) / 26) }
    return $s
}

# A shared formula is stored once; other cells reuse it moved by their offset. $-fixed parts, quoted text
# and function names (LOG10) stay as they are.
function Convert-SharedFormula([string]$formula, [int]$dRow, [int]$dCol) {
    $parts = [regex]::Split($formula, '("(?:[^"]|"")*")')
    for ($i = 0; $i -lt $parts.Count; $i++) {
        if ($parts[$i].StartsWith('"')) { continue }
        $parts[$i] = [regex]::Replace($parts[$i], '(?<![A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)(?![A-Za-z0-9_(])', {
            param($m)
            $col = ConvertTo-ColumnNumber $m.Groups[2].Value
            $row = [int]$m.Groups[4].Value
            if (-not $m.Groups[1].Value) { $col += $dCol }
            if (-not $m.Groups[3].Value) { $row += $dRow }
            if ($col -lt 1 -or $row -lt 1) { return '#REF!' }
            return $m.Groups[1].Value + (ConvertTo-ColumnLetters $col) + $m.Groups[3].Value + $row
        })
    }
    return ($parts -join '')
}

function Convert-Serial([string]$raw, [bool]$date1904, [string]$kind) {
    $serial = [double]::Parse($raw, [Globalization.NumberStyles]::Float, $inv)
    if ($date1904) { $base = New-Object DateTime 1904, 1, 1 }
    elseif ($serial -lt 61) { $base = New-Object DateTime 1899, 12, 31 }
    else { $base = New-Object DateTime 1899, 12, 30 }
    $ms = [math]::Round($serial * 86400000)
    $ms = [math]::Round($ms / 1000) * 1000
    $value = $base.AddMilliseconds($ms)
    if ($kind -eq 'tijd' -and $serial -lt 1) { return $value.ToString('HH:mm:ss', $inv) }
    if ($value.TimeOfDay.Ticks -eq 0) { return $value.ToString('yyyy-MM-dd', $inv) }
    return $value.ToString('yyyy-MM-dd HH:mm:ss', $inv)
}

# Elapsed time ([h]:mm): total hours, so 1.5 days is 36:00:00.
function Convert-Duration([string]$raw) {
    $seconds = [math]::Round([double]::Parse($raw, [Globalization.NumberStyles]::Float, $inv) * 86400)
    if ([math]::Abs($seconds) -gt 3.6e12) { throw 'te groot voor een tijdsduur' }
    $sign = ''; if ($seconds -lt 0) { $sign = '-'; $seconds = -$seconds }
    $h = [math]::Floor($seconds / 3600); $m = [math]::Floor(($seconds % 3600) / 60); $sec = $seconds % 60
    return $sign + $h.ToString($inv) + ':' + $m.ToString('00', $inv) + ':' + $sec.ToString('00', $inv)
}

function Read-Sheet($zip, [string]$path, $shared, $styles, [bool]$date1904) {
    $doc = Read-Part $zip $path
    $rows = New-Object 'System.Collections.Generic.List[object]'
    $merged = @()
    if (-not $doc) { return @{ rows = $rows; merged = $merged } }
    # Excel shows only the top-left cell of a merged block; old text under the rest stays hidden, so leave it out.
    $covered = @{}
    foreach ($m in (Get-Kids (Get-Kid $doc.DocumentElement 'mergeCells') 'mergeCell')) {
        $ref = Get-Attr $m 'ref'
        $merged += $ref
        if ($ref -match '^([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)$') {
            $fromCol = $Matches[1]; $fromRow = [int]$Matches[2]; $toCol = $Matches[3]; $toRow = [int]$Matches[4]
            $span = @((ConvertTo-ColumnNumber $fromCol), (ConvertTo-ColumnNumber $toCol), $fromRow)
            for ($rr = $fromRow; $rr -le $toRow; $rr++) {
                if (-not $covered.ContainsKey($rr)) { $covered[$rr] = New-Object 'System.Collections.Generic.List[object]' }
                $covered[$rr].Add($span)
            }
        }
    }
    $sharedFormulas = @{}
    $rowNumber = 0
    foreach ($row in (Get-Kids (Get-Kid $doc.DocumentElement 'sheetData') 'row')) {
        $r = Get-Attr $row 'r'
        if ($r) { $rowNumber = [int]$r } else { $rowNumber++ }
        $hidden = @('1', 'true') -contains (Get-Attr $row 'hidden')
        $cells = New-Object 'System.Collections.Generic.List[object]'
        $colNumber = 0
        foreach ($c in (Get-Kids $row 'c')) {
            $ref = Get-Attr $c 'r'
            if ($ref -match '^([A-Za-z]+)(\d+)$') { $colNumber = ConvertTo-ColumnNumber $Matches[1] } else { $colNumber++ }
            $address = (ConvertTo-ColumnLetters $colNumber) + $rowNumber
            if ($covered.ContainsKey($rowNumber)) {
                $underMerge = $false
                foreach ($s in $covered[$rowNumber]) {
                    if ($colNumber -ge $s[0] -and $colNumber -le $s[1] -and -not ($rowNumber -eq $s[2] -and $colNumber -eq $s[0])) { $underMerge = $true; break }
                }
                if ($underMerge) { continue }
            }
            $type = Get-Attr $c 't'
            $v = Get-Kid $c 'v'
            $f = Get-Kid $c 'f'
            $formula = $null
            if ($f) {
                $text = $f.InnerText
                $si = Get-Attr $f 'si'
                if ((Get-Attr $f 't') -eq 'shared' -and $null -ne $si) {
                    if ($text) { $sharedFormulas[$si] = @{ text = $text; row = $rowNumber; col = $colNumber } }
                    elseif ($sharedFormulas.ContainsKey($si)) {
                        $m = $sharedFormulas[$si]
                        $text = Convert-SharedFormula $m.text ($rowNumber - $m.row) ($colNumber - $m.col)
                    }
                }
                if ($text) { $formula = '=' + $text }
            }
            $kind = $null; $value = $null
            if ($type -eq 'inlineStr') {
                $is = Get-Kid $c 'is'
                if ($is) { $kind = 'tekst'; $value = Get-RichText $is }
            } elseif ($v -and $v.InnerText -ne '') {
                # An empty <v /> means: never computed (files made by tools, not by Excel).
                $raw = $v.InnerText
                # One odd cell never stops the file: it falls back to its stored value.
                try {
                switch ($type) {
                    's' {
                        $index = -1; [void][int]::TryParse($raw, [ref]$index)
                        if ($index -ge 0 -and $index -lt $shared.Count) { $kind = 'tekst'; $value = $shared[$index] }
                        else { $kind = 'fout'; $value = "(onleesbaar: $raw)" }
                    }
                    'str' { $kind = 'tekst'; $value = Convert-OfficeText $raw }
                    'b' { $kind = 'bool'; if ($raw -eq '1' -or $raw -eq 'true') { $value = 'WAAR' } else { $value = 'ONWAAR' } }
                    'e' { $kind = 'fout'; $value = $raw }
                    'd' { $kind = 'datum'; $value = $raw.Replace('T', ' ') }
                    default {
                        $kind = 'getal'; $value = $raw
                        $s = Get-Attr $c 's'
                        if ($s -and [int]$s -lt $styles.Count) {
                            $style = $styles[[int]$s]
                            if ($style -eq 'datum' -or $style -eq 'tijd') { $kind = $style; $value = Convert-Serial $raw $date1904 $style }
                            elseif ($style -eq 'duur') { $kind = 'duur'; $value = Convert-Duration $raw }
                            elseif ($style -eq 'procent') { $kind = 'procent' }
                        }
                    }
                }
                } catch { $kind = 'getal'; $value = $raw }
            }
            if ($null -eq $kind -and -not $formula) { continue }
            if ($null -eq $kind) { $kind = 'leeg' }
            $cells.Add(@{ cel = $address; soort = $kind; waarde = $value; formule = $formula })
        }
        if ($cells.Count -gt 0) { $rows.Add(@{ nummer = $rowNumber; verborgen = $hidden; cellen = $cells }) }
    }
    return @{ rows = $rows; merged = $merged }
}

function Format-Cell($cell) {
    switch ($cell.soort) {
        'tekst' { $shown = '"' + $cell.waarde.Replace('"', '""') + '"' }
        'procent' {
            try {
                $pct = ([decimal]::Parse($cell.waarde, [Globalization.NumberStyles]::Float, $inv) * 100).ToString('0.##########', $inv)
                $shown = $cell.waarde + ' (' + $pct + '%)'
            } catch { $shown = [string]$cell.waarde }
        }
        'leeg' { $shown = '(niet berekend)' }
        default { $shown = [string]$cell.waarde }
    }
    if ($cell.formule) { $shown += ' [' + $cell.formule + ']' }
    return $cell.cel + ' = ' + $shown
}

function Read-Excel($zip) {
    $wbPath = 'xl/workbook.xml'
    $root = Read-Rels $zip '_rels/.rels' ''
    foreach ($rel in $root.Values) { if ($rel.type -like '*/officeDocument') { $wbPath = $rel.path } }
    $wb = Read-Part $zip $wbPath
    if (-not $wb) { Stop-Lees "Ik kan '$script:fileName' niet lezen: het bestand is kapot of geen echt Excel-bestand." }
    $folder = $wbPath.Substring(0, $wbPath.LastIndexOf('/') + 1)
    $relsName = $folder + '_rels/' + $wbPath.Substring($folder.Length) + '.rels'
    $rels = Read-Rels $zip $relsName $folder
    $sharedPath = $null; $stylesPath = $null
    foreach ($rel in $rels.Values) {
        if ($rel.type -like '*/sharedStrings') { $sharedPath = $rel.path }
        if ($rel.type -like '*/styles') { $stylesPath = $rel.path }
    }
    if (-not $sharedPath -and $zip.GetEntry($folder + 'sharedStrings.xml')) { $sharedPath = $folder + 'sharedStrings.xml' }
    if (-not $stylesPath -and $zip.GetEntry($folder + 'styles.xml')) { $stylesPath = $folder + 'styles.xml' }
    $shared = New-Object 'System.Collections.Generic.List[string]'
    if ($sharedPath) {
        $sst = Read-Part $zip $sharedPath
        if ($sst) { foreach ($si in (Get-Kids $sst.DocumentElement 'si')) { $shared.Add((Get-RichText $si)) } }
    }
    $styles = Read-Styles $zip $stylesPath
    $date1904 = @('1', 'true') -contains (Get-Attr (Get-Kid $wb.DocumentElement 'workbookPr') 'date1904')
    $sheets = @()
    foreach ($s in (Get-Kids (Get-Kid $wb.DocumentElement 'sheets') 'sheet')) {
        $id = $null
        foreach ($a in $s.Attributes) { if ($a.LocalName -eq 'id' -and $a.NamespaceURI -like '*relationships') { $id = $a.Value } }
        $rel = $null; if ($id) { $rel = $rels[$id] }
        $sheets += @{ name = (Get-Attr $s 'name'); hidden = (@('hidden', 'veryHidden') -contains (Get-Attr $s 'state')); rel = $rel }
    }
    $chosen = $sheets
    if ($Blad) {
        $chosen = @($sheets | Where-Object { $_.name -eq $Blad })
        if ($chosen.Count -eq 0) {
            Stop-Lees ("Blad '$Blad' bestaat niet in '$script:fileName'. Bladen: " + (($sheets | ForEach-Object { "'" + $_.name + "'" }) -join ', ') + '.')
        }
    }
    $range = Get-RowRange
    if ($Json) {
        $all = @()
        foreach ($s in $chosen) {
            if (-not $s.rel -or $s.rel.type -notlike '*/worksheet') { continue }
            $data = Read-Sheet $zip $s.rel.path $shared $styles $date1904
            foreach ($row in $data.rows) {
                foreach ($c in $row.cellen) { $all += [pscustomobject]@{ blad = $s.name; cel = $c.cel; soort = $c.soort; waarde = $c.waarde; formule = $c.formule } }
            }
        }
        [Console]::Out.WriteLine((ConvertTo-Json -InputObject @($all) -Depth 3 -Compress))
        return
    }
    Write-Line ("Bestand: $script:fileName (Excel, " + $sheets.Count + ' bladen)')
    for ($i = 0; $i -lt $chosen.Count; $i++) {
        $s = $chosen[$i]
        $index = [array]::IndexOf($sheets, $s) + 1
        $header = "=== Blad ${index}: " + $s.name + $(if ($s.hidden) { ' (verborgen)' } else { '' }) + ' ==='
        if (-not $s.rel -or $s.rel.type -notlike '*/worksheet') {
            Write-Line ($header.Replace(' ===', ' (geen cellen, bijvoorbeeld een grafiek) ==='))
            continue
        }
        $data = Read-Sheet $zip $s.rel.path $shared $styles $date1904
        $rows = @($data.rows | Where-Object { $_.nummer -ge $range[0] -and $_.nummer -le $range[1] })
        $lastRow = 0; if ($data.rows.Count -gt 0) { $lastRow = $data.rows[$data.rows.Count - 1].nummer }
        $quoted = $s.name.Replace("'", "''")
        $rest = @($chosen | Select-Object -Skip ($i + 1) | ForEach-Object { "'" + $_.name.Replace("'", "''") + "'" })
        if (-not (Test-Room $header)) {
            Write-Line ("AFGEKAPT bij blad '$quoted'. Lees verder met: -Blad '$quoted'")
            if ($rest.Count) { Write-Line ('Nog niet gelezen bladen: ' + ($rest -join ', ')) }
            return
        }
        Write-Line $header
        if ($rows.Count -eq 0) { Write-Line '(geen cellen met inhoud)' }
        $previous = 0
        foreach ($row in $rows) {
            $line = 'Rij ' + $row.nummer + $(if ($row.verborgen) { ' (verborgen)' } else { '' }) + ': ' + (($row.cellen | ForEach-Object { Format-Cell $_ }) -join ' | ')
            if (-not (Test-Room $line) -and $script:rowsWritten -gt 0) {
                $next = $row.nummer
                Write-Line ("AFGEKAPT na rij $previous van blad '$quoted'. Lees verder met: -Blad '$quoted' -Rijen $next-$lastRow")
                if ($rest.Count) { Write-Line ('Nog niet gelezen bladen: ' + ($rest -join ', ')) }
                return
            }
            Write-Line $line
            $script:rowsWritten++
            $previous = $row.nummer
        }
        if ($data.merged.Count -gt 0) { Write-Line ('Samengevoegd: ' + ($data.merged -join ', ')) }
    }
}

# ================= Word =================
$script:boxes = $null

# Text of one paragraph: its own runs in order. Deleted text, moved-away text and field codes are left out;
# a text box is kept apart (and read once when Word stores it twice).
function Add-RunText($node, $sb) {
    foreach ($k in $node.ChildNodes) {
        switch ($k.LocalName) {
            't' { [void]$sb.Append($k.InnerText) }
            'tab' { [void]$sb.Append("`t") }
            { $_ -eq 'br' -or $_ -eq 'cr' } { [void]$sb.Append("`n") }
            'noBreakHyphen' { [void]$sb.Append('-') }
            'footnoteReference' { [void]$sb.Append('[' + (Get-Attr $k 'id') + ']') }
            'endnoteReference' { [void]$sb.Append('[e' + (Get-Attr $k 'id') + ']') }
            'txbxContent' { $script:boxes.Add($k) }
            'AlternateContent' { $choice = Get-Kid $k 'Choice'; if ($choice) { Add-RunText $choice $sb } }
            { @('del', 'delText', 'moveFrom', 'instrText', 'pPr', 'rPr', 'Fallback') -contains $_ } { }
            default { if ($k.HasChildNodes -and $k.NodeType -eq 'Element') { Add-RunText $k $sb } }
        }
    }
}

function Get-ParagraphLines($p) {
    $outerBoxes = $script:boxes
    $script:boxes = New-Object 'System.Collections.Generic.List[object]'
    $sb = New-Object Text.StringBuilder
    Add-RunText $p $sb
    $text = $sb.ToString()
    $lines = @()
    if ($text.Trim()) {
        $pPr = Get-Kid $p 'pPr'
        $style = Get-Attr (Get-Kid $pPr 'pStyle') 'val'
        $prefix = ''
        if ($style -match '^(?i)(heading|kop)\s*(\d)') { $prefix = ('#' * [int]$Matches[2]) + ' ' }
        elseif ($style -match '^(?i)(title|titel)$') { $prefix = '# ' }
        elseif (Get-Kid $pPr 'numPr') {
            $level = Get-Attr (Get-Kid (Get-Kid $pPr 'numPr') 'ilvl') 'val'
            $indent = 0; if ($level) { $indent = [int]$level }
            $prefix = ('  ' * $indent) + '- '
        }
        $lines += $prefix + $text
    }
    foreach ($box in $script:boxes) {
        foreach ($l in (Get-BlockLines $box)) { $lines += '[tekstvak] ' + $l }
    }
    $script:boxes = $outerBoxes
    return $lines
}

function Get-CellText($tc) {
    $parts = @()
    foreach ($l in (Get-BlockLines $tc)) { if ($l.Trim()) { $parts += $l } }
    return ($parts -join ' / ')
}

function Get-BlockLines($container) {
    $lines = @()
    foreach ($k in $container.ChildNodes) {
        switch ($k.LocalName) {
            'p' { $lines += Get-ParagraphLines $k }
            'tbl' {
                foreach ($tr in (Get-Kids $k 'tr')) {
                    $cells = @()
                    foreach ($tc in (Get-Kids $tr 'tc')) { $cells += (Get-CellText $tc).Replace("`n", ' ') }
                    if (($cells -join '').Trim()) { $lines += '| ' + ($cells -join ' | ') + ' |' }
                }
            }
            'sdt' { $lines += Get-BlockLines (Get-Kid $k 'sdtContent') }
            'customXml' { $lines += Get-BlockLines $k }
            'AlternateContent' { $choice = Get-Kid $k 'Choice'; if ($choice) { $lines += Get-BlockLines $choice } }
        }
    }
    return $lines
}

function Get-NoteLines($zip, [string]$path, [string]$itemName, [string]$mark) {
    $doc = Read-Part $zip $path
    $lines = @()
    if (-not $doc) { return $lines }
    foreach ($n in (Get-Kids $doc.DocumentElement $itemName)) {
        if (@('separator', 'continuationSeparator', 'continuationNotice') -contains (Get-Attr $n 'type')) { continue }
        $text = ((Get-BlockLines $n) -join ' ').Trim()
        if (-not $text) { continue }
        if ($itemName -eq 'comment') { $lines += '[' + (Get-Attr $n 'author') + '] ' + $text }
        else { $lines += '[' + $mark + (Get-Attr $n 'id') + '] ' + $text }
    }
    return $lines
}

function Read-Word($zip) {
    $docPath = 'word/document.xml'
    $root = Read-Rels $zip '_rels/.rels' ''
    foreach ($rel in $root.Values) { if ($rel.type -like '*/officeDocument') { $docPath = $rel.path } }
    $doc = Read-Part $zip $docPath
    if (-not $doc) { Stop-Lees "Ik kan '$script:fileName' niet lezen: het bestand is kapot of geen echt Word-bestand." }
    $script:boxes = New-Object 'System.Collections.Generic.List[object]'
    $lines = @()
    $lines += Get-BlockLines (Get-Kid $doc.DocumentElement 'body')
    $folder = $docPath.Substring(0, $docPath.LastIndexOf('/') + 1)
    foreach ($section in @(@('header', 'Koptekst'), @('footer', 'Voettekst'))) {
        $seen = @{}; $part = @()
        $names = @($zip.Entries | Where-Object { $_.FullName -match ('^' + [regex]::Escape($folder) + $section[0] + '\d*\.xml$') } | ForEach-Object { $_.FullName } | Sort-Object)
        foreach ($name in $names) {
            $hdr = Read-Part $zip $name
            foreach ($l in (Get-BlockLines $hdr.DocumentElement)) { if (-not $seen.ContainsKey($l)) { $seen[$l] = 1; $part += $l } }
        }
        if ($part.Count) { $lines += '=== ' + $section[1] + ' ==='; $lines += $part }
    }
    foreach ($notes in @(@('footnotes.xml', 'footnote', '', 'Voetnoten'), @('endnotes.xml', 'endnote', 'e', 'Eindnoten'), @('comments.xml', 'comment', '', 'Opmerkingen'))) {
        $part = @(Get-NoteLines $zip ($folder + $notes[0]) $notes[1] $notes[2])
        if ($part.Count) { $lines += '=== ' + $notes[3] + ' ==='; $lines += $part }
    }
    # Split multi-line paragraphs, so -Rijen and the limit work on real lines.
    $all = @(); foreach ($l in $lines) { $all += ($l -split "`n") }
    $range = Get-RowRange
    Write-Line ("Bestand: $script:fileName (Word)")
    $last = [math]::Min($range[1], $all.Count)
    for ($i = $range[0]; $i -le $last; $i++) {
        $line = $all[$i - 1]
        if (-not (Test-Room $line) -and $i -gt $range[0]) {
            Write-Line ("AFGEKAPT na regel $($i - 1) van $($all.Count). Lees verder met: -Rijen $i-$($all.Count)")
            return
        }
        Write-Line $line
    }
}

# ================= Start =================
try {
    [Console]::OutputEncoding = New-Object Text.UTF8Encoding $false
    if (-not $Pad) { Stop-Lees 'Geef een bestand op: lees.ps1 <bestand>' }
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Pad)
    $script:fileName = [IO.Path]::GetFileName($full)
    if (-not [IO.File]::Exists($full)) { Stop-Lees "Bestand niet gevonden: $Pad" }
    $ext = [IO.Path]::GetExtension($full).ToLowerInvariant()
    if ($ext -eq '.xls') { Stop-Lees "'$script:fileName' is een oud Excel-formaat (.xls). Dat kan ik niet lezen; een .xlsx-versie wel." }
    if ($ext -eq '.doc') { Stop-Lees "'$script:fileName' is een oud Word-formaat (.doc). Dat kan ik niet lezen; een .docx-versie wel." }
    if (@('.xlsx', '.xlsm', '.docx', '.docm') -notcontains $ext) {
        Stop-Lees "Ik lees alleen .xlsx, .xlsm en .docx. Een PDF lees je met de leestool, een .csv met Import-Csv."
    }
    Add-Type -AssemblyName System.IO.Compression
    $stream = [IO.File]::Open($full, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try {
        $head = New-Object byte[] 4
        $count = $stream.Read($head, 0, 4)
        $stream.Position = 0
        if ($count -eq 4 -and $head[0] -eq 0xD0 -and $head[1] -eq 0xCF -and $head[2] -eq 0x11 -and $head[3] -eq 0xE0) {
            Stop-Lees "'$script:fileName' is beveiligd met een wachtwoord (of opgeslagen in een oud formaat). Dat kan ik niet lezen."
        }
        if ($count -lt 4 -or $head[0] -ne 0x50 -or $head[1] -ne 0x4B) {
            Stop-Lees "Ik kan '$script:fileName' niet lezen: het bestand is kapot of geen echt Excel- of Word-bestand."
        }
        $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Read)
        if ($ext.StartsWith('.xls')) { Read-Excel $zip } else { Read-Word $zip }
        $zip.Dispose()
    } finally { $stream.Dispose() }
    exit 0
} catch {
    # One plain line (LEE-06): the innermost reason, without PowerShell's wrapper text.
    $ex = $_.Exception
    while ($ex.InnerException) { $ex = $ex.InnerException }
    $reason = ($ex.Message -split "`r?`n")[0]
    if ($ex -is [Xml.XmlException]) { $reason = 'het bestand bevat XML die ik om veiligheidsredenen niet lees' }
    # 0x8007016A: a OneDrive file that is only online, while OneDrive is not running.
    if ($ex.HResult -eq -2147024534) {
        [Console]::Out.WriteLine("'$script:fileName' staat alleen online in OneDrive, en OneDrive draait niet. Start OneDrive en probeer het opnieuw.")
        exit 1
    }
    [Console]::Out.WriteLine("Ik kan '$script:fileName' niet lezen: $reason")
    exit 1
}
