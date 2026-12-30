# Tests the Archivaris verbs of scripts\assistent.ps1 at seam S2 (ARC-01, ARC-02, ARC-04, ARC-05, ARC-07, ARC-14,
# STA-02): the Hoofdmap, the search run (zoekronde: copies nothing, returns the inventory) and the copy run (kopieer:
# copy names, one row per copy, known fingerprints, a changed Origineel).
# Every name, street and town here is made up.
# Windows PowerShell 5.1 compatible; ASCII only.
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
Add-Type -Namespace TestArchivaris -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestArchivaris.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('archivaris-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
$h = Join-Path $base 'hoofdmap'
[void][IO.Directory]::CreateDirectory($w)
[void][IO.Directory]::CreateDirectory($h)
$utf8 = New-Object Text.UTF8Encoding $false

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
function Get-Json($r) { try { return $r.out | ConvertFrom-Json } catch { return $null } }
function Get-Sha([string]$path) {
    $sha = [Security.Cryptography.SHA256]::Create()
    $fs = [IO.File]::OpenRead($path)
    try { return -join ($sha.ComputeHash($fs) | ForEach-Object { $_.ToString('x2') }) } finally { $fs.Dispose() }
}
function Get-Rows([string]$sql) {
    $out = $sql | & $env:ASSISTENT_SQLITE3 -batch -json (Join-Path $w 'assistent.db')
    if (-not $out) { return @() }
    return @(($out -join "`n") | ConvertFrom-Json | ForEach-Object { $_ })
}
function New-File([string]$path, [string]$text) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path, $text, $utf8)
}

[void](Invoke-Werkmap 'aanmaken')
[void](Invoke-Werkmap 'klant' @('-Naam', 'Testklant Peeters'))
[void](Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', 'Verbouwing Testhoekdijk', '-Adres', 'Testhoekdijk 12, 9999 Teststad'))
$code = 'THD12-TES'
$projectMap = Join-Path $w 'klanten\Testklant Peeters\Verbouwing Testhoekdijk'

# ---- STA-02: a new Klant or Project, with only its name: one folder, one row
Test-That 'STA-02 a new Klant gets one folder and one row; a new Project one folder in it' ([IO.Directory]::Exists($projectMap) -and
    @(Get-ChildItem -LiteralPath (Join-Path $w 'klanten')).Count -eq 1 -and @(Get-ChildItem -LiteralPath (Join-Path $w 'klanten\Testklant Peeters')).Count -eq 1 -and
    @(Get-Rows 'SELECT id FROM klanten;').Count -eq 1 -and @(Get-Rows 'SELECT id FROM projecten;').Count -eq 1)

# ---- ARC-04: the copy name JJJJ-MM-DD - CODE - Type nr (opmerking).ext, in klanten\Klant\Project\Categorie
$v1 = Join-Path $h 'vordering een.pdf'
New-File $v1 'Vordering 1 van de testklant'
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$v1|Vorderingen|Vordering|1|goedgekeurd|2025-08-21||")
$copy = Join-Path $projectMap 'Vorderingen\2025-08-21 - THD12-TES - Vordering 1 (goedgekeurd).pdf'
Test-That 'ARC-04 the copy has the full name pattern in its Categorie folder' ($r.code -eq 0 -and [IO.File]::Exists($copy)) "$($r.out) $($r.err)"
$fp1 = Get-Sha $v1
$rows = @(Get-Rows "SELECT d.vingerafdruk, d.origineel_pad, d.kopie_pad, c.naam AS categorie, d.firma_id, d.datum, d.staat FROM documenten d LEFT JOIN categorieen c ON c.id = d.categorie_id;")
Test-That 'ARC-05 one row per copy: fingerprint, original path, copy path, Categorie, date, state' ($rows.Count -eq 1 -and $rows[0].vingerafdruk -eq $fp1 -and
    $rows[0].origineel_pad -eq $v1 -and $rows[0].kopie_pad -eq 'klanten\Testklant Peeters\Verbouwing Testhoekdijk\Vorderingen\2025-08-21 - THD12-TES - Vordering 1 (goedgekeurd).pdf' -and
    $rows[0].categorie -eq 'Vorderingen' -and $rows[0].datum -eq '2025-08-21' -and $rows[0].staat -eq 'actief') ($rows | ConvertTo-Json -Compress)
Test-That 'ARC-01 the Origineel keeps its fingerprint, name and place' ((Get-Sha $v1) -eq $fp1 -and @(Get-ChildItem -LiteralPath $h -Recurse -File).Count -eq 1)
$j = Get-Json $r
Test-That 'ARC-10 the copy run says per line what happened' ($j.gekopieerd -eq 1 -and $j.kopieen[0].staat -eq 'gekopieerd') $r.out

# ---- ARC-04: parts left out, a clash, a path over 260 characters
$o1 = Join-Path $h 'offerte zonder datum.pdf'; New-File $o1 'Offerte dakwerken'
$o2 = Join-Path $h 'sub\offerte zonder datum.pdf'; New-File $o2 'Offerte dakwerken, andere inhoud'
[void](Invoke-Werkmap 'firma' @('-Naam', 'Testdak Vermeulen'))
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$o1|Offertes|Offerte||||nee|1`n$o2|Offertes|Offerte||||nee|1")
$off = Join-Path $projectMap 'Offertes'
Test-That 'ARC-04 without date and opmerking those parts are left out' ([IO.File]::Exists((Join-Path $off 'THD12-TES - Offerte.pdf'))) "$($r.out) $($r.err)"
Test-That 'ARC-04 a clash adds (2)' ([IO.File]::Exists((Join-Path $off 'THD12-TES - Offerte (2).pdf'))) "$($r.out)"
$rows = @(Get-Rows "SELECT firma_id FROM documenten WHERE origineel_pad = '$o2';")
Test-That 'ARC-05 the row names the company it comes from' ($rows.Count -eq 1 -and $rows[0].firma_id -eq 1) ($rows | ConvertTo-Json -Compress)
$lang = Join-Path $h 'lange naam.pdf'; New-File $lang 'Een document met een lange opmerking'
$note = 'x' * 200
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$lang|Offertes|Meetstaat|3|$note|2025-09-01||")
$j = Get-Json $r
$full = if ($j) { Join-Path $w $j.kopieen[0].kopie } else { '' }
Test-That 'ARC-04 a path over 260 characters gets a shorter name (the opmerking goes first)' ($r.code -eq 0 -and $full.Length -le 259 -and
    [IO.Path]::GetFileName($full) -eq '2025-09-01 - THD12-TES - Meetstaat 3.pdf' -and [IO.File]::Exists($full)) "$($r.out) $($full.Length)"

# ---- ARC-05: a known fingerprint is not copied again; a changed Origineel gets a new row, the old row is Vervangen
$before = @(Get-ChildItem -LiteralPath $w -Recurse -File).Count
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$v1|Vorderingen|Vordering|1|goedgekeurd|2025-08-21||")
$j = Get-Json $r
Test-That 'ARC-05 a known fingerprint is not copied again' ($r.code -eq 0 -and $j.bekend -eq 1 -and $j.gekopieerd -eq 0 -and
    @(Get-ChildItem -LiteralPath $w -Recurse -File).Count -eq $before -and @(Get-Rows "SELECT id FROM documenten WHERE vingerafdruk = '$fp1';").Count -eq 1) $r.out
New-File $v1 'Vordering 1 van de testklant, nieuwe versie'
$fp1b = Get-Sha $v1
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$v1|Vorderingen|Vordering|1|goedgekeurd|2025-08-21||")
$j = Get-Json $r
$rows = @(Get-Rows "SELECT o.staat, o.vervangen_op, n.vingerafdruk AS nieuw, n.kopie_pad AS nieuwe_kopie FROM documenten o LEFT JOIN documenten n ON n.id = o.vervangen_door_id WHERE o.vingerafdruk = '$fp1';")
Test-That 'ARC-05 a changed Origineel: new row, the old one Vervangen with date and link' ($j.vervangen -eq 1 -and $rows.Count -eq 1 -and $rows[0].staat -eq 'vervangen' -and
    $rows[0].vervangen_op -eq (Get-Date).ToString('yyyy-MM-dd') -and $rows[0].nieuw -eq $fp1b) "$($r.out) $($rows | ConvertTo-Json -Compress)"
Test-That 'ARC-05 the old copy stays; the new one gets (2)' ([IO.File]::Exists($copy) -and (Get-Sha $copy) -eq $fp1 -and
    $rows[0].nieuwe_kopie -like '*Vordering 1 (goedgekeurd) (2).pdf') "$($rows[0].nieuwe_kopie)"

# TASK-110.11 AC2: a read Vordering is not marked Vervangen when its changed Origineel is copied (the new copy has no lines yet).
$v2 = Join-Path $h 'vordering twee.pdf'
New-File $v2 'Vordering 2 van de testklant'
[void](Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$v2|Vorderingen|Vordering|2|goedgekeurd|2025-09-21||"))
$fp2 = Get-Sha $v2
$lez = Join-Path $base 'lezing-v2.json'
New-File $lez ('{ "vingerafdruk": "' + $fp2 + '", "vordering": { "project": "' + $code + '", "nummer": 2, "regels": [ { "pagina": 1, "tekst": "Sloopwerk", "aandeel_bp": 10000, "bedrag_cent": 50000, "btw_bp": 600 } ] } }')
$rl = Invoke-Werkmap 'opslaan' @('-Bestand', $lez)
New-File $v2 'Vordering 2 van de testklant, nieuwe versie'
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$v2|Vorderingen|Vordering|2|goedgekeurd|2025-09-21||")
$j = Get-Json $r
$rows = @(Get-Rows "SELECT staat, vervangen_door_id FROM documenten WHERE vingerafdruk = '$fp2';")
Test-That 'TASK-110.11 AC2 ARC-05: the read Vordering stays actief when a new copy without lines arrives; the run line says it waits' ($rl.code -eq 0 -and $r.code -eq 0 -and $j.vervangen -eq 0 -and $j.gekopieerd -eq 1 -and
    $rows[0].staat -eq 'actief' -and $null -eq $rows[0].vervangen_door_id -and $j.kopieen[0].vervangt_na_lezing -like '*Vordering 2*') "$($rl.out) $($r.out) $($rows | ConvertTo-Json -Compress)"

# ---- ARC-01, ARC-11: a file inside a zip is copied straight from the zip; a photo is marked Uit foto
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zipPath = Join-Path $h 'mail bijlagen.zip'
$z = [IO.Compression.ZipFile]::Open($zipPath, [IO.Compression.ZipArchiveMode]::Create)
foreach ($e in @(@('factuur 77.pdf', 'Factuur 77 van de testklant'), @('fotos/meetstaat.jpg', 'foto van een meetstaat op papier'))) {
    $s = New-Object IO.StreamWriter ($z.CreateEntry($e[0]).Open()); $s.Write($e[1]); $s.Dispose()
}
$z.Dispose()
$zipSha = Get-Sha $zipPath
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$zipPath>factuur 77.pdf|Facturen|Factuur|77||2025-10-02||`n$zipPath>fotos/meetstaat.jpg|Offertes|Meetstaat|||2025-03-07|ja|")
$rows = @(Get-Rows "SELECT origineel_pad, kopie_pad, uit_foto FROM documenten WHERE origineel_pad LIKE '%>%' ORDER BY id;")
Test-That 'ARC-01 a file in a zip is copied; its row names zip and name' ($r.code -eq 0 -and $rows.Count -eq 2 -and $rows[0].origineel_pad -eq "$zipPath>factuur 77.pdf" -and
    [IO.File]::ReadAllText((Join-Path $w $rows[0].kopie_pad)) -eq 'Factuur 77 van de testklant') "$($r.out) $($r.err)"
Test-That 'ARC-11 a photo or scan is marked Uit foto' ($rows.Count -eq 2 -and $rows[1].uit_foto -eq 1 -and $rows[0].uit_foto -eq 0) ($rows | ConvertTo-Json -Compress)
Test-That 'ARC-01 the zip keeps its fingerprint' ((Get-Sha $zipPath) -eq $zipSha)
# Windows PowerShell 5.1 (Compress-Archive) stores a name in a subfolder with \ (review 1 of TASK-20).
$zipBack = Join-Path $h 'compress-archive.zip'
$z = [IO.Compression.ZipFile]::Open($zipBack, [IO.Compression.ZipArchiveMode]::Create)
foreach ($e in @(@('sub\bestek 5.pdf', 'Bestek 5'), @('sub\bestek 6.pdf', 'Bestek 6'))) {
    $s = New-Object IO.StreamWriter ($z.CreateEntry($e[0]).Open()); $s.Write($e[1]); $s.Dispose()
}
$z.Dispose()
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$zipBack>sub\bestek 5.pdf|Offertes|Offerte|5`n$zipBack>sub/bestek 6.pdf|Offertes|Offerte|6")
Test-That 'ARC-01 a name in a zip stored with \ is found, written with \ or /' ($r.code -eq 0 -and (Get-Json $r).gekopieerd -eq 2) "$($r.out) $($r.err)"

# ---- refusals change nothing
$count = @(Get-Rows 'SELECT id FROM documenten;').Count
$inWerk = Join-Path $w 'los.pdf'; New-File $inWerk 'in de werkmap'
$nieuw = Join-Path $h 'nieuw.pdf'; New-File $nieuw 'nieuw document'
foreach ($case in @(
        @('a file inside the work folder is no Origineel', "$nieuw|Offertes|Offerte`n$inWerk|Offertes|Offerte"),
        @('a missing file', "$nieuw|Offertes|Offerte`n$h\weg.pdf|Offertes|Offerte"),
        @('a name not in the zip', "$nieuw|Offertes|Offerte`n$zipPath>weg.pdf|Offertes|Offerte"),
        @('a Categorie close to a known one is a doubt, never a pick (NAM-02)', "$nieuw|Ofertes|Offerte"),
        @('a bad date', "$nieuw|Offertes|Offerte|||21-08-2025"),
        @('an unknown company', "$nieuw|Offertes|Offerte||||nee|99"),
        @('a kind of file that cannot be a Document', "$h\x.exe|Offertes|Offerte"))) {
    if ($case[1] -like '*x.exe*') { New-File "$h\x.exe" 'MZ' }
    $r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', $case[1])
    Test-That "ARC-05 refused, nothing copied or stored: $($case[0])" ($r.code -eq 1 -and $r.out -match '^Niet gedaan' -and @(Get-Rows 'SELECT id FROM documenten;').Count -eq $count -and
        @(Get-ChildItem -LiteralPath $projectMap -Recurse -File -Filter '*nieuw*').Count -eq 0) $r.out
}
Remove-Item -LiteralPath "$h\x.exe"
$t1 = Join-Path $h 'tilde.pdf'; New-File $t1 'Offerte met een tilde in de opmerking'
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$t1|Offertes|Offerte~|8|versie ~2|2025-09-02")
$j = Get-Json $r
Test-That 'ARC-04 a ~ in the type or opmerking stays out of the copy name' ($r.code -eq 0 -and $j.gekopieerd -eq 1 -and
    [IO.Path]::GetFileName($j.kopieen[0].kopie) -eq '2025-09-02 - THD12-TES - Offerte- 8 (versie -2).pdf') "$($r.out) $($r.err)"

# ---- the call as Claude writes it: one PowerShell command, the list as a text over several lines in single quotes
$a1 = Join-Path $h "akkoord van o'brien.pdf"; New-File $a1 'Akkoord meerwerk'
$a2 = Join-Path $h 'plan.pdf'; New-File $a2 'Plan van de architect'
$cmd = "& powershell -NoProfile -ExecutionPolicy Bypass -File '$Script' kopieer -Werkmap '$w' -Project '$code' -Lijst '" +
    ("$a1|Akkoorden|Akkoord|||2025-11-03||`n$a2|Plannen|Plan".Replace("'", "''")) + "'"
$out = (& powershell -NoProfile -Command $cmd) -join "`n"
$j = $null; try { $j = $out | ConvertFrom-Json } catch { }
Test-That 'ARC-04 the call form of Claude: a list over several lines, a quote in a name' ($j.gekopieerd -eq 2) $out
# PowerShell reads the curly single quotes as ' too: doubled, as the helper's text says, a name with one is copied.
$curly = @([char]0x2018, [char]0x2019, [char]0x201A, [char]0x201B)
$a3 = Join-Path $h ("akkoord van o" + $curly[1] + "testers.pdf"); New-File $a3 'Akkoord minwerk'
$cmd = "& powershell -NoProfile -ExecutionPolicy Bypass -File '$Script' kopieer -Werkmap '$w' -Project '$code' -Lijst '" +
    [regex]::Replace("$a3|Akkoorden|Akkoord|||2025-11-04||", "['" + (-join $curly) + "]", '$0$0') + "'"
$out = (& powershell -NoProfile -Command $cmd) -join "`n"
$j = $null; try { $j = $out | ConvertFrom-Json } catch { }
$agentText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\plugins\assistent-expertise\agents\archivaris.md'), [Text.Encoding]::UTF8)
Test-That 'ARC-04 a curly single quote in a name, doubled as the helper text says, is copied' ($j.gekopieerd -eq 1 -and
    @($curly | Where-Object { -not $agentText.Contains([string]$_ + $_) }).Count -eq 0) $out

# ---- ARC-02: the Hoofdmap is stored once and added to the work folder's local settings as an extra folder
$claudeDir = Join-Path $w '.claude'
[void][IO.Directory]::CreateDirectory($claudeDir)
$localPath = Join-Path $claudeDir 'settings.local.json'
[IO.File]::WriteAllText($localPath, '{"permissions":{"allow":["PowerShell","Edit(./**)"]},"hooks":{"PreToolUse":[{"matcher":"PowerShell","hooks":[{"type":"command","command":"powershell"}]}]}}', $utf8)
$r = Invoke-Werkmap 'hoofdmap' @('-Map', $h)
$local = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
$dirs = @($local.permissions.additionalDirectories)
$uitpak = Join-Path $longTemp.ToString() 'assistent-uitpak'
Test-That 'ARC-02 the Hoofdmap is stored and is an extra folder in settings.local.json' ($r.code -eq 0 -and $dirs -contains $h -and
    (@(Get-Rows "SELECT waarde FROM instellingen WHERE sleutel = 'hoofdmap';")[0].waarde -eq $h)) "$($r.out) $($local | ConvertTo-Json -Compress -Depth 9)"
Test-That 'ARC-01 the unpack folder in Windows temp is an extra folder too' ($dirs -contains $uitpak) ($dirs -join ', ')
Test-That 'ARC-02 the rest of the local settings stays' ((@($local.permissions.allow) -join ',') -eq 'PowerShell,Edit(./**)' -and
    $local.hooks.PreToolUse[0].hooks[0].command -eq 'powershell') ($local | ConvertTo-Json -Compress -Depth 9)
$j = Get-Json (Invoke-Werkmap 'projectgegevens' @('-Code', $code))
Test-That 'ARC-02 projectgegevens shows the Hoofdmap (a reading verb, no question)' ($j.hoofdmap -eq $h) ($j | ConvertTo-Json -Compress)
Test-That 'ARC-03 projectgegevens lists the stored Categorieen and companies, so the helper uses them' (
    (@($j.categorieen) -join ',') -eq 'Akkoorden,Facturen,Offertes,Plannen,Vorderingen' -and @($j.firmas).Count -eq 1 -and $j.firmas[0].id -eq 1 -and
    $j.firmas[0].naam -eq 'Testdak Vermeulen') ($j | ConvertTo-Json -Compress -Depth 4)
$h2 = Join-Path $base 'nieuwe hoofdmap'; [void][IO.Directory]::CreateDirectory($h2)
$r = Invoke-Werkmap 'hoofdmap' @('-Map', $h2)
$dirs = @(([IO.File]::ReadAllText($localPath) | ConvertFrom-Json).permissions.additionalDirectories)
Test-That 'ARC-02 a moved Hoofdmap replaces that line' ($r.code -eq 0 -and $dirs -contains $h2 -and $dirs -notcontains $h -and @($dirs | Where-Object { $_ -eq $uitpak }).Count -eq 1) ($dirs -join ', ')
$settingsBefore = [IO.File]::ReadAllText($localPath)
foreach ($case in @(@('a Hoofdmap inside the work folder', (Join-Path $w 'klanten')), @('a work folder inside the Hoofdmap', $base),
        @('the work folder itself', $w), @('a folder that does not exist', (Join-Path $base 'weg')))) {
    $r = Invoke-Werkmap 'hoofdmap' @('-Map', $case[1])
    Test-That "ARC-02 refused with one Dutch line: $($case[0])" ($r.code -eq 1 -and $r.out -match '^Niet gedaan' -and @($r.out.Trim() -split "`n").Count -eq 1 -and
        [IO.File]::ReadAllText($localPath) -eq $settingsBefore -and (@(Get-Rows "SELECT waarde FROM instellingen WHERE sleutel = 'hoofdmap';")[0].waarde -eq $h2)) $r.out
}
[void](Invoke-Werkmap 'hoofdmap' @('-Map', $h))

# ---- ARC-02: only a symbolic link or a junction is a link; a cloud folder of OneDrive also carries a reparse point,
# but it is the folder itself (review 1 of TASK-20: the user's files are in OneDrive)
$junction = Join-Path $base 'koppeling naar hoofdmap'
[void](cmd /c mklink /J "$junction" "$h")
$r = Invoke-Werkmap 'hoofdmap' @('-Map', $junction)
Test-That 'ARC-02 a junction as Hoofdmap is refused' ($r.code -eq 1 -and $r.out -match 'koppeling') $r.out
$cloud = $null
if ($env:OneDrive -and [IO.Directory]::Exists($env:OneDrive)) {
    $cloud = @(Get-ChildItem -LiteralPath $env:OneDrive -Directory -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) | Select-Object -First 1
}
if ($cloud) {
    # Reads only the folder's attributes; the Hoofdmap is set back at once.
    $r = Invoke-Werkmap 'hoofdmap' @('-Map', $cloud.FullName)
    Test-That 'ARC-02 a OneDrive folder (a cloud reparse point, no link) is accepted as Hoofdmap' ($r.code -eq 0) $r.out
    [void](Invoke-Werkmap 'hoofdmap' @('-Map', $h))
} else { 'skip  ARC-02 a OneDrive folder: none with a cloud reparse point on this computer' }
[void][IO.Directory]::Delete($junction)

# ---- ARC-14, ARC-07, ARC-01: the search run copies nothing and returns the inventory; only an exact name, Projectcode
# or approved Alias finds a file; a typo or the address is a doubt, listed by name; another Klant's file is not listed
$s = Join-Path $base 'zoek-hoofdmap'
[void](Invoke-Werkmap 'klant' @('-Naam', 'Testklant Peterse'))
[void](Invoke-Werkmap 'project' @('-Klant', '2', '-Naam', 'Nieuwbouw Proefweg', '-Adres', 'Molenpad 7, 9999 Teststad'))
New-File "$s\Testklant Peeters\offerte ramen.pdf" 'Offerte ramen'
New-File "$s\diversen\THD12-TES vordering 2.pdf" 'Vordering 2'
New-File "$s\diversen\factuur testklant peters.pdf" 'Factuur met een tikfout in de naam'
New-File "$s\diversen\plan Testhoekdijk 12.pdf" 'Plan met het adres'
New-File "$s\diversen\Testklant Peterse offerte.pdf" 'Offerte van een andere klant'
New-File "$s\diversen\Nieuwbouw Proefweg meetstaat.pdf" 'Meetstaat van een ander project'
New-File "$s\diversen\scan 0042.pdf" 'Een scan zonder naam'
New-File "$s\diversen\al gekend.pdf" 'Vordering 1 van de testklant'
[void](Invoke-Werkmap 'alias' @('-Soort', 'klant', '-Id', '1', '-Naam', 'Peeters bouw'))
New-File "$s\diversen\bestelbon Peeters bouw.pdf" 'Bestelbon met een goedgekeurde Alias'
New-File "$base\buiten de hoofdmap\Testklant Peeters via koppeling.pdf" 'Achter een koppeling'
New-File "$s\diversen\offerte~2 Testklant Peeters.pdf" 'Een naam met een tilde'
New-File "$s\diversen\Testklant Peeters - Nieuwbouw Proefweg.pdf" 'De eigen klant en het project van een andere klant'
[void](cmd /c mklink /J "$s\koppeling" "$base\buiten de hoofdmap")
$z = [IO.Compression.ZipFile]::Open("$s\mails Testklant Peeters.zip", [IO.Compression.ZipArchiveMode]::Create)
foreach ($e in @(@('bijlagen/vordering 3.pdf', 'Vordering 3'), @('../buiten.pdf', 'een naam die uit de map wil'))) {
    $sw = New-Object IO.StreamWriter ($z.CreateEntry($e[0]).Open()); $sw.Write($e[1]); $sw.Dispose()
}
$z.Dispose()
$known = Join-Path $h 'vordering een.pdf'
[IO.File]::Copy($known, "$s\diversen\al gekend.pdf", $true)
[void](Invoke-Werkmap 'hoofdmap' @('-Map', $s))
$hoofdBefore = @{}; foreach ($f in Get-ChildItem -LiteralPath $s -Recurse -File) { $hoofdBefore[$f.FullName] = Get-Sha $f.FullName }
$werkBefore = @(Get-ChildItem -LiteralPath $w -Recurse -File | Where-Object { $_.Name -ne 'assistent.db' -and $_.DirectoryName -notlike "$claudeDir*" } | ForEach-Object { $_.FullName })
# The unpack folder is shared by every Project on this computer: only what this run adds counts.
$uitpakOthers = @(if ([IO.Directory]::Exists($uitpak)) { Get-ChildItem -LiteralPath $uitpak -Recurse -File | Where-Object { $_.FullName -notlike "$uitpak\THD12-TES\*" } | ForEach-Object { $_.FullName } })
$r = Invoke-Werkmap 'zoekronde' @('-Project', $code)
$j = Get-Json $r
$by = @{}; foreach ($b in @($j.bestanden)) { $by[[IO.Path]::GetFileName(($b.bron -split '>')[-1])] = $b }
$werkAfter = @(Get-ChildItem -LiteralPath $w -Recurse -File | Where-Object { $_.Name -ne 'assistent.db' -and $_.DirectoryName -notlike "$claudeDir*" } | ForEach-Object { $_.FullName })
Test-That 'ARC-14 the search run copies nothing' ($r.code -eq 0 -and ($werkAfter -join '|') -eq ($werkBefore -join '|')) "$($r.out) $($r.err)"
Test-That 'ARC-14 the exact Klant name in a folder name finds a file' ($by['offerte ramen.pdf'].match -eq 'gevonden') ($by['offerte ramen.pdf'] | ConvertTo-Json -Compress)
Test-That 'ARC-14 the exact Projectcode finds a file' ($by['THD12-TES vordering 2.pdf'].match -eq 'gevonden') ($by['THD12-TES vordering 2.pdf'] | ConvertTo-Json -Compress)
Test-That 'ARC-14 an approved Alias finds a file' ($by['bestelbon Peeters bouw.pdf'].match -eq 'gevonden') ($by['bestelbon Peeters bouw.pdf'] | ConvertTo-Json -Compress)
Test-That 'ARC-07 a typo is a doubt, listed by name with its spelling' ($by['factuur testklant peters.pdf'].match -eq 'twijfel' -and $by['factuur testklant peters.pdf'].reden -match 'peters') ($by['factuur testklant peters.pdf'] | ConvertTo-Json -Compress)
Test-That 'NAM-05 the address is a doubt, never a pick' ($by['plan Testhoekdijk 12.pdf'].match -eq 'twijfel' -and $by['plan Testhoekdijk 12.pdf'].reden -match 'adres') ($by['plan Testhoekdijk 12.pdf'] | ConvertTo-Json -Compress)
Test-That 'ARC-14 the file of another Klant with a like name is not listed' (-not $by.ContainsKey('Testklant Peterse offerte.pdf') -and $j.tellers.ander -ge 2) ($j.tellers | ConvertTo-Json -Compress)
Test-That 'ARC-14 the file of another Project is not listed' (-not $by.ContainsKey('Nieuwbouw Proefweg meetstaat.pdf'))
$mixed = $by['Testklant Peeters - Nieuwbouw Proefweg.pdf']
Test-That 'ARC-14 the own Klant and a Project of another Klant in one name: listed as a doubt, never counted away' ($mixed.match -eq 'twijfel' -and
    $mixed.reden -match 'ander project') ($mixed | ConvertTo-Json -Compress)
$tilde = @($j.overgeslagen | Where-Object { $_.bron -like '*offerte~2*' })
Test-That 'ARC-14 a path the copy run would refuse (a ~) is not in the list, but skipped with its reason' (-not $by.ContainsKey('offerte~2 Testklant Peeters.pdf') -and
    $tilde.Count -eq 1 -and $tilde[0].reden -match '~') ($j.overgeslagen | ConvertTo-Json -Compress)
Test-That 'ARC-01 a junction in the Hoofdmap is never followed' (-not $by.ContainsKey('Testklant Peeters via koppeling.pdf') -and $by.ContainsKey('offerte ramen.pdf')) (@($by.Keys) -join ', ')
Test-That 'ARC-14 a file with no name is listed as geen, for the first page' ($by['scan 0042.pdf'].match -eq 'geen') ($by['scan 0042.pdf'] | ConvertTo-Json -Compress)
Test-That 'ARC-05 a known fingerprint is marked bekend, with its copy' ($by['al gekend.pdf'].bekend -like 'klanten\*') ($by['al gekend.pdf'] | ConvertTo-Json -Compress)
$entry = $by['vordering 3.pdf']
Test-That 'ARC-01 a zip is unpacked in Windows temp; its files are in the inventory' ($entry.match -eq 'gevonden' -and $entry.bron -eq "$s\mails Testklant Peeters.zip>bijlagen/vordering 3.pdf" -and
    $entry.pad -like "$uitpak\*" -and [IO.File]::ReadAllText($entry.pad) -eq 'Vordering 3' -and $entry.vingerafdruk -eq (Get-Sha $entry.pad)) ($entry | ConvertTo-Json -Compress)
Test-That 'ARC-01 a name in a zip cannot climb out of the unpack folder' (@(Get-ChildItem -LiteralPath $uitpak -Recurse -File | Where-Object { $_.FullName -notlike "$uitpak\THD12-TES\*" -and $uitpakOthers -notcontains $_.FullName }).Count -eq 0 -and
    -not [IO.File]::Exists((Join-Path $uitpak 'buiten.pdf')))
$p = Get-Json (Invoke-Werkmap 'projectgegevens' @('-Code', $code))
Test-That 'ARC-09 the search run stores its date' ($p.laatste_zoektocht -eq (Get-Date).ToString('yyyy-MM-dd')) ($p | ConvertTo-Json -Compress)
$same = $true; foreach ($k in $hoofdBefore.Keys) { if (-not [IO.File]::Exists($k) -or (Get-Sha $k) -ne $hoofdBefore[$k]) { $same = $false } }
Test-That 'ARC-01 every Origineel keeps its fingerprint, name and place; nothing new in the Hoofdmap' ($same -and @(Get-ChildItem -LiteralPath $s -Recurse -File).Count -eq $hoofdBefore.Count)
$r = Invoke-Werkmap 'opruimen' @('-Project', $code)
Test-That 'ARC-01 the unpack folder is removed after the run' ($r.code -eq 0 -and -not [IO.Directory]::Exists("$uitpak\THD12-TES")) "$($r.out) $($r.err)"
[void](Invoke-Werkmap 'zoekronde' @('-Project', $code))
New-File "$uitpak\THD12-TES\achtergebleven.txt" 'van een vorige ronde die stopte'
[void](Invoke-Werkmap 'zoekronde' @('-Project', $code))
Test-That 'ARC-01 a search run first removes what a stopped run left' (-not [IO.File]::Exists("$uitpak\THD12-TES\achtergebleven.txt"))
$r = Invoke-Werkmap 'kopieer' @('-Project', $code, '-Lijst', "$s\mails Testklant Peeters.zip>bijlagen/vordering 3.pdf|Vorderingen|Vordering|3")
Test-That 'ARC-01 the copy run copies from the zip and removes the unpack folder' ((Get-Json $r).gekopieerd -eq 1 -and -not [IO.Directory]::Exists("$uitpak\THD12-TES")) "$($r.out) $($r.err)"
# Another Project of the same Klant: its file is not listed; a file with only the Klant name is a doubt now
[void](Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', 'Tuinhuis Molenveld', '-Code', 'TMV1-TES'))
New-File "$s\Testklant Peeters\Tuinhuis Molenveld\plan tuinhuis.pdf" 'Plan van het tuinhuis'
$j = Get-Json (Invoke-Werkmap 'zoekronde' @('-Project', $code))
$by = @{}; foreach ($b in @($j.bestanden)) { $by[[IO.Path]::GetFileName(($b.bron -split '>')[-1])] = $b }
Test-That 'ARC-14 the file of another Project of the same Klant is not listed' (-not $by.ContainsKey('plan tuinhuis.pdf')) ($j.tellers | ConvertTo-Json -Compress)
Test-That 'ARC-14 with two Projects, the Klant name alone is a doubt' ($by['offerte ramen.pdf'].match -eq 'twijfel' -and $by['offerte ramen.pdf'].reden -match 'projecten') ($by['offerte ramen.pdf'] | ConvertTo-Json -Compress)
Test-That 'ARC-14 the Projectcode still finds its file' ($by['THD12-TES vordering 2.pdf'].match -eq 'gevonden') ($by['THD12-TES vordering 2.pdf'] | ConvertTo-Json -Compress)
[void](Invoke-Werkmap 'opruimen' @('-Project', $code))
[IO.Directory]::Move($s, "$s-verhuisd")
$r = Invoke-Werkmap 'zoekronde' @('-Project', $code)
Test-That 'ARC-02 a moved Hoofdmap is asked again, in one line' ($r.code -eq 1 -and $r.out -match 'Kies je hoofdmap' -and @($r.out.Trim() -split "`n").Count -eq 1) $r.out

# TASK-110.18: PowerShell lets a later function of the same name replace an earlier one; the question page once did that
# to Get-KopieNaam and broke every copy run. No function name may be defined twice in the script.
$defs = @([regex]::Matches([IO.File]::ReadAllText($Script), '(?im)^function\s+([A-Za-z][\w-]*)') | ForEach-Object { $_.Groups[1].Value.ToLowerInvariant() })
$twice = @($defs | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Test-That 'ARC-04 no function of assistent.ps1 is defined twice (a copy of the name would replace the copy-name rule)' ($twice.Count -eq 0) ($twice -join ', ')

Remove-Item -LiteralPath $base -Recurse -Force
"$fail failed"
exit $(if ($fail -eq 0) { 0 } else { 1 })
