# Tests the words the user sees (TASK-65): the package texts use one word per meaning (no niveau, factuurregel,
# rekenscript, rapportscript), and the domain words in the headers and labels of the Excel sheets Overzicht and
# Fouten are each defined in GLOSSARY.md (build repo only; the public package has no glossary).
# The Excel file is made from a made-up work folder; every value here is made up; no dossier data.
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
$repo = Join-Path $PSScriptRoot '..\..'
$plugins = Join-Path $PSScriptRoot '..\plugins'

# ---- AC3: one word per meaning in every text of the package (not the tests)
$banned = @(
    @{ word = 'niveau'; use = 'zekerheid' }, @{ word = 'factuurregel'; use = 'regel van een factuur' },
    @{ word = 'rekenscript'; use = 'archiefscript' }, @{ word = 'rapportscript'; use = 'archiefscript' },
    @{ word = 'doe die controles'; use = 'doe die stappen eerst' })
$files = @(Get-ChildItem -LiteralPath $plugins -Recurse -File | Where-Object { $_.Extension -in '.md', '.ps1', '.json' })
Test-That 'TASK-65 the package texts are found' ($files.Count -ge 10) "$($files.Count) files"
foreach ($b in $banned) {
    $hits = @($files | Where-Object { [IO.File]::ReadAllText($_.FullName, [Text.Encoding]::UTF8) -match ('(?i)' + [regex]::Escape($b.word)) } | ForEach-Object { $_.Name })
    Test-That "TASK-65 AC3 no '$($b.word)' in the package texts (say: $($b.use))" ($hits.Count -eq 0) ($hits -join ', ')
}
$skill = [IO.File]::ReadAllText((Join-Path $plugins 'assistent-expertise\skills\expert\SKILL.md'), [Text.Encoding]::UTF8)
Test-That 'TASK-65 AC3 the Expert text says zekerheid and archiefscript, and names a Factuur line a regel van een factuur' ($skill -match 'fouten met zekerheid vraag' -and $skill -match 'Elke fout heeft een zekerheid' -and $skill -match 'het archiefscript' -and $skill -match 'regel van een factuur') ''

# ---- AC2: the domain words of the sheets Overzicht and Fouten are in GLOSSARY.md (build repo only)
if (-not [IO.File]::Exists((Join-Path $repo 'GLOSSARY.md'))) {
    "skip  GLOSSARY.md is not in this tree (the public package)"
    "$fail failed"; if ($fail) { exit 1 }; exit 0
}
$glossary = [IO.File]::ReadAllText((Join-Path $repo 'GLOSSARY.md'), [Text.Encoding]::UTF8)
$terms = @([regex]::Matches($glossary, '(?m)^\*\*([^*]+)\*\*:\s*$') | ForEach-Object { $_.Groups[1].Value })
$termWords = @($terms | ForEach-Object { $_.ToLowerInvariant().Split(' ') } | Sort-Object -Unique)
# A word of a sheet is a domain word when it starts with a glossary word (Fouten, Vorderingen, Posten, Offertes).
function Test-Defined([string]$word) {
    $w = $word.ToLowerInvariant()
    foreach ($t in $termWords) {
        if ($t.Length -lt 4) { continue }
        $forms = @($t, ($t -replace 'uur$', 'uren'), ($t -replace 'aag$', 'agen'))
        foreach ($f in $forms) { if ($w.StartsWith($f)) { return $true } }
    }
    return $false
}
# Plain words of the sheets: column names, units and small words that are no domain term. A new word must be defined in
# the glossary or named here on purpose.
$plain = @('Nr', 'Pagina', 'Wat', 'er', 'staat', 'Juiste', 'waarde', 'Bedrag', 'Waarom', 'Antwoord', 'Excl', 'Incl', 'btw', 'Totaal', 'Totalen', 'de',
    'het', 'een', 'van', 'dat', 'die', 'wat', 'bij', 'ja', 'nee', 'zie', 'op', 'is', 'en', 'of', 'met', 'niet', 'geen', 'zonder', 'wacht', 'hangt',
    'wordt', 'sluit', 'haar', 'hij', 'besliste', 'waarschijnlijk', 'open', 'waarvan', 'beantwoord', 'meetellen', 'meetelt',
    'grootste', 'eerst', 'bewijzen', 'bewijst', 'erbij', 'aan', 'problemen',
    'gevonden', 'mislukt', 'volledig', 'deel', 'delen', 'gelezen', 'bedragen', 'kloppen', 'pas', 'als', 'ze', 'opgelost', 'zijn', 'hieronder', 'dit',
    'Vragen', 'af', 'Claude', 'blad', 'dan', 'in', 'volgende', 'zeg', 'elk', 'elke', 'gekoppeld')
if (-not $env:ASSISTENT_SQLITE3) { exit 1 }
Add-Type -AssemblyName System.IO.Compression
Add-Type -Namespace TestWoorden -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestWoorden.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('woorden-test-' + [guid]::NewGuid().ToString('N'))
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
[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Verbouwing', '-Code', 'TS65-PRO'))
$fp = 'c6' * 32
[void](Invoke-Werkmap 'document' @('-Project', 'TS65-PRO', '-Vingerafdruk', $fp, '-Kopie', 'Offertes\offerte-a.pdf', '-Datum', '2026-01-10'))
# One Fout of each Zekerheid, so the sheets show every level: Zeker, Vermoeden and Vraag (the verb stores the first two; Vraag is set in the database).
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp, '-Pagina', '1', '-WatErStaat', 'a', '-Juist', 'b', '-Bedrag', '1000', '-Waarom', 'c'))
[void](Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp, '-Pagina', '2', '-WatErStaat', 'd', '-Bedrag', '2000', '-Waarom', 'e', '-Zekerheid', 'vermoeden', '-Tekst', 'Klopt dit?'))
$vId = [regex]::Match((Invoke-Werkmap 'fout' @('-Vingerafdruk', $fp, '-Pagina', '3', '-WatErStaat', 'f', '-Bedrag', '3000', '-Waarom', 'g', '-Zekerheid', 'vermoeden', '-Tekst', 'Wat is afgesproken?')).out, 'Fout (\d+)').Groups[1].Value
$upd = & $env:ASSISTENT_SQLITE3 (Join-Path $w 'assistent.db') "UPDATE fouten SET zekerheid = 'vraag' WHERE id = $vId; SELECT zekerheid FROM fouten WHERE id = $vId;"
Test-That 'TASK-65 AC2 the made-up Fout is set to Vraag' ($LASTEXITCODE -eq 0 -and $vId -and ([string]$upd).Trim() -ceq 'vraag') "id=$vId got=$upd"
$xlsx = Join-Path $w 'rapport.xlsx'
$r = Invoke-Werkmap 'excel' @('-Project', 'TS65-PRO', '-Bestand', $xlsx)
Test-That 'TASK-65 AC2 the Excel file is written' ($r.code -eq 0 -and [IO.File]::Exists($xlsx)) (Show $r)
$cellJson = (Invoke-Ps $Lees @($xlsx, '-Json')).out
$cells = $cellJson | ConvertFrom-Json
# The fixed words of the sheets: the whole Fouten sheet above its first Fout (note and column headers), and the labels in
# column A of Overzicht (not the title, and not the rows that carry a Document or a Fout of this project).
$foutHead = @($cells | Where-Object { $_.blad -eq 'Fouten' -and [int]($_.cel -replace '^[A-Z]+', '') -in 2, 3 } | ForEach-Object { [string]$_.waarde })
$overLabels = @($cells | Where-Object { $_.blad -eq 'Overzicht' -and $_.cel -match '^A([0-9]+)$' -and [int]$Matches[1] -gt 1 } | ForEach-Object { [string]$_.waarde } |
    Where-Object { $_ -and $_ -notmatch '^(Vermoeden [0-9]+|Open vraag):' -and $_ -notmatch '\.pdf' -and $_ -notmatch '^Vordering [0-9]' })
Test-That 'TASK-65 AC2 the sheets show their fixed words' ($foutHead.Count -ge 13 -and $overLabels.Count -ge 5) "$($foutHead.Count) / $($overLabels.Count)"
$sheetText = ($foutHead + $overLabels) -join "`n"
# Overzicht is the name of sheet 1: the one word allowed (TASK-118).
$exceptions = @('Overzicht')
$words = @([regex]::Matches($sheetText, '[A-Za-z][A-Za-z]+') | ForEach-Object { $_.Value } | Sort-Object -Unique)
$plainLower = @($plain | ForEach-Object { $_.ToLowerInvariant() })
$unknown = @($words | Where-Object { $plainLower -notcontains $_.ToLowerInvariant() -and $_ -notin $exceptions -and -not (Test-Defined $_) })
Test-That 'TASK-65 AC2 every word of the Overzicht and Fouten sheets is a defined term, a plain column word or the named exception' ($unknown.Count -eq 0) ($unknown -join ', ')
# Each level and sheet term the sheets show is a term of the glossary, as a defined entry (not only in a sentence).
foreach ($t in @('Zeker', 'Vermoeden', 'Vraag', 'Fout', 'Zekerheid', 'Afhandeling', 'Correctie', 'Document', 'Offerte', 'Vordering', 'Factuur', 'Post', 'Regel', 'Nagekeken', 'Controle', 'Niet meegeteld', 'Meerwerk', 'Minwerk', 'Rapport', 'Afspraak', 'Gesloten', 'Gebruiker')) {
    Test-That "TASK-65 AC2 GLOSSARY.md defines $t" ($terms -ccontains $t) ''
}
foreach ($t in @('Zeker', 'Vermoeden', 'Vraag', 'Zekerheid', 'Afhandeling', 'Correctie', 'Nagekeken')) {
    Test-That "TASK-65 AC2 the sheets show $t" ($sheetText -match "(?i)$t") ''
}
Test-That 'TASK-118 AC1 the word Overzicht stays only as the name of sheet 1' (@($cells | Where-Object { $_.blad -eq 'Overzicht' }).Count -gt 0) ''
# AC1: each new term of the light plan has a definition and an Avoid line.
foreach ($t in @('Vraag', 'Zekerheid', 'Lezing', 'Herlezing', 'Leesstaat', 'Gat', 'Leesprobleem', 'Regel', 'Nagekeken', 'Gesloten', 'Aanrekenen', 'Controle', 'Startcontrole', 'Overzicht', 'Firma', 'Eigen bedrijf', 'Gebruiker', 'Archiefscript')) {
    $m = [regex]::Match($glossary, '(?ms)^\*\*' + [regex]::Escape($t) + '\*\*:\r?\n(.+?)\r?\n_Avoid_: \S')
    Test-That "TASK-65 AC1 GLOSSARY.md: $t has a definition and an Avoid line" ($m.Success) ''
}
$gl = $glossary
$vr = [regex]::Match($gl, '(?ms)^\*\*Vraag\*\*:(.*?)\r?\n\r?\n').Groups[1].Value
$rv = [regex]::Match($gl, '(?ms)^\*\*Regelvraag\*\*:\r?\n(.*?)\r?\n_Avoid_: \S').Groups[1].Value
Test-That 'TASK-118 AC2 GLOSSARY.md: the Vraag entry names the row "Vragen: n, waarvan k open"; Regelvraag is its own term (no Fout)' ($vr -match 'Vragen: n, waarvan k open' -and $rv -match 'no \*\*Fout\*\*') "$vr | $rv"
$ov = [regex]::Match($gl, '(?ms)^\*\*Overzicht\*\*:(.*?)\r?\n\r?\n').Groups[1].Value
Test-That 'TASK-118 AC1 GLOSSARY.md: Overzicht is allowed only as the name of Excel sheet 1, the workbook is het Excel-bestand' ($ov -match 'only as the name of' -and $ov -match 'sheet 1' -and $ov -match 'het Excel-bestand') $ov
Test-That 'TASK-65 AC1 the glossary keeps the decisions: Fout is the group with three levels, Gebruiker and Eigen bedrijf are the words of the package texts' (
    [regex]::Match($gl, '(?ms)^\*\*Fout\*\*:(.*?)\r?\n\r?\n').Groups[1].Value -match 'Zeker.*Vermoeden.*Vraag' -and
    [regex]::Match($gl, '(?ms)^\*\*Gebruiker\*\*:(.*?)\r?\n\r?\n').Groups[1].Value -match 'package texts' -and [regex]::Match($gl, '(?ms)^\*\*Eigen bedrijf\*\*:(.*?)\r?\n\r?\n').Groups[1].Value -match 'package texts') ''
if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
