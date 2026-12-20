# Tests the name verbs of scripts\assistent.ps1 at seam S2 (NAM-01 to NAM-05, STA-03, DB-02): finding Klanten,
# Projects, companies and Categorieen, the bundled list of doubts, Aliases and the Projectcode.
# The rule (plan section 11, NAM-01): a pick (gevonden) only when the whole input is an exact name, Projectcode or
# approved Alias; every other match, also a name inside longer text, is a doubt (twijfel) with its candidates; nieuw
# only when nothing is close.
# Every name here is made up; each shows one case of plan section 11 (the dossier's own spellings stay private).
# Windows PowerShell 5.1 compatible; ASCII only (accents are built from char codes).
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
$eGrave = [char]0x00E8
Add-Type -Namespace TestNamen -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestNamen.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('namen-test-' + [guid]::NewGuid().ToString('N'))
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
function New-Ding([string]$verb, [string[]]$rest) {
    $r = Invoke-Werkmap $verb $rest
    if ($r.code -eq 0 -and $r.out -match '^\S+ (\d+) ') { return $Matches[1] } else { return "geen: $($r.out) $($r.err)" }
}
function Get-Zoek([string]$soort, [string]$invoer) { return (Invoke-Werkmap 'zoek' @('-Soort', $soort, '-Naam', $invoer)).out | ConvertFrom-Json }
# One result as "uitkomst: name1 | name2" (the candidates in the script's order).
function Format-Uitkomst($z) { return "$($z.uitkomst): " + (@($z.kandidaten | ForEach-Object { $_.naam }) -join ' | ') }
# Many inputs in one call of the bulk verb (NAM-05): one line per input, as Format-Uitkomst gives it.
$lijstNr = 0
function Find-Lijst([string]$soort, [string[]]$invoer) {
    $script:lijstNr++
    $f = Join-Path $base "lijst$script:lijstNr.json"
    [IO.File]::WriteAllText($f, (ConvertTo-Json @($invoer) -Compress), (New-Object Text.UTF8Encoding $false))
    $r = Invoke-Werkmap 'zoeklijst' @('-Soort', $soort, '-Bestand', $f)
    if ($r.code -ne 0) { return @("fout: $($r.out) $($r.err)") }
    return @(($r.out | ConvertFrom-Json) | ForEach-Object { $_ } | ForEach-Object { Format-Uitkomst $_ })
}
# Checks a set of inputs in one call: each input must give its expected line.
function Test-Lijst([string]$soort, [string]$what, [Collections.IDictionary]$expected) {
    $keys = @($expected.Keys)
    $got = @(Find-Lijst $soort $keys)
    for ($i = 0; $i -lt $keys.Count; $i++) {
        $g = if ($i -lt $got.Count) { $got[$i] } else { '(geen)' }
        $e = $expected[$keys[$i]]
        $ok = if ($e -is [scriptblock]) { & $e $g } else { $g -ceq $e }
        Test-That "$what '$($keys[$i])'" $ok "got: $g"
    }
}
$noPick = { param($g) $g -match '^twijfel: ' }

[void](Invoke-Werkmap 'aanmaken')

# ---- NAM-01: exact = the same words in the same order; case, accents and & - , between them do not count
$klant = "Ter Beke - Lef${eGrave}vre"
$k1 = New-Ding 'klant' @('-Naam', $klant)
Test-That 'NAM-01 a Klant is made' ($k1 -match '^\d+$') $k1
Test-Lijst 'klant' 'NAM-01 exact, so picked:' ([ordered]@{
    "Ter Beke - Lef${eGrave}vre" = "gevonden: $klant"; 'ter beke - lefevre' = "gevonden: $klant"; 'TER BEKE & LEFEVRE' = "gevonden: $klant"
    'Ter Beke, Lefevre' = "gevonden: $klant"; 'Ter Beke-Lefevre' = "gevonden: $klant"; "  Ter Beke - Lef${eGrave}vre. " = "gevonden: $klant"
})
Test-Lijst 'klant' 'NAM-01 other spacing or order is a doubt, never a pick:' ([ordered]@{
    'Terbeke - Lefevre' = "twijfel: $klant"; 'Terbeke-Lefevre' = "twijfel: $klant"; 'Ter Beke Lefevre' = "twijfel: $klant"
    'Lefevre - Ter Beke' = "twijfel: $klant"; 'TerBeke Lefevre' = "twijfel: $klant"
})

# ---- NAM-01: only the whole input picks; a name inside longer text is a doubt with that name as first candidate
foreach ($n in @('Vos', 'Els Vos', 'Ho', 'Anna Ho Van Dam', 'Maes')) { [void](New-Ding 'klant' @('-Naam', $n)) }
Test-Lijst 'klant' 'NAM-01 the exact whole input still picks:' ([ordered]@{ 'Vos' = 'gevonden: Vos'; 'els vos' = 'gevonden: Els Vos'; 'Ho' = 'gevonden: Ho' })
Test-Lijst 'klant' 'NAM-01 an exact name inside longer text is a doubt, that name first:' ([ordered]@{
    "Offerte voor Ter Beke - Lef${eGrave}vre, Teststad" = "twijfel: $klant"; 'Factuur Maes 2024' = 'twijfel: Maes'
})
Test-Lijst 'klant' 'NAM-01 a shared or short surname in longer text is a doubt:' ([ordered]@{
    'Jan Vos' = 'twijfel: Vos | Els Vos'; 'Mevrouw Vos, Proefstad' = 'twijfel: Vos | Els Vos'; 'Jan Ho' = 'twijfel: Ho | Anna Ho Van Dam'
    'Factuur Els Vos' = 'twijfel: Els Vos | Vos'
})
Test-Lijst 'klant' 'NAM-01 words apart, in another order or inside a longer word: a doubt:' ([ordered]@{
    "Jan Ter Beke - Els Lef${eGrave}vre" = $noPick; 'Ter werken aan de Beke' = $noPick; 'Lefevre Els - Ter Beke Jan' = $noPick
    'Terbekelaan' = "twijfel: $klant"; 'Ter Beke-Lefevre-Wouters' = "twijfel: $klant"
})

# ---- NAM-02: every other match is a doubt with its candidates; nieuw only when nothing is close
Test-Lijst 'klant' 'NAM-02 a part or a typo is a doubt, never a pick:' ([ordered]@{
    'Terbek' = "twijfel: $klant"; 'Lefevre' = "twijfel: $klant"; 'Lefevrre' = "twijfel: $klant"; 'Terbkee' = "twijfel: $klant"
    'Van' = 'twijfel: Anna Ho Van Dam'; 'Vis' = 'twijfel: Vos | Els Vos'; 'Maas' = 'twijfel: Maes'
})
Test-Lijst 'klant' 'NAM-02 nothing close is nieuw:' ([ordered]@{ 'Tarbaka' = 'nieuw: '; 'Ten' = 'nieuw: '; 'Pauwels' = 'nieuw: ' })
$z = Get-Zoek 'klant' 'Pauwels'
Test-That 'NAM-02 nieuw offers a new Klant' ($z.uitkomst -ceq 'nieuw' -and $z.vraag -ceq 'Nieuwe klant aanmaken?' -and @($z.kandidaten).Count -eq 0) ($z | ConvertTo-Json -Compress)
$z = Get-Zoek 'klant' 'Jan Vos'
Test-That 'NAM-02 a doubt asks with all its candidates' ($z.uitkomst -ceq 'twijfel' -and $z.vraag -ceq 'Bedoel je Vos of Els Vos?') ($z | ConvertTo-Json -Compress)

# ---- NAM-05: the bulk verb takes many names and gives one list back: per input gevonden, twijfel or nieuw
$f = Join-Path $base 'inventaris.txt'
[IO.File]::WriteAllText($f, "Factuur Maes 2024`r`n`r`nJan Vos`nPauwels`nTer Beke - Lef${eGrave}vre`n", (New-Object Text.UTF8Encoding $false))
$r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Bestand', $f)
$lijst = @(); try { $lijst = @(($r.out | ConvertFrom-Json) | ForEach-Object { $_ }) } catch { }
Test-That 'NAM-05 one name per line: one JSON list, one result per name, in order, empty lines left out' ($r.code -eq 0 -and $r.out.Trim().StartsWith('[') -and
    (@($lijst | ForEach-Object { "$($_.invoer)=$($_.uitkomst)" }) -join ';') -ceq "Factuur Maes 2024=twijfel;Jan Vos=twijfel;Pauwels=nieuw;Ter Beke - Lef${eGrave}vre=gevonden") "code=$($r.code) out=$($r.out)"
$maes = @($lijst | Where-Object { $_.invoer -ceq 'Factuur Maes 2024' })
Test-That 'NAM-05 a name inside a list line is a doubt with that name as first candidate' ($maes.Count -eq 1 -and $maes[0].uitkomst -ceq 'twijfel' -and $maes[0].kandidaten[0].naam -ceq 'Maes') ($maes | ConvertTo-Json -Compress -Depth 5)
$twijfels = @($lijst | Where-Object { $_.uitkomst -ceq 'twijfel' -and $_.invoer -ceq 'Jan Vos' })
Test-That 'NAM-05 a doubt in the list carries its candidates and its question, for one question block' (@($lijst | Where-Object { $_.uitkomst -ceq 'twijfel' }).Count -eq 2 -and
    (@($twijfels[0].kandidaten | ForEach-Object { $_.naam }) -join '|') -ceq 'Vos|Els Vos' -and $twijfels[0].vraag -ceq 'Bedoel je Vos of Els Vos?' -and $twijfels[0].soort -ceq 'klant') ($twijfels | ConvertTo-Json -Compress -Depth 5)
$z = Get-Zoek 'klant' 'Jan Vos'
Test-That 'NAM-05 the list gives the same result as zoek for one name' (($z | ConvertTo-Json -Compress -Depth 5) -ceq ($twijfels[0] | ConvertTo-Json -Compress -Depth 5)) ($z | ConvertTo-Json -Compress -Depth 5)
$r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Lijst', "Jan Vos`n`nPauwels`nTer Beke - Lef${eGrave}vre")
$inline = @(); try { $inline = @(($r.out | ConvertFrom-Json) | ForEach-Object { $_ }) } catch { }
Test-That 'NAM-05, ARC-14 the names can come inline with -Lijst, one per line (a helper without a write tool)' ($r.code -eq 0 -and
    (@($inline | ForEach-Object { "$($_.invoer)=$($_.uitkomst)" }) -join ';') -ceq "Jan Vos=twijfel;Pauwels=nieuw;Ter Beke - Lef${eGrave}vre=gevonden") "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Lijst', 'Vos', '-Bestand', $f)
Test-That 'NAM-05 -Lijst and -Bestand together are refused' ($r.code -eq 1 -and $r.out -match 'Niet gedaan' -and $r.out -notmatch 'gevonden') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Lijst', ' - ')
Test-That 'NAM-05 an inline name without letters or digits is refused' ($r.code -eq 1 -and $r.out -match 'naam 1') "code=$($r.code) out=$($r.out)"
$got = @(Find-Lijst 'klant' @('Jan Vos'))
Test-That 'NAM-05 a JSON list of one name works' ($got.Count -eq 1 -and $got[0] -ceq 'twijfel: Vos | Els Vos') ($got -join ' / ')
foreach ($bad in @(@{ t = '["Maes", " - "]'; why = 'a name without letters or digits'; m = 'naam 2' }, @{ t = '["Maes", 3]'; why = 'a JSON item that is no text'; m = 'alleen teksten' },
        @{ t = '[]'; why = 'an empty JSON list'; m = 'leeg' }, @{ t = ' '; why = 'an empty file'; m = 'leeg' }, @{ t = '["Maes"'; why = 'broken JSON'; m = 'geen geldige' })) {
    [IO.File]::WriteAllText($f, $bad.t)
    $r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Bestand', $f)
    Test-That "NAM-05 $($bad.why) refuses the list, nothing searched" ($r.code -eq 1 -and $r.out -match $bad.m -and $r.out -notmatch 'gevonden') "code=$($r.code) out=$($r.out)"
}
foreach ($pad in @('inventaris.txt', (Join-Path $base 'bestaat-niet.txt'))) {
    $r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Bestand', $pad)
    Test-That "NAM-05 a list path that is not full or does not exist is refused ('$pad')" ($r.code -eq 1 -and $r.out -match 'volledige pad') "code=$($r.code) out=$($r.out)"
}
$r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klanten', '-Bestand', $f)
Test-That 'NAM-05 an unknown kind is refused' ($r.code -eq 1 -and $r.out -match 'kies klant') "code=$($r.code) out=$($r.out)"

# ---- NAM-03: the user's pick from the list becomes an Alias; that spelling is then found without a question
$batch = @('Terbeke - Lefevre', 'Ter Beke Lefevre', 'Terbek')
Test-That 'NAM-03 the first time, each new spelling is a doubt' ((@(Find-Lijst 'klant' $batch) -join ';') -ceq ((@($batch | ForEach-Object { "twijfel: $klant" })) -join ';'))
foreach ($b in $batch) {
    $r = Invoke-Werkmap 'alias' @('-Soort', 'klant', '-Id', $k1, '-Naam', $b)
    Test-That "NAM-03 the pick '$b' is stored as an Alias" ($r.code -eq 0 -and $r.out -match 'Alias') "code=$($r.code) out=$($r.out) err=$($r.err)"
}
Test-Lijst 'klant' 'NAM-03 after the pick, found without a question:' ([ordered]@{
    'Terbeke - Lefevre' = "gevonden: $klant"; 'TERBEKE & LEFEVRE' = "gevonden: $klant"; 'Ter Beke Lefevre' = "gevonden: $klant"; 'terbek' = "gevonden: $klant"
    'Offerte Terbeke - Lefevre, Teststad' = "twijfel: $klant"; 'Terbeke Lefevre' = "twijfel: $klant"
})
$r = Invoke-Werkmap 'alias' @('-Soort', 'klant', '-Id', $k1, '-Naam', 'TERBEK')
Test-That 'NAM-03 an Alias that is already there is not stored again' ($r.code -eq 0 -and $r.out -notmatch 'bewaard' -and $r.out -match 'al') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'alias' @('-Soort', 'klant', '-Id', '999', '-Naam', 'Iets')
Test-That 'NAM-03 an Alias for a Klant that does not exist is refused' ($r.code -eq 1 -and $r.out -match 'geen Klant 999') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'alias' @('-Soort', 'Klant', '-Id', $k1, '-Naam', 'Iets')
Test-That 'NAM-03 an unknown kind is refused' ($r.code -eq 1 -and $r.out -match 'kies klant') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'alias' @('-Soort', 'klant', '-Id', $k1, '-Naam', ' - & ')
Test-That 'NAM-03 an Alias without letters or digits is refused' ($r.code -eq 1) "code=$($r.code) out=$($r.out)"
$got = @((Format-Uitkomst (Get-Zoek 'klant' 'Terbekk')), (Format-Uitkomst (Get-Zoek 'klant' 'Terbekk'))) -join ' / '
Test-That 'NAM-02 a search never stores a spelling: asked again, a typo stays a doubt' ($got -ceq "twijfel: $klant / twijfel: $klant") $got

# ---- NAM-04: a company under its name and its old name (an Alias); the same rules for companies and Categorieen
$f1 = New-Ding 'firma' @('-Naam', 'Vandoren')
Test-That 'NAM-04 a company is made' ($f1 -match '^\d+$') $f1
$r = Invoke-Werkmap 'alias' @('-Soort', 'firma', '-Id', $f1, '-Naam', 'Pro Bouw')
Test-That 'NAM-04 its old name is kept as an Alias' ($r.code -eq 0) "code=$($r.code) out=$($r.out)"
Test-Lijst 'firma' 'NAM-04 the name and the old name find the company; inside longer text it is the first candidate:' ([ordered]@{
    'Vandoren' = 'gevonden: Vandoren'; 'VANDOREN.' = 'gevonden: Vandoren'; 'Vandoren Renovaties' = 'twijfel: Vandoren'; 'Pro Bouw' = 'gevonden: Vandoren'
    'Pro Bouw BV' = 'twijfel: Vandoren'; 'PRO-BOUW' = 'twijfel: Vandoren'; 'Van Doren' = 'twijfel: Vandoren'; 'Vandooren' = 'twijfel: Vandoren'
    'Van de schuur tot Doren' = 'twijfel: Vandoren'; 'Pro forma voor bouw' = 'twijfel: Vandoren'
})
$f2 = New-Ding 'firma' @('-Naam', 'Bouwbedrijf De Ridder & Zonen')
$r = Invoke-Werkmap 'alias' @('-Soort', 'firma', '-Id', $f2, '-Naam', 'Vandoren')
Test-That 'NAM-03 an Alias that is the name of another company is refused' ($r.code -eq 1 -and $r.out -match 'Vandoren' -and (Format-Uitkomst (Get-Zoek 'firma' 'Vandoren')) -ceq 'gevonden: Vandoren') "code=$($r.code) out=$($r.out)"
Test-Lijst 'firma' 'NAM-01 with a second company close to a word, longer text is a doubt:' ([ordered]@{
    'Pro Bouw BV' = 'twijfel: Vandoren | Bouwbedrijf De Ridder & Zonen'; 'De Ridder' = 'twijfel: Bouwbedrijf De Ridder & Zonen'
    'Bouwbedrijf De Ridder - Zonen' = 'gevonden: Bouwbedrijf De Ridder & Zonen'
})
$r = Invoke-Werkmap 'firma' @('-Naam', 'vandoren')
Test-That 'NAM-04 a second company with the same name is refused' ($r.code -eq 1 -and $r.out -match 'bestaat al') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'zoek' @('-Soort', 'klanten', '-Naam', 'Vandoren')
Test-That 'zoek refuses an unknown kind' ($r.code -eq 1 -and $r.out -match 'kies klant') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'zoek' @('-Soort', 'firma', '-Naam', ' & ')
Test-That 'zoek refuses an input without letters or digits' ($r.code -eq 1 -and $r.out -match 'letters of cijfers') "code=$($r.code) out=$($r.out)"
[void](New-Ding 'categorie' @('-Naam', 'Offertes'))
[void](New-Ding 'categorie' @('-Naam', 'Facturen'))
Test-Lijst 'categorie' 'NAM-01 Categorieen by the same rule:' ([ordered]@{
    'OFFERTES' = 'gevonden: Offertes'; 'Offertes en meetstaten' = 'twijfel: Offertes'; 'Ofertes' = 'twijfel: Offertes'; 'Factuur' = 'twijfel: Facturen'
    'Plannen' = 'nieuw: '; 'Offertes en facturen' = 'twijfel: Offertes | Facturen'
})
$z = Get-Zoek 'categorie' 'Plannen'
Test-That 'NAM-02 nothing close offers a new Categorie' ($z.uitkomst -ceq 'nieuw' -and $z.vraag -ceq 'Nieuwe categorie aanmaken?') ($z | ConvertTo-Json -Compress)

# ---- STA-03: the Projectcode is street initials + house number + 3 letters of the town; an existing code gets -2
# Worked by hand from the rule: Test-hoek-dijk 12, Teststad -> THD12-TES. Every street and town here is made up.
$straat = 'Testhoekdijk'
$k2 = New-Ding 'klant' @('-Naam', 'Wouters')
$r = Invoke-Werkmap 'projectcode' @('-Adres', "$straat 12, 8500 Teststad")
Test-That 'STA-03 the Projectcode comes from the address' ($r.code -eq 0 -and $r.out.Trim() -ceq 'Projectcode: THD12-TES') "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'project' @('-Klant', $k1, '-Naam', "$straat 12", '-Adres', "$straat 12, 8500 Teststad")
Test-That 'STA-03 a new Project gets its code without asking' ($r.code -eq 0 -and $r.out -match "Projectcode 'THD12-TES'") "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'project' @('-Klant', $k2, '-Naam', 'Badkamer boven', '-Adres', "$straat 12 bus 2, 8500 Teststad")
Test-That 'STA-03 an existing code gets -2' ($r.code -eq 0 -and $r.out -match "Projectcode 'THD12-TES-2'") "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'projectcode' @('-Adres', "$straat 12, 8500 Teststad")
Test-That 'STA-03 a third clash gets -3' ($r.out.Trim() -ceq 'Projectcode: THD12-TES-3') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'project' @('-Klant', $k1, '-Naam', 'Zolder')
Test-That 'STA-03 no address and no code: the Project is refused, nothing asked' ($r.code -eq 1 -and $r.out -match 'Projectcode') "code=$($r.code) out=$($r.out)"
$kerk = 'Beukenpad'
$r = Invoke-Werkmap 'project' @('-Klant', $k1, '-Naam', "$kerk 5 badkamer", '-Adres', "$kerk 5, 8500 Teststad")
Test-That 'STA-03 the address comes before the Project name' ($r.code -eq 0 -and $r.out -match "Projectcode 'BP5-TES'") "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'project' @('-Klant', $k1, '-Naam', 'Verbouwing 2024 Proefstad')
Test-That 'STA-03 a name without a postcode or a street is no address' ($r.code -eq 1 -and $r.out -match 'Projectcode') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'projectcode' @('-Adres', "Grote Markt 3a, 9700 Voorbeeldstad")
Test-That 'STA-03 two words of a street and a house number with a letter' ($r.out.Trim() -ceq 'Projectcode: GM3A-VOO') "code=$($r.code) out=$($r.out)"

# ---- NAM-01 for Projects: an exact name or Projectcode picks; a part, an address, a town or a look-alike code is a doubt
Test-Lijst 'project' 'NAM-01 Project:' ([ordered]@{
    'THD12-TES' = "gevonden: $straat 12"; 'thd12 - tes' = "gevonden: $straat 12"; "$straat 12" = "gevonden: $straat 12"; "${straat}_12" = "gevonden: $straat 12"
    'THD12-TES-2' = 'gevonden: Badkamer boven'; 'thd12 tes' = { param($g) $g -match "^twijfel: $straat 12 \|" }
    "$straat 12, 8500 Teststad" = { param($g) $g -match "^twijfel: $straat 12 \| Badkamer boven" }; 'THD12' = "twijfel: $straat 12 | Badkamer boven"
    'THD12-TES-3' = $noPick; 'Teststad' = $noPick; '12' = $noPick; 'Badkamer' = "twijfel: Badkamer boven | $kerk 5 badkamer"; 'Testhoekdyk 12' = $noPick
    "Offerte $straat 12" = $noPick
})
$z = Get-Zoek 'project' 'THD12-TES'
Test-That 'NAM-01 a found Project shows its Klant and code' ($z.kandidaten[0].klant -ceq $klant -and $z.kandidaten[0].code -ceq 'THD12-TES') ($z | ConvertTo-Json -Compress)

# ---- DB-02: two Klanten with one name both show, with their Projects
$k3 = New-Ding 'klant' @('-Naam', $klant)
[void](Invoke-Werkmap 'project' @('-Klant', $k3, '-Naam', 'Tuinhuis', '-Code', 'TH1-PRO'))
$z = Get-Zoek 'klant' "ter beke - lef${eGrave}vre"
$shown = @($z.kandidaten | ForEach-Object { "$($_.id):" + (@($_.projecten | ForEach-Object { $_.code }) -join ',') }) -join ' '
Test-That 'DB-02 two Klanten with one name are a doubt with both, each with its Projects' ($z.uitkomst -ceq 'twijfel' -and $shown -ceq "${k1}:THD12-TES,BP5-TES ${k3}:TH1-PRO" -and
    $z.vraag -ceq "Bedoel je $klant (THD12-TES, BP5-TES) of $klant (TH1-PRO)?") ($z | ConvertTo-Json -Compress -Depth 5)
[void](Invoke-Werkmap 'project' @('-Klant', $k3, '-Naam', 'Badkamer boven', '-Code', 'BB1-PRO'))
$z = Get-Zoek 'project' 'Badkamer boven'
Test-That 'DB-02 two Projects with one name are a doubt, each named with its code' ($z.uitkomst -ceq 'twijfel' -and $z.vraag -ceq "Bedoel je Badkamer boven (THD12-TES-2) of Badkamer boven (BB1-PRO) of $kerk 5 badkamer (BP5-TES)?") ($z | ConvertTo-Json -Compress -Depth 5)

# STA-03: without an address, a Project name that reads as one (a known street part) gives the code
$r = Invoke-Werkmap 'project' @('-Klant', $k3, '-Naam', "$straat 14 Proefstad")
Test-That 'STA-03 a Project name with a street gives the code when there is no address' ($r.code -eq 0 -and $r.out -match "Projectcode 'THD14-PRO'") "code=$($r.code) out=$($r.out) err=$($r.err)"
[void](Invoke-Werkmap 'project' @('-Klant', $k3, '-Naam', 'Veranda', '-Adres', 'Molenpad 3, 8900 Oefendorp'))
Test-Lijst 'project' 'NAM-01 a Project name in longer text or its town alone is a doubt; its code picks:' ([ordered]@{
    'Offerte veranda achteraan' = 'twijfel: Veranda'; 'Oefendorp' = 'twijfel: Veranda'; 'MP3-OEF' = 'gevonden: Veranda'
})

# ---- The probes of the three reviews (14 Dec to 20 Dec): no silent wrong pick. Each probe has its own work folder;
# a probe either picks the one thing it names exactly, or is a doubt.
function New-Werkmap([string]$name) {
    $script:w = Join-Path $base $name
    [void][IO.Directory]::CreateDirectory($script:w)
    [void](Invoke-Werkmap 'aanmaken')
}

# Review 3: shared, short and joined surnames; codes and addresses whose digits differ only by a mark.
New-Werkmap 'probe3'
$klanten = @('Jan Peeters', 'Marc Peeters', 'Peeters', 'Els Vos', 'Marc Vos', 'De Vos', 'Vos', 'Van Belder - Moens', 'Moens',
    'Vandenberghe', 'Van den Bossche', 'Desmet', 'De Smet', 'Smet Jan', 'Debakker', 'Janssens', 'Jansen', 'Maes', 'Mertens',
    'Claes', 'Claeys', 'Wouters', 'Goossens', 'Willems', 'Dubois', 'Lambert', 'Dupont', 'Hermans', 'Van Damme', 'Vandamme Luc',
    'De Clercq', 'Declercq Ann', 'Verhaeghe-Lefevre', 'Lefevre', 'Lefebvre', 'Van Acker', 'Ho', 'Van Ho', 'Bal', 'Lemmens')
foreach ($n in $klanten) { [void](New-Ding 'klant' @('-Naam', $n)) }
$fa = New-Ding 'firma' @('-Naam', 'Bouwbedrijf Peeters')
$fb = New-Ding 'firma' @('-Naam', 'Bouwteam Noord'); [void](Invoke-Werkmap 'alias' @('-Soort', 'firma', '-Id', $fb, '-Naam', 'Plan B'))
$fc = New-Ding 'firma' @('-Naam', 'Vandoren NV'); [void](Invoke-Werkmap 'alias' @('-Soort', 'firma', '-Id', $fc, '-Naam', 'Vandoren Bouw'))
[void](New-Ding 'firma' @('-Naam', 'Schrijnwerk Maes'))
foreach ($c in @('Offerte', 'Factuur', 'Meerwerk', 'Meerwerk Offerte', 'Creditnota', 'Plan')) { [void](New-Ding 'categorie' @('-Naam', $c)) }
$station = 'Stationsvest'; $molen = 'Molenhof'
[void](Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', "$kerk 13 Teststad", '-Adres', "$kerk 13, 8500 Teststad"))
[void](Invoke-Werkmap 'project' @('-Klant', '2', '-Naam', "$kerk 1 Teststad", '-Adres', "$kerk 1, 8500 Teststad"))
[void](Invoke-Werkmap 'project' @('-Klant', '3', '-Naam', "$molen 12"))
[void](Invoke-Werkmap 'project' @('-Klant', '4', '-Naam', "$station 24 Proefstad", '-Adres', "$station 24, 9000 Proefstad"))
[void](Invoke-Werkmap 'project' @('-Klant', '5', '-Naam', "$station 24 bus 2 Proefstad"))
[void](Invoke-Werkmap 'project' @('-Klant', '6', '-Naam', "$kerk 13 Teststad", '-Adres', "$kerk 13, 8500 Teststad"))
Test-Lijst 'project' 'Probe 3 Project:' ([ordered]@{
    "$kerk 1-3" = $noPick; "$kerk 1-3, 8500 Teststad" = $noPick; "$molen 1-2" = $noPick; "$molen 1, 2 ramen" = $noPick; "$station 2/4" = $noPick
    "$station 2-4 Proefstad" = $noPick; 'BP13-TES' = "gevonden: $kerk 13 Teststad"; 'BP13-TES-2' = "gevonden: $kerk 13 Teststad"
    "$kerk 13 Teststad" = "twijfel: $kerk 13 Teststad | $kerk 13 Teststad | $kerk 1 Teststad"; "Factuur $station 24 Proefstad" = $noPick; "$station 24, 9000 Proefstad" = $noPick
})
Test-Lijst 'klant' 'Probe 3 Klant:' ([ordered]@{
    'Marc Vos' = 'gevonden: Marc Vos'; 'Luc Vos' = $noPick; 'Mevrouw Vos' = $noPick; 'Factuur van de bakker' = $noPick; 'De Bakker' = { param($g) $g -like 'twijfel: Debakker*' }
    'Van den Berghe' = 'twijfel: Vandenberghe'; 'Vandebossche' = 'twijfel: Van den Bossche'; 'Anna Ho' = $noPick; 'Mevr Van Ho' = $noPick; 'Lefevre' = 'gevonden: Lefevre'
    'Verhaeghe' = 'twijfel: Verhaeghe-Lefevre'; 'Offerte Jan Peeters Teststad' = $noPick; 'Peeters' = 'gevonden: Peeters'; 'Luc Peeters' = $noPick
    'Claes' = 'gevonden: Claes'; 'Claeys' = 'gevonden: Claeys'; 'Klaas' = $noPick; 'Jansen' = 'gevonden: Jansen'; 'Janssen' = $noPick; 'Lemmens Bal' = $noPick
    'Factuur Wouters' = 'twijfel: Wouters'; 'Van Dam' = $noPick; 'Dupond' = 'twijfel: Dupont'
})
Test-Lijst 'firma' 'Probe 3 company:' ([ordered]@{
    'Vandoren' = 'twijfel: Vandoren NV'; 'Factuur Vandoren Bouw' = $noPick; 'Peeters' = 'twijfel: Bouwbedrijf Peeters'; 'Maes' = 'twijfel: Schrijnwerk Maes'
    'Schrijnwerk Mertens' = 'twijfel: Schrijnwerk Maes'; 'Plan B' = 'gevonden: Bouwteam Noord'
})
Test-Lijst 'categorie' 'Probe 3 Categorie:' ([ordered]@{
    'Meerwerk' = 'gevonden: Meerwerk'; 'Offerte meerwerk' = $noPick; 'Meerwerkfactuur' = $noPick; 'Plan' = 'gevonden: Plan'; 'Factuur' = 'gevonden: Factuur'
    'Factuur creditnota' = $noPick; 'Facturen' = 'twijfel: Factuur'
})

# Review 4: a house number range against a joined number ("1-3" is not 13), a short surname that two Klanten share.
New-Werkmap 'probe4'
foreach ($n in @('Jan Peeters', 'Marc Peeters', 'Els Vos', 'Vos', 'Ho', 'Anna Ho Van Dam', 'Wouters')) { [void](New-Ding 'klant' @('-Naam', $n)) }
[void](Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', "$kerk 13 Teststad", '-Adres', "$kerk 13, 8500 Teststad"))
[void](Invoke-Werkmap 'project' @('-Klant', '2', '-Naam', "$kerk 1 Teststad", '-Adres', "$kerk 1, 8500 Teststad"))
[void](Invoke-Werkmap 'project' @('-Klant', '3', '-Naam', "$molen 12"))
[void](Invoke-Werkmap 'project' @('-Klant', '4', '-Naam', 'Nieuwbouw', '-Adres', "$molen 12, 8500 Teststad"))
Test-Lijst 'project' 'Probe 4 Project:' ([ordered]@{
    "$kerk 1-3 Teststad" = { param($g) $g -like "twijfel: $kerk 13 Teststad | $kerk 1 Teststad*" }; "$kerk 1-3, 8500 Teststad" = $noPick; "$kerk 1/3, 8500 Teststad" = $noPick
    "$molen 1-2, 8500 Teststad" = $noPick; "$molen 1, 2 ramen" = $noPick; 'BP1-TES' = "gevonden: $kerk 1 Teststad"; "$kerk 1 Teststad" = "gevonden: $kerk 1 Teststad"
    "Offerte $kerk 13 Teststad" = { param($g) $g -like "twijfel: $kerk 13 Teststad | $kerk 1 Teststad*" }
})
Test-Lijst 'klant' 'Probe 4 Klant:' ([ordered]@{
    'Luc Vos' = 'twijfel: Vos | Els Vos'; 'Marc Vos' = 'twijfel: Vos | Marc Peeters | Els Vos'; 'Jan Vos' = $noPick; 'Ho' = 'gevonden: Ho'; 'Jan Peeters' = 'gevonden: Jan Peeters'
    'Factuur Jan Peeters' = 'twijfel: Jan Peeters | Marc Peeters'; 'Wouters' = 'gevonden: Wouters'; 'Jan Wouters' = 'twijfel: Wouters | Jan Peeters'
    'Factuur Anna Ho Van Dam' = 'twijfel: Anna Ho Van Dam | Ho'
})

# Review 5 (strict base, 20 Dec): crowded and sparse Klanten, Projects with ranges and look-alike codes, companies.
$noSilent = { param($g) $g -notmatch '^gevonden' }
New-Werkmap 'probe5a'
foreach ($n in @('Vos', 'De Vos', 'Els Vos', 'Van den Berghe', 'Vandenberghe Bouw', 'Ter Beke - Lefevre', 'Peeters-Janssens', 'Bouwbedrijf Desmet', 'Van Acker', 'Wout Van Hoe')) { [void](New-Ding 'klant' @('-Naam', $n)) }
Test-Lijst 'klant' 'Probe 5 crowded Klanten:' ([ordered]@{
    'Jan Vos' = $noPick; 'Vos' = 'gevonden: Vos'; 'VOS.' = 'gevonden: Vos'; 'De Vos' = 'gevonden: De Vos'; 'de  vos' = 'gevonden: De Vos'; 'Devos' = $noPick
    'Els Vos' = 'gevonden: Els Vos'; 'Els  Vos' = 'gevonden: Els Vos'; 'Vanden Berghe' = $noPick; 'Van den Berghe' = 'gevonden: Van den Berghe'; 'Vandenberghe' = $noPick
    'Ter Beke Lefevre' = $noPick; 'Ter Beke-Lefevre' = 'gevonden: Ter Beke - Lefevre'; 'Ter Beke & Lefevre' = 'gevonden: Ter Beke - Lefevre'; 'Ter-Beke-Lefevre' = $noPick
    'Lefevre - Ter Beke' = $noPick; 'Peeters Janssens' = $noPick; 'Peeters & Janssens' = 'gevonden: Peeters-Janssens'; 'Janssens' = $noPick
    'Factuur De Vos' = 'twijfel: De Vos | Vos | Els Vos'; 'Jan De Vos' = 'twijfel: De Vos | Vos | Els Vos'
    'Vos-Peeters' = $noPick; 'Desmet' = $noPick; 'De Smet' = $noPick; 'Van Hoe' = $noPick; 'Vanacker' = $noPick; 'Factuur Van Acker 12/3' = 'twijfel: Van Acker'; 'Jan Ter Beke' = $noPick
})
New-Werkmap 'probe5b'
foreach ($n in @('Smet', 'Verhaeghe', 'Ho', 'Voss')) { [void](New-Ding 'klant' @('-Naam', $n)) }
Test-Lijst 'klant' 'Probe 5 sparse Klanten:' ([ordered]@{
    'Ann De Smet' = 'twijfel: Smet'; 'Factuur Verhaeghe' = 'twijfel: Verhaeghe'; 'Verhaege' = $noPick; 'Verhaeghe-Smet' = $noPick; 'Smet Verhaeghe' = $noPick
    'Jan' = 'nieuw: '; 'Desmet' = $noPick; 'Smits' = $noSilent; 'Anna Ho' = 'twijfel: Ho'; 'Els Vos' = 'twijfel: Voss'; 'Jan Voss' = 'twijfel: Voss'
    'Ho-Verhaeghe' = $noPick; 'Verhaeghe bvba' = 'twijfel: Verhaeghe'; 'Verhaeghe nv' = 'twijfel: Verhaeghe'
})
New-Werkmap 'probe5c'
[void](New-Ding 'klant' @('-Naam', 'Klant A')); [void](New-Ding 'klant' @('-Naam', 'Klant B'))
$veld = 'Hoogveld'; $linde = 'Lindebaan'
$r = Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', "$kerk 1-3 Teststad", '-Adres', "$kerk 1-3, 8500 Teststad")
Test-That 'STA-03 a house number range keeps both numbers in the code' ($r.code -eq 0 -and $r.out -match "Projectcode 'BP1-3-TES'") "code=$($r.code) out=$($r.out) err=$($r.err)"
[void](Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', "$kerk 13 Teststad"))
[void](Invoke-Werkmap 'project' @('-Klant', '2', '-Naam', "$station 2 bus 4 Proefstad", '-Adres', "$station 2 bus 4, 9000 Proefstad"))
[void](Invoke-Werkmap 'project' @('-Klant', '2', '-Naam', "$station 24 Proefstad"))
[void](Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', "$veld 41 Oefendorp"))
[void](Invoke-Werkmap 'project' @('-Klant', '2', '-Naam', "$veld 41 Oefendorp"))
[void](Invoke-Werkmap 'project' @('-Klant', '2', '-Naam', 'Nieuwbouw', '-Adres', "$molen 12, 8500 Teststad"))
$r = Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', "$kerk 1 Teststad")
Test-That 'STA-03 house number 1 gets another code than the range 1-3' ($r.code -eq 0 -and $r.out -match "Projectcode 'BP1-TES'") "code=$($r.code) out=$($r.out) err=$($r.err)"
$r = Invoke-Werkmap 'projectcode' @('-Adres', "$station 2/4, 9000 Proefstad")
Test-That 'STA-03 a range with / is kept as 2-4' ($r.out.Trim() -ceq 'Projectcode: SV2-4-PRO') "code=$($r.code) out=$($r.out)"
Test-Lijst 'project' 'Probe 5 Projects:' ([ordered]@{
    'BP1-TES' = "gevonden: $kerk 1 Teststad"; 'BP1-3-TES' = "gevonden: $kerk 1-3 Teststad"; 'BP1-TES-2' = $noPick; 'bp1 tes' = $noPick
    'HV41-OEF' = "gevonden: $veld 41 Oefendorp"; 'HV41-OEF-2' = "gevonden: $veld 41 Oefendorp"; 'HV41-OEF-3' = $noPick; 'HV41 OEF' = $noPick; 'HV41-OEF 2' = $noPick
    "$station 2-4 Proefstad" = $noPick; "$station 2 bus 4 Proefstad" = "gevonden: $station 2 bus 4 Proefstad"; "$station 24 Proefstad" = "gevonden: $station 24 Proefstad"
    "Offerte $station 24 Proefstad" = $noPick; "$kerk 1 3 Teststad" = $noPick; "$kerk 1-3 Teststad" = "gevonden: $kerk 1-3 Teststad"; "$veld 41 Oefendorp" = $noPick
    'Nieuwbouw' = 'gevonden: Nieuwbouw'; "Nieuwbouw $linde 5 Proefstad" = $noPick; 'Factuur nieuwbouw' = 'twijfel: Nieuwbouw'; "$molen 12 Teststad" = $noPick
    'MH12-TES' = 'gevonden: Nieuwbouw'; 'Factuur BP1-TES' = { param($g) $g -like "twijfel: $kerk 1 Teststad |*" }
    'Vordering 2 HV41-OEF-2' = { param($g) $g -like "twijfel: $veld 41 Oefendorp | $veld 41 Oefendorp*" }
})
$z = Get-Zoek 'project' 'Vordering 2 HV41-OEF-2'
Test-That 'NAM-01 a Projectcode inside longer text is the first candidate' ($z.uitkomst -ceq 'twijfel' -and $z.kandidaten[0].code -ceq 'HV41-OEF-2') ($z | ConvertTo-Json -Compress -Depth 5)
$z = Get-Zoek 'project' 'Offerte 2 HV41-OEF'
Test-That 'NAM-01 the Projectcode inside the text comes before a code that only looks like it' ($z.uitkomst -ceq 'twijfel' -and $z.kandidaten[0].code -ceq 'HV41-OEF') ($z | ConvertTo-Json -Compress -Depth 5)
New-Werkmap 'probe5d'
foreach ($c in @('Factuur', 'Meerwerk', 'Offerte')) { [void](New-Ding 'categorie' @('-Naam', $c)) }
$r = Invoke-Werkmap 'categorie' @('-Naam', 'factuur')
Test-That 'Probe 5 a second Categorie with the same name is refused' ($r.code -eq 1 -and $r.out -match 'bestaat al') "code=$($r.code) out=$($r.out)"
$fv = New-Ding 'firma' @('-Naam', 'Vandoren NV'); [void](New-Ding 'firma' @('-Naam', 'Bouw Desmet'))
[void](Invoke-Werkmap 'alias' @('-Soort', 'firma', '-Id', $fv, '-Naam', 'Houthandel Vandoren'))
Test-Lijst 'categorie' 'Probe 5 Categorie:' ([ordered]@{
    'Factuur' = 'gevonden: Factuur'; 'Facturen' = $noPick; 'facturen meerwerk' = $noPick; 'Meerwerken' = $noPick; 'Factuur meerwerk' = $noPick; 'Creditnota' = 'nieuw: '
})
Test-Lijst 'firma' 'Probe 5 company:' ([ordered]@{
    'Houthandel Vandoren' = 'gevonden: Vandoren NV'; 'Vandoren' = $noPick; 'Vandoren NV' = 'gevonden: Vandoren NV'; 'Houthandel Vandoren Proefstad' = 'twijfel: Vandoren NV'
    'Vandooren NV' = $noPick; 'Peeters Vandoren NV' = 'twijfel: Vandoren NV'; 'Desmet Bouw' = $noPick; 'Bouw Desmet' = 'gevonden: Bouw Desmet'
})

# Review 6: words around a name can change who is meant (a surname word, a second address), so a name inside longer
# text is always a doubt, with that name as first candidate.
New-Werkmap 'probe6e'
foreach ($n in @('Vos', 'Berghe', 'Acker')) { [void](New-Ding 'klant' @('-Naam', $n)) }
[void](Invoke-Werkmap 'project' @('-Klant', '1', '-Naam', 'Nieuwbouw', '-Adres', "$molen 12, 8500 Teststad"))
Test-Lijst 'klant' 'Probe 6 a surname word before a name: a doubt, that name first:' ([ordered]@{
    'Jan De Vos' = 'twijfel: Vos'; 'Marc Vanden Berghe' = 'twijfel: Berghe'; 'Van Acker Wim' = 'twijfel: Acker'; 'Factuur Van Acker' = 'twijfel: Acker'
    'Mevr. ter Vos' = 'twijfel: Vos'; 'Factuur Vos' = 'twijfel: Vos'; 'Acker, Proefstad' = 'twijfel: Acker'
})
Test-Lijst 'klant' 'Own probe: any words around a name: a doubt, the names inside the text first:' ([ordered]@{
    'De Vos' = 'twijfel: Vos'; 'Vos van den Bossche' = 'twijfel: Vos'; 'Factuur Vos Van Damme' = 'twijfel: Vos'; 'Vos-De Smet' = 'twijfel: Vos'
    'Fam. Vos, Proefstad' = 'twijfel: Vos'; 'J. Vos' = 'twijfel: Vos'; 'Vos en Acker' = 'twijfel: Acker | Vos'; 'Acker en Berghe' = 'twijfel: Berghe | Acker'
})
Test-Lijst 'project' 'Own probe: a Project name with its own or another address: a doubt, that Project first:' ([ordered]@{
    "Nieuwbouw $molen 12, 9000 Proefstad" = 'twijfel: Nieuwbouw'; "Nieuwbouw $molen 14" = 'twijfel: Nieuwbouw'; 'MH12-TES Nieuwbouw' = 'twijfel: Nieuwbouw'
    "Nieuwbouw, $molen 12" = 'twijfel: Nieuwbouw'
})
Test-Lijst 'project' 'Probe 6 a Project name with any other words: a doubt, that Project first:' ([ordered]@{
    "Nieuwbouw $linde 5 Proefstad" = 'twijfel: Nieuwbouw'; "Nieuwbouw $linde 5, 9000 Proefstad" = 'twijfel: Nieuwbouw'; 'Nieuwbouw 9000' = 'twijfel: Nieuwbouw'
    "Nieuwbouw $molen 12, 8500 Teststad" = 'twijfel: Nieuwbouw'; 'Nieuwbouw Teststad' = 'twijfel: Nieuwbouw'; 'Offerte nieuwbouw keuken' = 'twijfel: Nieuwbouw'
    'Nieuwbouw Proefstad' = 'twijfel: Nieuwbouw'
})
New-Werkmap 'probe6f'
$quote = [char]39
$raar = "O${quote}Brien${quote}); DROP TABLE klanten;--"
[void](New-Ding 'klant' @('-Naam', $raar)); [void](New-Ding 'klant' @('-Naam', 'Vos'))
Test-Lijst 'klant' 'Probe 6 text that looks like SQL is only text:' ([ordered]@{ $raar = "gevonden: $raar"; "x$quote OR 1=1 --" = 'nieuw: ' })
$r = Invoke-Werkmap 'zoek' @('-Soort', "klant$quote OR 1=1", '-Naam', 'Vos')
Test-That 'Probe 6 a kind with SQL in it is refused' ($r.code -eq 1 -and $r.out -match 'kies klant') "code=$($r.code) out=$($r.out)"
$r = Invoke-Werkmap 'alias' @('-Soort', 'klant', '-Id', '1; DROP TABLE namen', '-Naam', 'x')
Test-That 'Probe 6 an Alias id with SQL in it is refused' ($r.code -eq 1 -and $r.out -match 'geen geheel getal') "code=$($r.code) out=$($r.out)"
foreach ($bad in @(@{ t = '[["Vos","Jan Vos"]]'; why = 'a nested JSON list' }, @{ t = '{"a":"Vos"}'; why = 'a JSON object' }, @{ t = '["Vos", null]'; why = 'a null item' })) {
    [IO.File]::WriteAllText($f, $bad.t)
    $r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant', '-Bestand', $f)
    Test-That "NAM-05 $($bad.why) refuses the list, nothing searched" ($r.code -eq 1 -and $r.out -match 'Niet gedaan' -and $r.out -notmatch 'gevonden') "code=$($r.code) out=$($r.out)"
}
$r = Invoke-Werkmap 'zoeklijst' @('-Soort', 'klant')
Test-That 'NAM-05 no list path is refused' ($r.code -eq 1 -and $r.out -match 'volledige pad') "code=$($r.code) out=$($r.out)"
$got = @(Find-Lijst 'klant' @('Vos', 'Jan Vos', $raar, 'Zzz'))
Test-That 'Probe 6 the list searches every line as text; both Klanten stay' (($got -join ' / ') -ceq "gevonden: Vos / twijfel: Vos / gevonden: $raar / nieuw: " -and (Format-Uitkomst (Get-Zoek 'klant' $raar)) -ceq "gevonden: $raar") ($got -join ' / ')

if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
"$fail failed"
if ($fail) { exit 1 }
exit 0
