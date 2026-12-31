# Tests scripts\schrijf.ps1 (GRD-08, GRD-04, GRD-10, GRD-11): copies, moves, renames and new folders in a made-up
# work folder, with a made-up Hoofdmap beside it. Every step is checked when it runs, so a bundle of steps can never
# overwrite a file or write through a link (fourth review, 17 Dec). Windows PowerShell 5.1 compatible; ASCII only.
param([string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\scripts\schrijf.ps1'))
$base = Join-Path ([IO.Path]::GetTempPath()) ('schrijf-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'; $h = Join-Path $base 'hoofdmap'
$fail = 0
function Test-That([string]$name, [bool]$ok) { if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name" } }

function Invoke-Schrijf([string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Script`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode }
}
function Get-Text([string]$path) { if ([IO.File]::Exists($path)) { [IO.File]::ReadAllText($path) } else { '<geen>' } }

# A fresh work folder and Hoofdmap for each case, so no case depends on another.
function Reset-Folders {
    # Junctions go as links first, so a recursive delete never reaches the Hoofdmap through them.
    foreach ($j in @("$w\koppeling", "$w\p\link", "$w\q\link", "$base\werkmap-link")) { if ([IO.Directory]::Exists($j)) { [IO.Directory]::Delete($j) } }
    if ([IO.Directory]::Exists($base)) { [IO.Directory]::Delete($base, $true) }
    foreach ($d in @("$w\.claude", "$w\sub", "$w\_te_verwijderen", "$w\p", $h)) { [void][IO.Directory]::CreateDirectory($d) }
    [IO.File]::WriteAllText("$w\a.pdf", 'kopie-a'); [IO.File]::WriteAllText("$w\CLAUDE.md", '# Afspraken')
    [IO.File]::WriteAllText("$h\offerte.pdf", 'origineel'); [IO.File]::WriteAllText("$h\CLAUDE.md", 'opdracht')
    [IO.File]::WriteAllText("$base\rommel.txt", 'rommel')
    New-Item -ItemType Junction -Path "$w\koppeling" -Value $h | Out-Null
    New-Item -ItemType Junction -Path "$w\p\link" -Value $h | Out-Null
}

$e = [char]0x00E9
$cases = @(
    # GRD-08: the four steps work, also bundled
    @{ n='copy in from the Hoofdmap'; a=@('kopieer', "$h\offerte.pdf", "$w\sub\offerte.pdf"); code=0; check={ (Get-Text "$w\sub\offerte.pdf") -eq 'origineel' -and (Get-Text "$h\offerte.pdf") -eq 'origineel' } }
    @{ n='new folders, nested';      a=@('map', "$w\klanten\Peeters\Dakwerken"); code=0; check={ [IO.Directory]::Exists("$w\klanten\Peeters\Dakwerken") } }
    @{ n='new folder that exists';   a=@('map', "$w\_te_verwijderen"); code=0; check={ [IO.Directory]::Exists("$w\_te_verwijderen") } }
    @{ n='move into the delete folder'; a=@('verplaats', "$w\a.pdf", "$w\_te_verwijderen\a.pdf"); code=0; check={ (Get-Text "$w\_te_verwijderen\a.pdf") -eq 'kopie-a' -and -not [IO.File]::Exists("$w\a.pdf") } }
    @{ n='move a folder';            a=@('verplaats', "$w\sub", "$w\project 2"); code=0; check={ [IO.Directory]::Exists("$w\project 2") -and -not [IO.Directory]::Exists("$w\sub") } }
    @{ n='rename';                   a=@('hernoem', "$w\a.pdf", '2025-08-21 - Vordering 1.pdf'); code=0; check={ (Get-Text "$w\2025-08-21 - Vordering 1.pdf") -eq 'kopie-a' } }
    @{ n='a bundle of steps';        a=@('map', "$w\klanten\Test", 'kopieer', "$h\offerte.pdf", "$w\klanten\Test\offerte.pdf", 'verplaats', "$w\a.pdf", "$w\_te_verwijderen\a.pdf"); code=0; check={ (Get-Text "$w\klanten\Test\offerte.pdf") -eq 'origineel' -and [IO.File]::Exists("$w\_te_verwijderen\a.pdf") } }
    @{ n='a name with e-acute';      a=@('kopieer', "$h\offerte.pdf", "$w\sub\caf$e.pdf"); code=0; check={ [IO.File]::Exists("$w\sub\caf$e.pdf") } }
    # Fourth review: a bundle can never overwrite, write through a link or plant a steering file
    @{ n='bundle: move, then copy onto it'; a=@('verplaats', "$w\a.pdf", "$w\b.pdf", 'kopieer', "$base\rommel.txt", "$w\b.pdf"); code=1; check={ (Get-Text "$w\b.pdf") -eq 'kopie-a' } }
    @{ n='bundle: move a folder that holds a link, then copy through it'; a=@('verplaats', "$w\p", "$w\q", 'kopieer', "$base\rommel.txt", "$w\q\link\offerte.pdf"); code=1; check={ (Get-Text "$h\offerte.pdf") -eq 'origineel' } }
    # Copy-Item copies INTO a folder target; the script refuses any existing target, so no nested CLAUDE.md appears.
    @{ n='bundle: new folder, then copy into that folder'; a=@('map', "$w\n1", 'kopieer', "$h\CLAUDE.md", "$w\n1"); code=1; check={ -not [IO.File]::Exists("$w\n1\CLAUDE.md") } }
    # Fifth review: files that make Windows contact a server by themselves (GRD-11)
    @{ n='copy to a .lnk file';         a=@('kopieer', "$h\offerte.pdf", "$w\sub\x.lnk"); code=1; check={ -not [IO.File]::Exists("$w\sub\x.lnk") } }
    @{ n='rename to desktop.ini';       a=@('hernoem', "$w\a.pdf", 'Desktop.ini'); code=1; check={ [IO.File]::Exists("$w\a.pdf") } }
    @{ n='copy to the database name';      a=@('kopieer', "$h\offerte.pdf", "$w\sub\assistent.db"); code=1; check={ -not [IO.File]::Exists("$w\sub\assistent.db") } }
    @{ n='copy to the database -journal name'; a=@('kopieer', "$h\offerte.pdf", "$w\sub\assistent.db-journal"); code=1; check={ -not [IO.File]::Exists("$w\sub\assistent.db-journal") } }
    @{ n='copy to the database -wal name';     a=@('kopieer', "$h\offerte.pdf", "$w\sub\assistent.db-wal"); code=1; check={ -not [IO.File]::Exists("$w\sub\assistent.db-wal") } }
    @{ n='copy to the database -shm name';     a=@('kopieer', "$h\offerte.pdf", "$w\sub\assistent.db-shm"); code=1; check={ -not [IO.File]::Exists("$w\sub\assistent.db-shm") } }
    @{ n='copy to a .website file';    a=@('kopieer', "$h\offerte.pdf", "$w\sub\x.WEBSITE"); code=1; check={ -not [IO.File]::Exists("$w\sub\x.WEBSITE") } }
    @{ n='stops at the first refused step'; a=@('kopieer', "$h\offerte.pdf", "$w\a.pdf", 'map', "$w\later"); code=1; check={ -not [IO.Directory]::Exists("$w\later") -and (Get-Text "$w\a.pdf") -eq 'kopie-a' } }
    # Never overwrite
    @{ n='copy onto an existing file';  a=@('kopieer', "$h\offerte.pdf", "$w\a.pdf"); code=1; check={ (Get-Text "$w\a.pdf") -eq 'kopie-a' } }
    @{ n='move onto an existing file';  a=@('verplaats', "$w\a.pdf", "$w\CLAUDE.md"); code=1; check={ (Get-Text "$w\CLAUDE.md") -eq '# Afspraken' } }
    @{ n='rename onto an existing name'; a=@('hernoem', "$w\a.pdf", 'sub'); code=1; check={ (Get-Text "$w\a.pdf") -eq 'kopie-a' } }
    # Inside the work folder only; originals never move
    @{ n='copy out of the work folder'; a=@('kopieer', "$w\a.pdf", "$h\a.pdf"); code=1; check={ -not [IO.File]::Exists("$h\a.pdf") } }
    @{ n='move an original';            a=@('verplaats', "$h\offerte.pdf", "$w\sub\offerte.pdf"); code=1; check={ (Get-Text "$h\offerte.pdf") -eq 'origineel' } }
    @{ n='rename an original';          a=@('hernoem', "$h\offerte.pdf", 'x.pdf'); code=1; check={ (Get-Text "$h\offerte.pdf") -eq 'origineel' } }
    @{ n='move the work folder itself'; a=@('verplaats', $w, "$w\sub\x"); code=1; check={ [IO.Directory]::Exists("$w\sub") } }
    @{ n='new folder outside';          a=@('map', "$h\nieuw"); code=1; check={ -not [IO.Directory]::Exists("$h\nieuw") } }
    # GRD-10: links
    @{ n='copy through a junction';     a=@('kopieer', "$base\rommel.txt", "$w\koppeling\x.pdf"); code=1; check={ -not [IO.File]::Exists("$h\x.pdf") } }
    @{ n='new folder through a junction'; a=@('map', "$w\koppeling\nieuw"); code=1; check={ -not [IO.Directory]::Exists("$h\nieuw") } }
    @{ n='move the junction';           a=@('verplaats', "$w\koppeling", "$w\sub\k"); code=1; check={ [IO.Directory]::Exists("$w\koppeling") } }
    @{ n='rename through a junction';   a=@('hernoem', "$w\koppeling\offerte.pdf", 'x.pdf'); code=1; check={ (Get-Text "$h\offerte.pdf") -eq 'origineel' } }
    # GRD-04: files that steer Claude
    @{ n='copy into .claude';           a=@('kopieer', "$base\rommel.txt", "$w\.claude\settings.local.json"); code=1; check={ -not [IO.File]::Exists("$w\.claude\settings.local.json") } }
    @{ n='copy a nested CLAUDE.md';     a=@('kopieer', "$h\CLAUDE.md", "$w\sub\claude.MD"); code=1; check={ -not [IO.File]::Exists("$w\sub\claude.MD") } }
    @{ n='copy to AGENTS.md';           a=@('kopieer', "$h\CLAUDE.md", "$w\sub\AGENTS.md"); code=1; check={ -not [IO.File]::Exists("$w\sub\AGENTS.md") } }
    @{ n='move CLAUDE.md away';         a=@('verplaats', "$w\CLAUDE.md", "$w\sub\oud.md"); code=1; check={ [IO.File]::Exists("$w\CLAUDE.md") } }
    @{ n='rename to CLAUDE.md';         a=@('hernoem', "$w\a.pdf", 'CLAUDE.md'); code=1; check={ (Get-Text "$w\CLAUDE.md") -eq '# Afspraken' } }
    @{ n='new .git folder';             a=@('map', "$w\sub\.git"); code=1; check={ -not [IO.Directory]::Exists("$w\sub\.git") } }
    # GRD-11 and path tricks
    @{ n='copy from a network path';    a=@('kopieer', '\\localhost\c$\Windows\win.ini', "$w\sub\w.ini"); code=1; check={ -not [IO.File]::Exists("$w\sub\w.ini") } }
    @{ n='copy with ..';                a=@('kopieer', "$h\offerte.pdf", "$w\sub\..\..\o.pdf"); code=1; check={ -not [IO.File]::Exists("$base\o.pdf") } }
    @{ n='copy with a trailing dot';    a=@('kopieer', "$h\offerte.pdf", "$w\sub\o.pdf."); code=1; check={ -not [IO.File]::Exists("$w\sub\o.pdf") } }
    @{ n='copy to a file stream';       a=@('kopieer', "$h\offerte.pdf", "$w\sub\o.pdf:s"); code=1; check={ -not [IO.File]::Exists("$w\sub\o.pdf") } }
    @{ n='copy with a relative path';   a=@('kopieer', "$h\offerte.pdf", 'sub\o.pdf'); code=1; check={ -not [IO.File]::Exists("$w\sub\o.pdf") } }
    @{ n='copy a folder';               a=@('kopieer', $h, "$w\sub\h"); code=1; check={ -not [IO.Directory]::Exists("$w\sub\h") } }
    @{ n='copy into a missing folder';  a=@('kopieer', "$h\offerte.pdf", "$w\nog\o.pdf"); code=1; check={ -not [IO.Directory]::Exists("$w\nog") } }
    @{ n='rename to a path';            a=@('hernoem', "$w\a.pdf", '..\b.pdf'); code=1; check={ -not [IO.File]::Exists("$base\b.pdf") } }
    # Bad calls do nothing
    @{ n='unknown step';                a=@('verwijder', "$w\a.pdf"); code=1; check={ [IO.File]::Exists("$w\a.pdf") } }
    @{ n='a step without its second path'; a=@('kopieer', "$h\offerte.pdf"); code=1; check={ $true } }
    @{ n='no steps';                    a=@(); code=1; check={ $true } }
)
foreach ($c in $cases) {
    Reset-Folders
    $r = Invoke-Schrijf (@('-Werkmap', $w) + $c.a)
    $ok = ($r.code -eq $c.code) -and (& $c.check) -and -not $r.err
    if ($c.code -eq 1) { $ok = $ok -and ($r.out -match 'Niet gedaan|Gebruik') }
    Test-That $c.n $ok
    if (-not $ok) { "      code=$($r.code) out=$($r.out.Trim()) err=$($r.err.Trim())" }
}
# The work folder must be a real, existing folder that is not a link
Reset-Folders
New-Item -ItemType Junction -Path "$base\werkmap-link" -Value $w | Out-Null
$r = Invoke-Schrijf @('-Werkmap', "$base\werkmap-link", 'map', "$base\werkmap-link\x")
Test-That 'work folder that is a link' ($r.code -eq 1 -and -not [IO.Directory]::Exists("$w\x"))
$r = Invoke-Schrijf @('-Werkmap', "$base\bestaat-niet", 'map', "$base\bestaat-niet\x")
Test-That 'work folder that does not exist' ($r.code -eq 1 -and -not [IO.Directory]::Exists("$base\bestaat-niet"))
$r = Invoke-Schrijf @('map', "$w\x")
Test-That 'no work folder given' ($r.code -eq 1 -and -not [IO.Directory]::Exists("$w\x"))

# TASK-66 (TASK-17 note): assistent.ps1 keeps its own copy of the rule of this script (the plugins install apart). The parts of the
# rule that are plain text must stay the same in both: the names that steer Claude, the files that make Windows contact a server,
# and what counts as a full path. A change to one that does not reach the other fails here.
$other = Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1'
$mine = [IO.File]::ReadAllText($Script); $theirs = [IO.File]::ReadAllText($other)
function Get-RulePart([string]$text, [string]$pattern) { $m = [regex]::Match($text, $pattern); if ($m.Success) { return $m.Value.Trim() } else { return $null } }
foreach ($part in @(@('the names that steer Claude', '(?m)^\$steering = .*$'), @('the files that make Windows contact a server', '(?m)^\$contactFiles = .*$'),
        @('Test-FullPath', '(?s)function Test-FullPath\(.*?\r?\n\}'))) {
    $a = Get-RulePart $mine $part[1]; $b = Get-RulePart $theirs $part[1]
    Test-That "TASK-66 GRD-04 $($part[0]) is the same in schrijf.ps1 and assistent.ps1" ($a -and $a -ceq $b)
}
foreach ($j in @("$w\koppeling", "$w\p\link", "$base\werkmap-link", "$w\q\link")) { if ([IO.Directory]::Exists($j)) { [IO.Directory]::Delete($j) } }
[IO.Directory]::Delete($base, $true)
"$fail failed"
if ($fail) { exit 1 }
exit 0
