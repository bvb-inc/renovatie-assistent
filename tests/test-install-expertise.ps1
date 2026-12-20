# Tests install.ps1 and undo.ps1 with the second module, expertise (INS-02, INS-05 to INS-07, INS-09 to INS-11,
# UND-01 to UND-03, LRN-02), on a temp profile with a local catalogue. Claude Code runs with its own config folder
# (CLAUDE_CONFIG_DIR), so the real user setup is never touched; the test proves that with fingerprints before and after.
# Nothing is downloaded: sqlite3.exe comes from the official zip in the test data folder (ASSISTENT_SQLITE3_ZIP).
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$root = Join-Path $env:TEMP ('ra-s3x-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$config = Join-Path $root 'config'; $desk = Join-Path $root 'desk'
New-Item -ItemType Directory -Force -Path $config, $desk | Out-Null
$real = @('settings.json', 'CLAUDE.md', 'plugins\installed_plugins.json') | ForEach-Object { Join-Path $env:USERPROFILE ".claude\$_" }
function Get-Prints { $real | ForEach-Object { if (Test-Path $_) { (Get-FileHash -LiteralPath $_).Hash } else { 'none' } } }
$before = Get-Prints
$env:CLAUDE_CONFIG_DIR = $config
$zip = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\dl-sqlite\sqlite-tools-win-x64-3550000.zip'
$env:ASSISTENT_SQLITE3_ZIP = $zip
function Invoke-Script([string]$path, [string[]]$arguments) {
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File $path @arguments 2>&1 | Out-String
    return @{ code = $LASTEXITCODE; out = $out }
}
$fail = 0
# Two lists of fingerprints are the same, place by place.
function Test-Same($a, $b) { return $null -eq (Compare-Object @($a) @($b) -SyncWindow 0) }
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
$install = Join-Path $repo 'install.ps1'
function Get-InstallArgs([string]$werkmap, [string]$modules) {
    return @('-Werkmap', $werkmap, '-Catalogus', $repo, '-Bureaublad', $desk, '-IcoonNaam', 'Proef', '-Modules', $modules)
}
$pin = [IO.File]::ReadAllText((Join-Path $repo 'plugins\assistent-expertise\sqlite3.json')) | ConvertFrom-Json
# The scripts must find sqlite3.exe themselves, as on the user's PC.
Remove-Item Env:ASSISTENT_SQLITE3 -ErrorAction SilentlyContinue
# A file of an installed module, from Claude Code's list of installed plugins.
function Get-Installed([string]$name, [string]$file) {
    $list = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json
    $path = @($list.plugins."$name@renovatie-assistent")[0].installPath
    if (-not $file) { return $path }
    return Join-Path $path $file
}
# Nothing changed: no work folder, no plugin list, no icon.
function Test-Untouched([string]$werkmap) {
    return (-not (Test-Path -LiteralPath $werkmap)) -and (-not (Test-Path (Join-Path $config 'plugins'))) -and
        (@(Get-ChildItem -LiteralPath $desk -Force).Count -eq 0)
}
try {
    if (-not [IO.File]::Exists($zip)) { throw "the official sqlite zip is missing: $zip" }

    # INS-02: only utilities, or utilities + expertise; expertise alone is refused before any change.
    $w = Join-Path $root 'home\Alleen'
    $r = Invoke-Script $install (Get-InstallArgs $w 'expertise')
    Test-That 'INS-02: expertise alone is refused with one line, before any change' ($r.code -eq 1 -and
        @($r.out.Trim() -split "`n").Count -eq 1 -and $r.out -match 'utilities' -and (Test-Untouched $w)) $r.out

    # INS-09: below 1 GB free, or no internet, stops before any change with one plain line. The free space comes from
    # ASSISTENT_VRIJ (bytes) and the internet probe from ASSISTENT_INTERNETPROEF; port 9 on this PC (localhost) answers nobody.
    $env:ASSISTENT_VRIJ = [string](900MB)
    $r = Invoke-Script $install (Get-InstallArgs $w 'utilities+expertise')
    Remove-Item Env:ASSISTENT_VRIJ
    Test-That 'INS-09: below 1 GB stops before any change, one line' ($r.code -eq 1 -and $r.out -match 'Te weinig ruimte' -and
        @($r.out.Trim() -split "`n").Count -eq 1 -and (Test-Untouched $w)) $r.out
    $env:ASSISTENT_INTERNETPROEF = 'http://localhost:9/'
    try {
        $r = Invoke-Script $install @('-Werkmap', $w, '-Catalogus', 'voorbeeld/catalogus', '-Bureaublad', $desk, '-Modules', 'utilities')
        Test-That 'INS-09: no internet for the catalogue stops before any change, one line' ($r.code -eq 1 -and $r.out -match 'Geen internet' -and
            @($r.out.Trim() -split "`n").Count -eq 1 -and (Test-Untouched $w)) $r.out
        # Expertise downloads sqlite3.exe, so it needs internet also with a local catalogue.
        Remove-Item Env:ASSISTENT_SQLITE3_ZIP
        $r = Invoke-Script $install (Get-InstallArgs $w 'utilities+expertise')
        Test-That 'INS-09: no internet for sqlite3.exe stops before any change, one line' ($r.code -eq 1 -and $r.out -match 'Geen internet' -and
            @($r.out.Trim() -split "`n").Count -eq 1 -and (Test-Untouched $w)) $r.out
    } finally { Remove-Item Env:ASSISTENT_INTERNETPROEF; $env:ASSISTENT_SQLITE3_ZIP = $zip }

    # INS-06: expertise adds the official sqlite3.exe, checked by its pinned fingerprint, and an empty database.
    $w = Join-Path $root 'home\Werkmap'
    $r = Invoke-Script $install (Get-InstallArgs $w 'utilities+expertise')
    Test-That 'INS-06: install with expertise ends with Klaar' ($r.code -eq 0 -and $r.out -match 'Klaar') $r.out
    # INS-10: the self-test runs at the end and says nothing when all checks pass.
    Test-That 'INS-10: the self-test is silent on pass' (-not ($r.out -match 'Controle|mislukt')) $r.out
    # INS-07: expertise shows the Outlook connect steps (Claude then runs one search: install page request).
    Test-That 'INS-07: expertise shows the Outlook connect steps' ($r.out -match '(?m)^Outlook koppelen: .*Microsoft 365') $r.out
    $s = [IO.File]::ReadAllText((Join-Path $w '.claude\settings.json')) | ConvertFrom-Json
    Test-That 'INS-02: both modules on for the work folder' ($s.enabledPlugins.'assistent-basis@renovatie-assistent' -eq $true -and
        $s.enabledPlugins.'assistent-expertise@renovatie-assistent' -eq $true)
    $exe = Join-Path $w '.claude\sqlite3.exe'
    Test-That 'INS-06: sqlite3.exe in the work folder, with the pinned fingerprint' ((Test-Path -LiteralPath $exe) -and
        (Get-FileHash -LiteralPath $exe).Hash -eq $pin.exe_sha256)
    $db = Join-Path $w 'assistent.db'
    $count = if (Test-Path -LiteralPath $db) { (& $exe -batch $db 'SELECT count(*) FROM klanten; SELECT count(*) FROM projecten;') -join ',' } else { 'none' }
    Test-That 'INS-06: an empty, hidden database' ($count -eq '0,0' -and ((Get-Item -LiteralPath $db -Force).Attributes -band [IO.FileAttributes]::Hidden)) $count
    $assistent = Get-Installed 'assistent-expertise' 'scripts\assistent.ps1'
    $r = Invoke-Script $assistent @('klant', '-Naam', 'Voorbeeld Klant', '-Werkmap', $w)
    Test-That 'INS-06: the installed expertise script finds sqlite3.exe and the database' ($r.code -eq 0 -and $r.out -match 'Klant 1 gemaakt') $r.out

    # INS-06: a download with another fingerprint is refused: one line, and it leaves nothing (no exe, no database, no
    # download in the temp folder, the expertise module taken away again); utilities stays on.
    $fakeDir = Join-Path $root 'vals'; $tmp = Join-Path $root 'tmp'
    New-Item -ItemType Directory -Force -Path $fakeDir, $tmp | Out-Null
    [IO.File]::WriteAllText((Join-Path $fakeDir 'sqlite3.exe'), 'geen echte sqlite3')
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $fakeZip = Join-Path $root 'vals.zip'
    [IO.Compression.ZipFile]::CreateFromDirectory($fakeDir, $fakeZip)
    $wv = Join-Path $root 'home\Vals'
    $savedTemp = $env:TEMP; $savedTmp = $env:TMP
    $env:ASSISTENT_SQLITE3_ZIP = $fakeZip; $env:TEMP = $tmp; $env:TMP = $tmp
    try { $r = Invoke-Script $install (Get-InstallArgs $wv 'utilities+expertise') }
    finally { $env:ASSISTENT_SQLITE3_ZIP = $zip; $env:TEMP = $savedTemp; $env:TMP = $savedTmp }
    $sv = [IO.File]::ReadAllText((Join-Path $wv '.claude\settings.json')) | ConvertFrom-Json
    $listed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json
    $xFolders = @(@($listed.plugins.'assistent-expertise@renovatie-assistent') | ForEach-Object { $_.projectPath })
    Test-That 'INS-06: a wrong fingerprint stops with one line' ($r.code -eq 1 -and $r.out -match 'vingerafdruk' -and
        @($r.out.Trim() -split "`n").Count -eq 1) $r.out
    Test-That 'INS-06: a wrong fingerprint leaves nothing' (-not (Test-Path -LiteralPath (Join-Path $wv '.claude\sqlite3.exe')) -and
        -not (Test-Path -LiteralPath (Join-Path $wv 'assistent.db')) -and @(Get-ChildItem -LiteralPath $tmp -Force).Count -eq 0 -and
        -not ($sv.enabledPlugins.PSObject.Properties.Name -contains 'assistent-expertise@renovatie-assistent') -and $xFolders -notcontains $wv) ($xFolders -join ';')
    Test-That 'INS-06: after a wrong fingerprint utilities stays on' ($sv.enabledPlugins.'assistent-basis@renovatie-assistent' -eq $true)
    # A download that fails stops with one line too, and leaves no expertise behind.
    $wg = Join-Path $root 'home\GeenDownload'
    $env:ASSISTENT_SQLITE3_ZIP = Join-Path $root 'bestaat-niet.zip'
    try { $r = Invoke-Script $install (Get-InstallArgs $wg 'utilities+expertise') } finally { $env:ASSISTENT_SQLITE3_ZIP = $zip }
    $sg = [IO.File]::ReadAllText((Join-Path $wg '.claude\settings.json')) | ConvertFrom-Json
    Test-That 'INS-06: a failed download stops with one line and leaves no expertise' ($r.code -eq 1 -and $r.out -match 'niet downloaden' -and
        @($r.out.Trim() -split "`n").Count -eq 1 -and -not ($sg.enabledPlugins.PSObject.Properties.Name -contains 'assistent-expertise@renovatie-assistent') -and
        -not (Test-Path -LiteralPath (Join-Path $wg 'assistent.db'))) $r.out

    # INS-05, LRN-02: a second run repairs what is missing and lists what it did. A module that is there stays, also
    # when the run names only utilities. CLAUDE.md, the database and the copies stay byte for byte.
    $copy = Join-Path $w 'klanten\Klant A\Project B\offerte.pdf'; $excel = Join-Path $w 'klanten\Klant A\Project B\overzicht.xlsx'
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $copy) | Out-Null
    [IO.File]::WriteAllText($copy, 'kopie'); [IO.File]::WriteAllText($excel, 'excel')
    Add-Content -LiteralPath (Join-Path $w 'CLAUDE.md') -Value '- 20-12-2026: test-afspraak' -Encoding UTF8
    $data = @('CLAUDE.md', 'assistent.db', 'klanten\Klant A\Project B\offerte.pdf', 'klanten\Klant A\Project B\overzicht.xlsx')
    function Get-DataPrints([string]$folder) { return @($data | ForEach-Object { $p = Join-Path $folder $_; if (Test-Path -LiteralPath $p) { (Get-FileHash -LiteralPath $p).Hash } else { 'none' } }) }
    $dataBefore = Get-DataPrints $w
    Remove-Item -LiteralPath $exe
    [IO.File]::WriteAllText((Join-Path $w '.claude\reservebewaking.ps1'), '# changed')
    $r = Invoke-Script $install (Get-InstallArgs $w 'utilities')
    Test-That 'INS-05: second run lists what it repaired' ($r.code -eq 0 -and $r.out -match 'Hersteld:.*sqlite3\.exe' -and $r.out -match 'Hersteld:.*reservebewaking' -and
        $r.out -match 'Klaar') $r.out
    Test-That 'INS-05: second run puts sqlite3.exe back' ((Test-Path -LiteralPath $exe) -and (Get-FileHash -LiteralPath $exe).Hash -eq $pin.exe_sha256)
    $s = [IO.File]::ReadAllText((Join-Path $w '.claude\settings.json')) | ConvertFrom-Json
    Test-That 'INS-05: a run with utilities keeps expertise' ($s.enabledPlugins.'assistent-expertise@renovatie-assistent' -eq $true)
    Test-That 'INS-05, LRN-02: second run keeps CLAUDE.md, the database, the copies and the Excel file' ((Test-Same $dataBefore (Get-DataPrints $w)))
    $r = Invoke-Script $install (Get-InstallArgs $w 'utilities+expertise')
    Test-That 'INS-05: a run with nothing to repair says so' ($r.code -eq 0 -and $r.out -match 'Niets hersteld') $r.out
    Test-That 'INS-07: a repair run does not show the Outlook steps again' (-not ($r.out -match 'Outlook')) $r.out
    # INS-10: a failing check gives one line to send on, and no Klaar: the install is not complete. Here the expertise
    # script is pointed at a sqlite3.exe that is not the pinned one, so the database check fails.
    $bad = Join-Path $root 'vals\sqlite3.exe'
    $env:ASSISTENT_SQLITE3 = $bad
    try { $r = Invoke-Script $install (Get-InstallArgs $w 'utilities+expertise') } finally { Remove-Item Env:ASSISTENT_SQLITE3 }
    $lines = @($r.out.Trim() -split "`r?`n" | Where-Object { $_ -match 'Controle' })
    Test-That 'INS-10: a failing self-test shows one line, and no Klaar' ($r.code -eq 1 -and $lines.Count -eq 1 -and
        $lines[0] -match '^Controle database mislukt\. Stuur deze regel' -and -not ($r.out -match 'Klaar')) $r.out

    # INS-11: expertise added later to a utilities install keeps all data.
    $wl = Join-Path $root 'home\Later'
    $r = Invoke-Script $install (Get-InstallArgs $wl 'utilities')
    Test-That 'INS-11, INS-07: utilities alone installs without expertise and without the Outlook steps' ($r.code -eq 0 -and
        -not ($r.out -match 'Outlook') -and -not (Test-Path -LiteralPath (Join-Path $wl 'assistent.db')) -and
        -not (Test-Path -LiteralPath (Join-Path $wl '.claude\sqlite3.exe'))) $r.out
    $lcopy = Join-Path $wl 'klanten\Klant A\Project B\offerte.pdf'
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $lcopy) | Out-Null
    [IO.File]::WriteAllText($lcopy, 'kopie'); [IO.File]::WriteAllText((Join-Path $wl 'klanten\Klant A\Project B\overzicht.xlsx'), 'excel')
    Add-Content -LiteralPath (Join-Path $wl 'CLAUDE.md') -Value '- 20-12-2026: test-afspraak' -Encoding UTF8
    $laterBefore = Get-DataPrints $wl
    $r = Invoke-Script $install (Get-InstallArgs $wl 'utilities+expertise')
    $laterAfter = Get-DataPrints $wl
    Test-That 'INS-11: expertise added later: database made, listed' ($r.code -eq 0 -and $laterAfter[1] -ne 'none' -and $r.out -match 'Hersteld:.*expertise') $r.out
    Test-That 'INS-11, LRN-02: expertise added later keeps CLAUDE.md, copies and Excel files' ($laterBefore[0] -eq $laterAfter[0] -and
        $laterBefore[2] -eq $laterAfter[2] -and $laterBefore[3] -eq $laterAfter[3])

    # LRN-02: a new catalogue version installs and keeps CLAUDE.md, the database and the copies; the new version of the
    # expertise script still finds sqlite3.exe (each version gets a folder of its own). In its own config folder, with a
    # copy of the catalogue whose versions go up.
    $cat = Join-Path $root 'catalogus'
    New-Item -ItemType Directory -Force -Path $cat | Out-Null
    Copy-Item -LiteralPath (Join-Path $repo '.claude-plugin'), (Join-Path $repo 'plugins') -Destination $cat -Recurse
    $env:CLAUDE_CONFIG_DIR = Join-Path $root 'config-update'
    $saveConfig = $config; $config = $env:CLAUDE_CONFIG_DIR
    try {
        $wu = Join-Path $root 'home\Update'
        $r = Invoke-Script $install @('-Werkmap', $wu, '-Catalogus', $cat, '-Bureaublad', $desk, '-IcoonNaam', 'Update', '-Modules', 'utilities+expertise')
        $oldPath = Get-Installed 'assistent-expertise' ''
        $r2 = Invoke-Script (Get-Installed 'assistent-expertise' 'scripts\assistent.ps1') @('klant', '-Naam', 'Voorbeeld Klant', '-Werkmap', $wu)
        New-Item -ItemType Directory -Force -Path (Join-Path $wu 'klanten\Klant A\Project B') | Out-Null
        [IO.File]::WriteAllText((Join-Path $wu $data[2]), 'kopie'); [IO.File]::WriteAllText((Join-Path $wu $data[3]), 'excel')
        $updateBefore = Get-DataPrints $wu
        foreach ($name in @('assistent-basis', 'assistent-expertise')) {
            $manifest = Join-Path $cat "plugins\$name\.claude-plugin\plugin.json"
            $m = [IO.File]::ReadAllText($manifest) | ConvertFrom-Json
            $m.version = '9.9.9'
            [IO.File]::WriteAllText($manifest, ($m | ConvertTo-Json -Depth 5))
        }
        Push-Location -LiteralPath $wu
        try {
            & claude plugin marketplace update renovatie-assistent 2>&1 | Out-Null
            & claude plugin update 'assistent-basis@renovatie-assistent' --scope project 2>&1 | Out-Null
            & claude plugin update 'assistent-expertise@renovatie-assistent' --scope project 2>&1 | Out-Null
        } finally { Pop-Location }
        $newPath = Get-Installed 'assistent-expertise' ''
        Test-That 'LRN-02: the new catalogue version is installed' ($r.code -eq 0 -and $r2.code -eq 0 -and $newPath -ne $oldPath -and $newPath -match '9\.9\.9') "$oldPath -> $newPath"
        Test-That 'LRN-02: the update keeps CLAUDE.md, the database, the copies and the Excel file' ((Test-Same $updateBefore (Get-DataPrints $wu)) -and
            $updateBefore[1] -ne 'none')
        $r = Invoke-Script (Get-Installed 'assistent-expertise' 'scripts\assistent.ps1') @('klant', '-Naam', 'Tweede Klant', '-Werkmap', $wu)
        Test-That 'LRN-02: after the update the expertise script still finds sqlite3.exe and the database' ($r.code -eq 0 -and $r.out -match 'Klant 2 gemaakt') $r.out
    } finally { $env:CLAUDE_CONFIG_DIR = $saveConfig; $config = $saveConfig }

    # UND-01, UND-02: undo without "ja" only offers the choices and lists what goes and what stays; it changes nothing.
    $undo = Join-Path $repo 'plugins\assistent-basis\scripts\undo.ps1'
    function Get-StatePrints([string]$folder) {
        $files = @('.claude\settings.json', '.claude\settings.local.json', '.claude\sqlite3.exe', '.claude\reservebewaking.ps1') + $data
        $list = Join-Path $config 'plugins\installed_plugins.json'
        return @(@($files | ForEach-Object { Join-Path $folder $_ }) + $list | ForEach-Object { if (Test-Path -LiteralPath $_) { (Get-FileHash -LiteralPath $_).Hash } else { 'none' } })
    }
    $state = Get-StatePrints $w
    $r = Invoke-Script $undo @('-Werkmap', $w, '-Bureaublad', $desk)
    Test-That 'UND-01: with expertise, undo offers expertise or alles' ($r.code -eq 0 -and $r.out -match 'expertise of alles') $r.out
    Test-That 'UND-02: undo lists what goes and what stays for each choice' ($r.out -match '(?m)^Bij expertise gaat weg:.*sqlite3\.exe' -and
        $r.out -match '(?m)^Bij expertise blijft:.*CLAUDE\.md.*database.*kopie.*Excel' -and $r.out -match '(?m)^Bij alles gaat weg:.*toelatingsregels' -and
        $r.out -match '(?m)^Bij alles blijft:.*CLAUDE\.md.*database.*kopie.*Excel')
    Test-That 'UND-02: without ja undo changes nothing' ((Test-Same $state (Get-StatePrints $w)))
    $wb = Join-Path $root 'home\Basis'
    $null = Invoke-Script $install (Get-InstallArgs $wb 'utilities')
    $r = Invoke-Script $undo @('-Werkmap', $wb, '-Bureaublad', $desk)
    Test-That 'UND-01: with utilities only, undo offers only alles' ($r.code -eq 0 -and $r.out -match 'Bij alles gaat weg' -and -not ($r.out -match 'expertise')) $r.out
    $state = Get-StatePrints $wb
    $r = Invoke-Script $undo @('-Werkmap', $wb, '-Bureaublad', $desk, '-Wat', 'expertise', '-Ja')
    Test-That 'UND-01: expertise cannot go where it is not installed, nothing changed' ($r.code -eq 1 -and @($r.out.Trim() -split "`n").Count -eq 1 -and
        (Test-Same $state (Get-StatePrints $wb))) $r.out
    $r = Invoke-Script $undo @('-Werkmap', $wb, '-Bureaublad', $desk, '-Ja')
    Test-That 'UND-01: ja without a choice changes nothing' ($r.code -eq 1 -and $r.out -match 'Kies wat weg mag' -and (Test-Same $state (Get-StatePrints $wb))) $r.out

    # UND-03: undo of expertise after ja: the module and sqlite3.exe go; utilities, its allow rules and its guard stay;
    # CLAUDE.md, the database, the copies and the Excel files stay byte for byte.
    $dataBefore = Get-DataPrints $w
    $r = Invoke-Script $undo @('-Werkmap', $w, '-Bureaublad', $desk, '-Wat', 'expertise', '-Ja')
    $s = [IO.File]::ReadAllText((Join-Path $w '.claude\settings.json')) | ConvertFrom-Json
    $l = [IO.File]::ReadAllText((Join-Path $w '.claude\settings.local.json')) | ConvertFrom-Json
    $listed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json
    Test-That 'UND-03: undo of expertise ends with the two lists' ($r.code -eq 0 -and $r.out -match 'Verwijderd:' -and $r.out -match 'Bewaard:') $r.out
    Test-That 'UND-03: undo of expertise removes the module and sqlite3.exe' (-not ($s.enabledPlugins.PSObject.Properties.Name -contains 'assistent-expertise@renovatie-assistent') -and
        @(@($listed.plugins.'assistent-expertise@renovatie-assistent') | Where-Object { $_ -and $_.projectPath -eq $w }).Count -eq 0 -and
        -not (Test-Path -LiteralPath (Join-Path $w '.claude\sqlite3.exe')))
    Test-That 'UND-03: undo of expertise keeps utilities, its allow rules and its guard' ($s.enabledPlugins.'assistent-basis@renovatie-assistent' -eq $true -and
        (@($l.permissions.allow) -join ',') -eq 'PowerShell,Edit(./**)' -and (Test-Path -LiteralPath (Join-Path $w '.claude\reservebewaking.ps1')))
    Test-That 'UND-03, LRN-02: undo of expertise keeps CLAUDE.md, the database, the copies and the Excel file' ((Test-Same $dataBefore (Get-DataPrints $w)))

    # UND-03: undo of everything after ja, with expertise: allow rules, both modules, sqlite3.exe and our settings go;
    # the data stays byte for byte.
    $dataBefore = Get-DataPrints $wl
    $r = Invoke-Script $undo @('-Werkmap', $wl, '-Bureaublad', $desk, '-Wat', 'alles', '-Ja')
    $listed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json
    $left = @($listed.plugins.PSObject.Properties | ForEach-Object { @($_.Value) } | Where-Object { $_ -and $_.projectPath -eq $wl })
    Test-That 'UND-03: undo of everything removes both modules, sqlite3.exe and our settings' ($r.code -eq 0 -and $left.Count -eq 0 -and
        -not (Test-Path -LiteralPath (Join-Path $wl '.claude\sqlite3.exe')) -and -not (Test-Path -LiteralPath (Join-Path $wl '.claude'))) $r.out
    Test-That 'UND-03, LRN-02: undo of everything keeps CLAUDE.md, the database, the copies and the Excel file' ((Test-Same $dataBefore (Get-DataPrints $wl)))
    # UND-03: the allow rules go first, also when removing the expertise module fails later on.
    $half = Join-Path $root 'home\Halfweg'
    New-Item -ItemType Directory -Force -Path (Join-Path $half '.claude') | Out-Null
    [IO.File]::WriteAllText((Join-Path $half '.claude\settings.json'), '{"enabledPlugins":{"assistent-basis@renovatie-assistent":true,"assistent-expertise@renovatie-assistent":true}}')
    [IO.File]::WriteAllText((Join-Path $half '.claude\settings.local.json'), '{"permissions":{"allow":["PowerShell","Edit(./**)"]}}')
    $r = Invoke-Script $undo @('-Werkmap', $half, '-Bureaublad', $desk, '-Wat', 'alles', '-Ja')
    Test-That 'UND-03: undo that fails at the expertise module: the allow rules are already gone' ($r.code -eq 1 -and
        -not (Test-Path -LiteralPath (Join-Path $half '.claude\settings.local.json'))) $r.out
} catch {
    # An error stops the run: it must count as a failure, never as "0 failed".
    $fail++; "FAIL  error: $_"
} finally {
    Remove-Item Env:CLAUDE_CONFIG_DIR, Env:ASSISTENT_SQLITE3_ZIP, Env:ASSISTENT_VRIJ, Env:ASSISTENT_INTERNETPROEF -ErrorAction SilentlyContinue
    Test-That 'real user setup unchanged' ((Test-Same $before (Get-Prints)))
    Remove-Item -Recurse -Force -LiteralPath $root
}
"$fail failed"
if ($fail) { exit 1 }
exit 0
