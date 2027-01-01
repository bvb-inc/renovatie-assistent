# Tests install.ps1 and undo.ps1 (TRY-03, TRY-12, LRN-02) on a temp profile with a local catalogue.
# Claude Code runs with its own config folder (CLAUDE_CONFIG_DIR), so the real user setup is never touched;
# the test proves that with fingerprints of the real files before and after.
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$root = Join-Path $env:TEMP ('ra-s3-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$config = Join-Path $root 'config'; $desk = Join-Path $root 'desk'; $werkmap = Join-Path $root 'home\Werkmap'
New-Item -ItemType Directory -Force -Path $config, $desk | Out-Null
$real = @('settings.json', 'CLAUDE.md', 'plugins\installed_plugins.json') | ForEach-Object { Join-Path $env:USERPROFILE ".claude\$_" }
function Get-Prints { $real | ForEach-Object { if (Test-Path $_) { (Get-FileHash -LiteralPath $_).Hash } else { 'none' } } }
$before = Get-Prints
$env:CLAUDE_CONFIG_DIR = $config
# Every install gives everything (INS-02, TASK-119), so also sqlite3.exe: from the official zip in the test data.
$env:ASSISTENT_SQLITE3_ZIP = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\dl-sqlite\sqlite-tools-win-x64-3550000.zip'
function Invoke-Script([string]$path, [string[]]$arguments) {
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File $path @arguments 2>&1 | Out-String
    return @{ code = $LASTEXITCODE; out = $out }
}
$fail = 0
function Test-That([string]$name, [bool]$ok) {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name" }
}
$installArgs = @('-Werkmap', $werkmap, '-Catalogus', $repo, '-Bureaublad', $desk, '-IcoonNaam', 'Proef')
# The user's own rules in the local file (as "don't ask again" writes them) must survive install and undo (UND-03).
New-Item -ItemType Directory -Force -Path (Join-Path $werkmap '.claude') | Out-Null
$ownRules = '{"permissions":{"allow":["PowerShell(Get-Date)"],"deny":["Read(./geheim.txt)"]},"hooks":{"PostToolUse":[{"matcher":"Read","hooks":[{"type":"command","command":"eigen.cmd"}]}]}}'
# The reserve guard (GRD-13): registered in the local file, a copy of the package file in the work folder's .claude.
$reserveSource = Join-Path $repo 'plugins\assistent-basis\hooks\reservebewaking.ps1'
$reserveCopy = Join-Path $werkmap '.claude\reservebewaking.ps1'
function Get-ReserveEntries($local) {
    return @(@($local.hooks.PreToolUse) | Where-Object { $_ -and (@($_.hooks) | Where-Object { @($_.args) -contains $reserveCopy }) })
}
# Our hook objects, wherever they sit in the PreToolUse groups.
function Get-ReserveHooks($local) {
    return @(@($local.hooks.PreToolUse) | ForEach-Object { @($_.hooks) } | Where-Object { $_ -and @($_.args) -contains $reserveCopy })
}
function Invoke-Hook([string]$command, [string[]]$arguments, [string]$json) {
    $psi = New-Object Diagnostics.ProcessStartInfo $command, ((@($arguments) | ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.EnvironmentVariables['CLAUDE_PROJECT_DIR'] = $werkmap
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.Write($json); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    return $out
}
# A session as Claude Code runs it: the installed package's start hook first (it marks the session), then the hook
# exactly as the local settings file registers it, with a PowerShell call on stdin. -NoStart: the package's hooks
# never ran in this session (switched on during the session, or not loaded).
$sessionCount = 0
function Invoke-Registered($entry, [switch]$NoStart) {
    if (-not $entry) { return 'not registered' }
    $script:sessionCount++
    $session = 'proef-' + $script:sessionCount
    if (-not $NoStart) {
        $installed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json
        $start = Join-Path @($installed.plugins.'assistent-basis@renovatie-assistent')[0].installPath 'hooks\start.ps1'
        $null = Invoke-Hook 'powershell' @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $start) ('{"hook_event_name":"SessionStart","source":"startup","session_id":"' + $session + '"}')
    }
    $h = @(@($entry.hooks) | Where-Object { @($_.args) -contains $reserveCopy })[0]
    $out = Invoke-Hook $h.command @($h.args) ('{"session_id":"' + $session + '","hook_event_name":"PreToolUse","tool_name":"PowerShell","tool_input":{"command":"Get-Date"}}')
    if (-not $out.Trim()) { return 'silent' }
    return ($out | ConvertFrom-Json).hookSpecificOutput.permissionDecision
}
[IO.File]::WriteAllText((Join-Path $werkmap '.claude\settings.local.json'), $ownRules)
try {
    $r = Invoke-Script (Join-Path $repo 'install.ps1') $installArgs
    Test-That 'install ends with Klaar' ($r.code -eq 0 -and $r.out -match 'Klaar')
    $settingsPath = Join-Path $werkmap '.claude\settings.json'
    $s = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
    Test-That 'package on for the work folder' ($s.enabledPlugins.'assistent-basis@renovatie-assistent' -eq $true)
    Test-That 'update switch on' ($s.extraKnownMarketplaces.'renovatie-assistent'.autoUpdate -eq $true)
    Test-That 'own memory off' ($s.autoMemoryEnabled -eq $false)
    # INS-04 (TASK-119): the install writes no allow rule at all; the package guard allows what it judges safe. The
    # user's own rules stay as they were.
    $localPath = Join-Path $werkmap '.claude\settings.local.json'
    $l = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    Test-That 'INS-04: no allow rule added; the user''s own rules stay' ((@($l.permissions.allow) -join ',') -eq 'PowerShell(Get-Date)' -and
        (@($l.permissions.deny) -join ',') -eq 'Read(./geheim.txt)' -and @($l.PSObject.Properties).Count -eq 2 -and -not $s.permissions)
    Test-That 'INS-04: both modules on, no module choice (INS-02)' ($s.enabledPlugins.'assistent-expertise@renovatie-assistent' -eq $true -and
        (Test-Path -LiteralPath (Join-Path $werkmap 'assistent.db')))
    # GRD-13: the install registers the reserve guard in the local file, for PowerShell and the edit tools, and a guard
    # that fails blocks the call (GRD-06).
    $reserve = @(Get-ReserveEntries $l)
    $h = $null; if ($reserve.Count) { $h = @($reserve[0].hooks)[0] }
    Test-That 'GRD-13: reserve guard registered once' ($reserve.Count -eq 1 -and @($reserve[0].hooks).Count -eq 1 -and
        $reserve[0].matcher -eq 'PowerShell|Edit|Write|MultiEdit|NotebookEdit' -and $h.type -eq 'command' -and $h.command -eq 'powershell' -and
        (@($h.args) -join ' ') -eq "-NoProfile -ExecutionPolicy Bypass -File $reserveCopy" -and $h.onFailure -eq 'block')
    Test-That 'GRD-13: reserve guard copied into the work folder' ((Test-Path -LiteralPath $reserveCopy) -and
        (Get-FileHash -LiteralPath $reserveCopy).Hash -eq (Get-FileHash -LiteralPath $reserveSource).Hash)
    Test-That 'the user''s own hook stays' ((@($l.hooks.PostToolUse) | ConvertTo-Json -Compress -Depth 5) -match 'eigen\.cmd' -and
        @($l.hooks.PSObject.Properties).Count -eq 2)
    Test-That 'GRD-13: package on: the registered reserve guard says nothing' ((Invoke-Registered $reserve[0]) -eq 'silent')
    Test-That 'GRD-13: package on, but its hooks never ran in this session: asks' ((Invoke-Registered $reserve[0] -NoStart) -eq 'ask')
    Push-Location -LiteralPath $werkmap
    try { & claude plugin disable 'assistent-basis@renovatie-assistent' --scope project 2>&1 | Out-Null } finally { Pop-Location }
    Test-That 'GRD-13: package switched off: the registered reserve guard asks' ((Invoke-Registered $reserve[0]) -eq 'ask')
    # TASK-119 AC3: with the package off its guard does not run, and no settings file holds an allow rule that would let
    # a PowerShell call or an edit run unasked: only the user's own rule is left.
    $rules = @(foreach ($f in @($localPath, $settingsPath, (Join-Path $config 'settings.json'))) {
        if (Test-Path -LiteralPath $f) { @(([IO.File]::ReadAllText($f) | ConvertFrom-Json).permissions.allow | Where-Object { $_ }) } })
    Test-That 'TASK-119: package off: no allow rule in any settings file but the user''s own' (($rules -join ',') -ceq 'PowerShell(Get-Date)')
    Test-That 'no user settings written' (-not (Test-Path (Join-Path $config 'settings.json')))
    Test-That 'no global CLAUDE.md written' (-not (Test-Path (Join-Path $config 'CLAUDE.md')))
    Test-That 'CLAUDE.md made' (Test-Path (Join-Path $werkmap 'CLAUDE.md'))
    # LRN-06: a new CLAUDE.md has both headings, so the first line of a learning has its place.
    $newMemory = [IO.File]::ReadAllText((Join-Path $werkmap 'CLAUDE.md'), [Text.Encoding]::UTF8)
    Test-That 'LRN-06: a new CLAUDE.md has the headings Algemeen and Per firma, in that order' ($newMemory -match '(?m)^## Algemeen\r?$' -and $newMemory -match '(?m)^## Per firma\r?$' -and
        $newMemory.IndexOf('## Algemeen') -lt $newMemory.IndexOf('## Per firma'))
    Test-That 'LRN-06: a new CLAUDE.md is under 150 lines' (@($newMemory -split "`n").Count -lt 150)
    Test-That 'delete folder made' (Test-Path (Join-Path $werkmap '_te_verwijderen'))
    $icon = Join-Path $desk 'Proef.url'
    Test-That 'icon opens the work folder' ((Test-Path $icon) -and ((Get-Content -Raw $icon) -match 'claude://code/new\?folder='))

    $memory = Join-Path $werkmap 'CLAUDE.md'
    Add-Content -LiteralPath $memory -Value '- 16-12-2026: test-afspraak' -Encoding UTF8
    $memoryPrint = (Get-FileHash -LiteralPath $memory).Hash
    [IO.File]::WriteAllText($reserveCopy, '# changed')
    # Before the second run: the package is also switched off in the local file (that one wins over the project file);
    # the user put a hook of his own into our group; another work folder's reserve entry sits in the file too.
    $l = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    $l | Add-Member -NotePropertyName enabledPlugins -NotePropertyValue ([pscustomobject]@{ 'assistent-basis@renovatie-assistent' = $false; 'ander@elders' = $true }) -Force
    # TASK-119: an install from before 1 Jan wrote two allow rules (all PowerShell, Edit(./**)) into this file.
    $l.permissions.allow = @('PowerShell(Get-Date)', 'PowerShell', 'Edit(./**)')
    $group = @($l.hooks.PreToolUse)[0]
    $group.hooks = @(@($group.hooks) + [pscustomobject]@{ type = 'command'; command = 'mijn-check.cmd' })
    $otherCopy = Join-Path $root 'home\Andere\.claude\reservebewaking.ps1'
    $l.hooks.PreToolUse = @(@($l.hooks.PreToolUse) + [pscustomobject]@{ matcher = 'PowerShell'; hooks = @([pscustomobject]@{ type = 'command'; command = 'powershell'; args = @('-File', $otherCopy) }) })
    [IO.File]::WriteAllText($localPath, ($l | ConvertTo-Json -Depth 20))
    $r = Invoke-Script (Join-Path $repo 'install.ps1') $installArgs
    Test-That 'second run repairs' ($r.code -eq 0 -and $r.out -match 'Klaar')
    Test-That 'second run keeps CLAUDE.md' ((Get-FileHash -LiteralPath $memory).Hash -eq $memoryPrint)
    $l = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    Test-That 'TASK-119: second run removes the two allow rules of an older install, keeps the user''s own' (
        (@($l.permissions.allow) -join ',') -ceq 'PowerShell(Get-Date)' -and $r.out -match 'Hersteld:.*oude toelatingsregels verwijderd')
    $reserve = @(Get-ReserveEntries $l)
    $pre = @($l.hooks.PreToolUse) | ConvertTo-Json -Compress -Depth 10
    Test-That 'INS-05: second run registers the reserve guard once' (@(Get-ReserveHooks $l).Count -eq 1)
    Test-That 'INS-05: second run keeps the user''s hooks, also the one in our group' (
        ((@($l.hooks.PostToolUse) | ConvertTo-Json -Compress -Depth 5) -match 'eigen\.cmd') -and $pre -match 'mijn-check\.cmd')
    Test-That 'INS-05: second run keeps another work folder''s entry' ($pre.Contains(($otherCopy | ConvertTo-Json)))
    Test-That 'INS-05: second run removes the local switch-off, keeps other switches' (-not ($l.enabledPlugins.PSObject.Properties.Name -ccontains 'assistent-basis@renovatie-assistent') -and
        $l.enabledPlugins.'ander@elders' -eq $true)
    Test-That 'INS-05: second run repairs the reserve guard copy' ((Get-FileHash -LiteralPath $reserveCopy).Hash -eq (Get-FileHash -LiteralPath $reserveSource).Hash)
    $s = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
    Test-That 'INS-05: second run switches the package on again' ($s.enabledPlugins.'assistent-basis@renovatie-assistent' -eq $true -and
        (Invoke-Registered $reserve[0]) -eq 'silent')

    # Undo as in the app right after an install: claude is not on the PATH yet, only in the user's .local\bin
    # (the official install folder), and undo is not told the icon name (found 16 Dec on the test user).
    $undo = Join-Path $repo 'plugins\assistent-basis\scripts\undo.ps1'
    $realClaude = (Get-Command claude).Source
    $home2 = Join-Path $root 'home'; $bin = Join-Path $home2 '.local\bin'
    New-Item -ItemType Directory -Force -Path $bin | Out-Null
    New-Item -ItemType HardLink -Path (Join-Path $bin 'claude.exe') -Target $realClaude | Out-Null
    # Review 17 Dec: shortcuts to a look-alike folder or a subfolder are not ours; an unreadable shortcut must not stop undo.
    $look = Join-Path $desk 'Oud.url'; $sub = Join-Path $desk 'Klant.url'; $locked = Join-Path $desk 'Vast.url'
    [IO.File]::WriteAllText($look, "[InternetShortcut]`r`nURL=claude://code/new?folder=" + [Uri]::EscapeDataString($werkmap + ' oud') + "`r`n")
    [IO.File]::WriteAllText($sub, "[InternetShortcut]`r`nURL=claude://code/new?folder=" + [Uri]::EscapeDataString($werkmap + '\KlantB') + "`r`n")
    [IO.File]::WriteAllText($locked, "[InternetShortcut]`r`nURL=https://example.com/`r`n")
    $lock = [IO.File]::Open($locked, 'Open', 'Read', 'None')
    $savedPath = $env:Path; $savedProfile = $env:USERPROFILE
    $env:Path = (($env:Path -split ';') | Where-Object { $_ -and ($_.TrimEnd('\') -ne (Split-Path -Parent $realClaude)) }) -join ';'
    $env:USERPROFILE = $home2
    try { $r = Invoke-Script $undo @('-Werkmap', $werkmap, '-Bureaublad', $desk, '-Wat', 'alles', '-Ja') }
    finally { $env:Path = $savedPath; $env:USERPROFILE = $savedProfile; $lock.Close() }
    Test-That 'undo ends with the two lists' ($r.code -eq 0 -and $r.out -match 'Bewaard')
    Test-That 'undo says it removed the icon' ($r.out -match 'icoon')
    Test-That 'undo keeps a look-alike shortcut' (Test-Path $look)
    Test-That 'undo keeps a subfolder shortcut' (Test-Path $sub)
    Test-That 'undo keeps a locked shortcut' (Test-Path $locked)
    Test-That 'undo removes the project settings file' (-not (Test-Path (Join-Path $werkmap '.claude\settings.json')))
    $l = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    Test-That 'undo keeps only the user''s own rules' ((@($l.permissions.allow) -join ',') -eq 'PowerShell(Get-Date)' -and
        (@($l.permissions.deny) -join ',') -eq 'Read(./geheim.txt)')
    $pre = @($l.hooks.PreToolUse) | ConvertTo-Json -Compress -Depth 10
    Test-That 'UND-03: undo removes the reserve guard, its copy and the session marks' ((Get-ReserveHooks $l).Count -eq 0 -and
        -not (Test-Path -LiteralPath $reserveCopy) -and -not (Test-Path -LiteralPath (Join-Path $werkmap '.claude\bewaking-sessies')))
    Test-That 'UND-03: undo keeps the user''s hooks, also in our group, and another folder''s entry' (
        ((@($l.hooks.PostToolUse) | ConvertTo-Json -Compress -Depth 5) -match 'eigen\.cmd') -and $pre -match 'mijn-check\.cmd' -and
        $pre.Contains(($otherCopy | ConvertTo-Json)) -and $l.enabledPlugins.'ander@elders' -eq $true)
    Test-That 'undo removes the icon' (-not (Test-Path $icon))
    Test-That 'undo keeps CLAUDE.md' ((Get-FileHash -LiteralPath $memory).Hash -eq $memoryPrint)
    $installed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json'))
    Test-That 'package no longer installed' (-not ($installed -match 'assistent-basis'))
    $r = Invoke-Script $undo @('-Werkmap', $werkmap, '-Bureaublad', $desk)
    Test-That 'undo outside a work folder stops' ($r.code -eq 1 -and $r.out -match 'Geen werkmap')

    # UND-03 (Q4 review): undo removes the allow rules before the package and its guard. When a later step fails (here
    # the catalogue removal: this folder never added it), PowerShell and edits must not stay allowed without the guard.
    # test-install-expertise.ps1 makes the package step itself fail.
    $half = Join-Path $root 'home\Halfweg'
    New-Item -ItemType Directory -Force -Path (Join-Path $half '.claude') | Out-Null
    [IO.File]::WriteAllText((Join-Path $half '.claude\settings.json'), '{"enabledPlugins":{"assistent-basis@renovatie-assistent":true}}')
    [IO.File]::WriteAllText((Join-Path $half '.claude\settings.local.json'), '{"permissions":{"allow":["PowerShell(Get-Date)","PowerShell","Edit(./**)"]}}')
    $r = Invoke-Script $undo @('-Werkmap', $half, '-Bureaublad', $desk, '-Wat', 'alles', '-Ja')
    $l = [IO.File]::ReadAllText((Join-Path $half '.claude\settings.local.json')) | ConvertFrom-Json
    Test-That 'undo that fails halfway: the allow rules are already gone (UND-03)' ($r.code -eq 1 -and (@($l.permissions.allow) -join ',') -eq 'PowerShell(Get-Date)')
    # GRD-13: a switched-off package is still ours: undo must remove its allow rules, not stop with "Geen werkmap".
    $off = Join-Path $root 'home\Uit'
    New-Item -ItemType Directory -Force -Path (Join-Path $off '.claude') | Out-Null
    [IO.File]::WriteAllText((Join-Path $off '.claude\settings.json'), '{"enabledPlugins":{"assistent-basis@renovatie-assistent":false}}')
    [IO.File]::WriteAllText((Join-Path $off '.claude\settings.local.json'), '{"permissions":{"allow":["PowerShell","Edit(./**)"]}}')
    $r = Invoke-Script $undo @('-Werkmap', $off, '-Bureaublad', $desk, '-Wat', 'alles', '-Ja')
    Test-That 'undo of a switched-off package removes the allow rules' (-not (Test-Path (Join-Path $off '.claude\settings.local.json')) -and
        -not ($r.out -match 'Geen werkmap'))

    # GRD-13 with a stand-in claude command (first on the PATH), to steer what the package install leaves behind.
    # It writes the project settings like "plugin install" does, and installed_plugins.json with the folder name that
    # STUB_PROJECT gives (the real folder, as Claude Code saw it), or none at all with STUB_NONE.
    $stub = Join-Path $root 'stub'; $stubConfig = Join-Path $root 'stubconfig'
    New-Item -ItemType Directory -Force -Path $stub, $stubConfig | Out-Null
    [IO.File]::WriteAllText((Join-Path $stub 'claude.cmd'), "@powershell -NoProfile -ExecutionPolicy Bypass -File `"%~dp0stub.ps1`" %*`r`n")
    $stubScript = @'
if ($args[1] -ne 'install') { exit 0 }
# Both modules at once (the install always installs both): a second install call writes the same.
$plugins = @('assistent-basis', 'assistent-expertise')
New-Item -ItemType Directory -Force -Path '.claude' | Out-Null
$on = @{}; foreach ($p in $plugins) { $on["$p@renovatie-assistent"] = $true }
$s = @{ extraKnownMarketplaces = @{ 'renovatie-assistent' = @{ source = @{ source = 'directory'; path = 'x' } } }; enabledPlugins = $on }
[IO.File]::WriteAllText((Join-Path (Get-Location).Path '.claude\settings.json'), ($s | ConvertTo-Json -Depth 10))
if ($env:STUB_NONE) { exit 0 }
New-Item -ItemType Directory -Force -Path (Join-Path $env:CLAUDE_CONFIG_DIR 'plugins') | Out-Null
$list = @{}; foreach ($p in $plugins) { $list["$p@renovatie-assistent"] = @(@{ scope = 'project'; installPath = (Join-Path $env:STUB_PLUGINS $p); projectPath = $env:STUB_PROJECT }) }
$i = @{ version = 2; plugins = $list }
[IO.File]::WriteAllText((Join-Path $env:CLAUDE_CONFIG_DIR 'plugins\installed_plugins.json'), ($i | ConvertTo-Json -Depth 10))
'@
    [IO.File]::WriteAllText((Join-Path $stub 'stub.ps1'), $stubScript)
    $realDir = Join-Path $root 'home\Echt'; $link = Join-Path $root 'home\Link'
    New-Item -ItemType Directory -Force -Path $realDir | Out-Null
    New-Item -ItemType Junction -Path $link -Target $realDir | Out-Null
    $savedPath = $env:Path
    $env:Path = $stub + ';' + $env:Path; $env:CLAUDE_CONFIG_DIR = $stubConfig
    $env:STUB_PLUGINS = Join-Path $repo 'plugins'; $env:STUB_PROJECT = $realDir
    try {
        # The install is told the folder through a junction; Claude Code wrote down the real folder.
        $r = Invoke-Script (Join-Path $repo 'install.ps1') @('-Werkmap', $link, '-Catalogus', $repo, '-Bureaublad', $desk, '-IcoonNaam', 'Link')
        # TASK-119 fix round 1: every install makes the database too, and the store script refuses a work folder that
        # runs through a link. So the install refuses such a folder at the very start, with one Dutch line, before
        # anything is installed.
        Test-That 'install through a junction stops at the start with one Dutch line, nothing installed' ($r.code -eq 1 -and
            $r.out.Trim() -match '^De werkmap .* loopt via een koppeling' -and @($r.out.Trim() -split "`n").Count -eq 1 -and
            -not (Test-Path -LiteralPath (Join-Path $realDir '.claude')) -and -not (Test-Path -LiteralPath (Join-Path $desk 'Link.url')))
        # Fix round 2: the same junction given as a relative path, and with forward slashes, inside it.
        Push-Location -LiteralPath (Join-Path $root 'home')
        try {
            foreach ($given in @('Link', '.\Link\sub', ($link.Replace('\', '/') + '/sub'))) {
                $r = Invoke-Script (Join-Path $repo 'install.ps1') @('-Werkmap', $given, '-Catalogus', $repo, '-Bureaublad', $desk, '-IcoonNaam', 'Link')
                Test-That "R2.3: install through a junction written as '$given' stops at the start" ($r.code -eq 1 -and
                    $r.out.Trim() -match '^De werkmap .* loopt via een koppeling' -and -not (Test-Path -LiteralPath (Join-Path $realDir '.claude')))
            }
        } finally { Pop-Location }
        # LRN-02, LRN-06: an old flat CLAUDE.md (no headings) stays as it is, byte for byte; only Claude, after the user's yes, orders it.
        $flat = Join-Path $root 'home\Plat'
        New-Item -ItemType Directory -Force -Path $flat | Out-Null
        $flatText = "# Afspraken`r`n`r`n- 12-12-2026: een meetstaat heet bij ons een telblad`r`n"
        [IO.File]::WriteAllText((Join-Path $flat 'CLAUDE.md'), $flatText, (New-Object Text.UTF8Encoding $false))
        $env:STUB_PROJECT = $flat
        $r = Invoke-Script (Join-Path $repo 'install.ps1') @('-Werkmap', $flat, '-Catalogus', $repo, '-Bureaublad', $desk, '-IcoonNaam', 'Plat')
        Test-That 'LRN-02, LRN-06: install leaves an old flat CLAUDE.md as it is, no headings added' ($r.code -eq 0 -and
            [IO.File]::ReadAllText((Join-Path $flat 'CLAUDE.md')) -ceq $flatText)
        $env:STUB_NONE = '1'
        $none = Join-Path $root 'home\Geen'
        Remove-Item -LiteralPath (Join-Path $stubConfig 'plugins\installed_plugins.json')
        $r = Invoke-Script (Join-Path $repo 'install.ps1') @('-Werkmap', $none, '-Catalogus', $repo, '-Bureaublad', $desk, '-IcoonNaam', 'Geen')
        Test-That 'no list of installed packages: one Dutch line, no allow rules' ($r.code -eq 1 -and $r.out -match 'Installatie mislukt' -and
            -not ($r.out -match 'Exception|At line') -and -not (Test-Path -LiteralPath (Join-Path $none '.claude\settings.local.json')))
    } finally {
        $env:Path = $savedPath; $env:CLAUDE_CONFIG_DIR = $config
        Remove-Item Env:STUB_NONE, Env:STUB_PLUGINS, Env:STUB_PROJECT -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $link) { [IO.Directory]::Delete($link) }
    }
} catch {
    # An error stops the run: it must count as a failure, never as "0 failed".
    $fail++; "FAIL  error: $_"
} finally {
    Remove-Item Env:CLAUDE_CONFIG_DIR, Env:ASSISTENT_SQLITE3_ZIP -ErrorAction SilentlyContinue
    Test-That 'real user setup unchanged' ((Compare-Object $before (Get-Prints)) -eq $null)
    Remove-Item -Recurse -Force -LiteralPath $root
}
"$fail failed"
if ($fail) { exit 1 }
# The last undo run ends with exit code 1 on purpose; the result of this test is the count above.
exit 0
