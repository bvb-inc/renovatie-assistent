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
# Starts the hook exactly as the local settings file registers it, with a PowerShell call on stdin.
function Invoke-Registered($entry) {
    if (-not $entry) { return 'not registered' }
    $h = @($entry.hooks)[0]
    $psi = New-Object Diagnostics.ProcessStartInfo $h.command, ((@($h.args) | ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.EnvironmentVariables['CLAUDE_PROJECT_DIR'] = $werkmap
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.Write('{"hook_event_name":"PreToolUse","tool_name":"PowerShell","tool_input":{"command":"Get-Date"}}'); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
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
    # INS-04 (Q1 and Q4, 17 Dec): two allow rules, all PowerShell and Claude's edit tool in the work folder, and no other
    # permission. They sit in the local file: an allow rule in the project file waits for the folder's trust.
    $localPath = Join-Path $werkmap '.claude\settings.local.json'
    $l = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    Test-That 'INS-04: two allow rules added, PowerShell and Edit(./**), in the local file' ((@($l.permissions.allow) -join ',') -eq 'PowerShell(Get-Date),PowerShell,Edit(./**)' -and
        (@($l.permissions.deny) -join ',') -eq 'Read(./geheim.txt)' -and @($l.PSObject.Properties).Count -eq 2 -and -not $s.permissions)
    # GRD-13: the allow rules never stand without a guard. Next to them the install registers the reserve guard, in the
    # same file, for exactly the tools the rules open, and a guard that fails blocks the call (GRD-06).
    $reserve = @(Get-ReserveEntries $l)
    $h = $null; if ($reserve.Count) { $h = @($reserve[0].hooks)[0] }
    Test-That 'GRD-13: reserve guard registered once, next to the allow rules' ($reserve.Count -eq 1 -and @($reserve[0].hooks).Count -eq 1 -and
        $reserve[0].matcher -eq 'PowerShell|Edit|Write|MultiEdit|NotebookEdit' -and $h.type -eq 'command' -and $h.command -eq 'powershell' -and
        (@($h.args) -join ' ') -eq "-NoProfile -ExecutionPolicy Bypass -File $reserveCopy" -and $h.onFailure -eq 'block')
    Test-That 'GRD-13: reserve guard copied into the work folder' ((Test-Path -LiteralPath $reserveCopy) -and
        (Get-FileHash -LiteralPath $reserveCopy).Hash -eq (Get-FileHash -LiteralPath $reserveSource).Hash)
    Test-That 'the user''s own hook stays' ((@($l.hooks.PostToolUse) | ConvertTo-Json -Compress -Depth 5) -match 'eigen\.cmd' -and
        @($l.hooks.PSObject.Properties).Count -eq 2)
    Test-That 'GRD-13: package on: the registered reserve guard says nothing' ((Invoke-Registered $reserve[0]) -eq 'silent')
    Push-Location -LiteralPath $werkmap
    try { & claude plugin disable 'assistent-basis@renovatie-assistent' --scope project 2>&1 | Out-Null } finally { Pop-Location }
    Test-That 'GRD-13: package switched off: the registered reserve guard asks' ((Invoke-Registered $reserve[0]) -eq 'ask')
    Test-That 'no user settings written' (-not (Test-Path (Join-Path $config 'settings.json')))
    Test-That 'no global CLAUDE.md written' (-not (Test-Path (Join-Path $config 'CLAUDE.md')))
    Test-That 'CLAUDE.md made' (Test-Path (Join-Path $werkmap 'CLAUDE.md'))
    Test-That 'delete folder made' (Test-Path (Join-Path $werkmap '_te_verwijderen'))
    $icon = Join-Path $desk 'Proef.url'
    Test-That 'icon opens the work folder' ((Test-Path $icon) -and ((Get-Content -Raw $icon) -match 'claude://code/new\?folder='))

    $memory = Join-Path $werkmap 'CLAUDE.md'
    Add-Content -LiteralPath $memory -Value '- 16-12-2026: test-afspraak' -Encoding UTF8
    $memoryPrint = (Get-FileHash -LiteralPath $memory).Hash
    [IO.File]::WriteAllText($reserveCopy, '# changed')
    $r = Invoke-Script (Join-Path $repo 'install.ps1') $installArgs
    Test-That 'second run repairs' ($r.code -eq 0 -and $r.out -match 'Klaar')
    Test-That 'second run keeps CLAUDE.md' ((Get-FileHash -LiteralPath $memory).Hash -eq $memoryPrint)
    $l = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    Test-That 'second run adds no rule twice' ((@($l.permissions.allow) -join ',') -eq 'PowerShell(Get-Date),PowerShell,Edit(./**)')
    $reserve = @(Get-ReserveEntries $l)
    Test-That 'INS-05: second run registers the reserve guard once, keeps the user''s hook' ($reserve.Count -eq 1 -and
        @($l.hooks.PreToolUse).Count -eq 1 -and ((@($l.hooks.PostToolUse) | ConvertTo-Json -Compress -Depth 5) -match 'eigen\.cmd'))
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
    try { $r = Invoke-Script $undo @('-Werkmap', $werkmap, '-Bureaublad', $desk) }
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
    Test-That 'UND-03: undo removes the reserve guard and its copy, keeps the user''s hook' (@(Get-ReserveEntries $l).Count -eq 0 -and
        -not $l.hooks.PreToolUse -and ((@($l.hooks.PostToolUse) | ConvertTo-Json -Compress -Depth 5) -match 'eigen\.cmd') -and
        -not (Test-Path -LiteralPath $reserveCopy))
    Test-That 'undo removes the icon' (-not (Test-Path $icon))
    Test-That 'undo keeps CLAUDE.md' ((Get-FileHash -LiteralPath $memory).Hash -eq $memoryPrint)
    $installed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json'))
    Test-That 'package no longer installed' (-not ($installed -match 'assistent-basis'))
    $r = Invoke-Script $undo @('-Werkmap', $werkmap, '-Bureaublad', $desk)
    Test-That 'undo outside a work folder stops' ($r.code -eq 1 -and $r.out -match 'Geen werkmap')

    # UND-03 (Q4 review): undo removes the allow rules before the package and its guard. When the package step fails,
    # PowerShell and edits must not stay allowed without the guard.
    $half = Join-Path $root 'home\Halfweg'
    New-Item -ItemType Directory -Force -Path (Join-Path $half '.claude') | Out-Null
    [IO.File]::WriteAllText((Join-Path $half '.claude\settings.json'), '{"enabledPlugins":{"assistent-basis@renovatie-assistent":true}}')
    [IO.File]::WriteAllText((Join-Path $half '.claude\settings.local.json'), '{"permissions":{"allow":["PowerShell(Get-Date)","PowerShell","Edit(./**)"]}}')
    $r = Invoke-Script $undo @('-Werkmap', $half, '-Bureaublad', $desk)
    $l = [IO.File]::ReadAllText((Join-Path $half '.claude\settings.local.json')) | ConvertFrom-Json
    Test-That 'undo that fails halfway: the allow rules are already gone (UND-03)' ($r.code -eq 1 -and (@($l.permissions.allow) -join ',') -eq 'PowerShell(Get-Date)')
    # GRD-13: a switched-off package is still ours: undo must remove its allow rules, not stop with "Geen werkmap".
    $off = Join-Path $root 'home\Uit'
    New-Item -ItemType Directory -Force -Path (Join-Path $off '.claude') | Out-Null
    [IO.File]::WriteAllText((Join-Path $off '.claude\settings.json'), '{"enabledPlugins":{"assistent-basis@renovatie-assistent":false}}')
    [IO.File]::WriteAllText((Join-Path $off '.claude\settings.local.json'), '{"permissions":{"allow":["PowerShell","Edit(./**)"]}}')
    $r = Invoke-Script $undo @('-Werkmap', $off, '-Bureaublad', $desk)
    Test-That 'undo of a switched-off package removes the allow rules' (-not (Test-Path (Join-Path $off '.claude\settings.local.json')) -and
        -not ($r.out -match 'Geen werkmap'))
} catch {
    # An error stops the run: it must count as a failure, never as "0 failed".
    $fail++; "FAIL  error: $_"
} finally {
    Remove-Item Env:CLAUDE_CONFIG_DIR
    Test-That 'real user setup unchanged' ((Compare-Object $before (Get-Prints)) -eq $null)
    Remove-Item -Recurse -Force -LiteralPath $root
}
"$fail failed"
if ($fail) { exit 1 }
# The last undo run ends with exit code 1 on purpose; the result of this test is the count above.
exit 0
