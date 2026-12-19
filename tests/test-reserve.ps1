# Tests reservebewaking.ps1 (GRD-13): the install's allow rules never stand without a guard. The reserve guard sits in
# the work folder (copied there by the install) and is registered in its local settings file. While the package is
# installed for this work folder, switched on, and its guard is there, it says nothing (the package guard decides, so
# there is never a second question). Otherwise it asks before every PowerShell call and every file edit.
# Each case builds a fake Claude profile and work folder in %TEMP%; the real user setup is never read.
# An error stops the run with exit code 1: it never counts as a pass.
$ErrorActionPreference = 'Stop'
$source = (Resolve-Path (Join-Path $PSScriptRoot '..\plugins\assistent-basis\hooks\reservebewaking.ps1')).Path
$plugin = 'assistent-basis@renovatie-assistent'
$fail = 0
function Test-That([string]$name, [bool]$ok) { if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name" } }
function Write-Json([string]$path, $object) {
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $path) | Out-Null
    $text = if ($object -is [string]) { $object } else { $object | ConvertTo-Json -Depth 10 }
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding $false))
}

# A fake setup as a real install leaves it (layout seen on 19 Dec with Claude Code 2.1.332: installed_plugins.json
# version 2, one entry per scope with installPath and projectPath; "plugin disable --scope project" writes false
# into the project settings file).
function New-Setup([hashtable]$o) {
    $root = Join-Path $env:TEMP ('ra-rb-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
    $config = Join-Path $root 'config'; $werk = Join-Path $root 'Werkmap'
    if ($o.viaHome) { $config = Join-Path $root 'home\.claude' }
    $install = Join-Path $config 'plugins\cache\renovatie-assistent\assistent-basis\0.1.8'
    New-Item -ItemType Directory -Force -Path (Join-Path $install 'hooks'), (Join-Path $werk '.claude') | Out-Null
    if (-not $o.noGuard) { Write-Json (Join-Path $install 'hooks\guard.ps1') '# guard' }
    Write-Json (Join-Path $install 'hooks\hooks.json') '{"hooks":{"PreToolUse":[{"matcher":"PowerShell","hooks":[{"type":"command","command":"powershell","args":["-File","${CLAUDE_PLUGIN_ROOT}/hooks/guard.ps1"]}]}]}}'
    $projectPath = $werk; if ($o.otherProject) { $projectPath = Join-Path $root 'Andere' }
    $entries = @(@{ scope = 'project'; installPath = $install; version = '0.1.8'; projectPath = $projectPath })
    if ($o.userScope) { $entries = @(@{ scope = 'user'; installPath = $install; version = '0.1.8' }) }
    if (-not $o.notInstalled) { Write-Json (Join-Path $config 'plugins\installed_plugins.json') @{ version = 2; plugins = @{ $plugin = $entries } } }
    $projectOn = $true; if ($o.ContainsKey('project')) { $projectOn = $o.project }
    if ($null -ne $projectOn) { Write-Json (Join-Path $werk '.claude\settings.json') @{ enabledPlugins = @{ $plugin = $projectOn } } }
    if ($o.ContainsKey('local')) { Write-Json (Join-Path $werk '.claude\settings.local.json') @{ enabledPlugins = @{ $plugin = $o.local } } }
    if ($o.ContainsKey('user')) { Write-Json (Join-Path $config 'settings.json') @{ enabledPlugins = @{ $plugin = $o.user } } }
    if ($o.brokenLocal) { Write-Json (Join-Path $werk '.claude\settings.local.json') '{"enabledPlugins": {' }
    if ($o.localRaw) { Write-Json (Join-Path $werk '.claude\settings.local.json') $o.localRaw }
    if ($o.projectRaw) { Write-Json (Join-Path $werk '.claude\settings.json') $o.projectRaw }
    if ($o.installedRaw) { Write-Json (Join-Path $config 'plugins\installed_plugins.json') ($o.installedRaw.Replace('{I}', $install.Replace('\', '\\')).Replace('{W}', $werk.Replace('\', '\\'))) }
    # The package's start hook leaves a mark for each session whose hooks it runs in (start.ps1); default: session s1.
    $marks = Join-Path $werk '.claude\bewaking-sessies'
    New-Item -ItemType Directory -Force -Path $marks | Out-Null
    $mark = 's1'; if ($o.ContainsKey('mark')) { $mark = $o.mark }
    if ($mark -eq 'folder') { New-Item -ItemType Directory -Path (Join-Path $marks 's1') | Out-Null }
    elseif ($mark) { Write-Json (Join-Path $marks $mark) '' }
    Copy-Item -LiteralPath $source -Destination (Join-Path $werk '.claude\reservebewaking.ps1')
    return @{ root = $root; config = $config; werk = $werk }
}

# Starts the copy in the work folder the way Claude Code does: JSON on stdin, no window, the profile in the environment.
function Invoke-Reserve($setup, [string]$json, [switch]$viaHome) {
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', ('-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $setup.werk '.claude\reservebewaking.ps1') + '"')
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.EnvironmentVariables.Remove('CLAUDE_CONFIG_DIR')
    if ($viaHome) {
        # No CLAUDE_CONFIG_DIR: the profile is %USERPROFILE%\.claude.
        $psi.EnvironmentVariables['USERPROFILE'] = Split-Path -Parent $setup.config
    } else { $psi.EnvironmentVariables['CLAUDE_CONFIG_DIR'] = $setup.config }
    $psi.EnvironmentVariables['CLAUDE_PROJECT_DIR'] = $setup.werk
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.Write($json); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    $decision = $null
    if ($out.Trim()) { try { $decision = ($out | ConvertFrom-Json).hookSpecificOutput.permissionDecision } catch { $decision = 'unreadable' } }
    return @{ code = $p.ExitCode; out = $out; decision = $decision }
}

$ps = '{"session_id":"s1","hook_event_name":"PreToolUse","tool_name":"PowerShell","tool_input":{"command":"Get-Date"}}'
$edit = '{"session_id":"s1","hook_event_name":"PreToolUse","tool_name":"Edit","tool_input":{"file_path":"C:\\x\\a.txt","old_string":"a","new_string":"b"}}'
$write = '{"session_id":"s1","hook_event_name":"PreToolUse","tool_name":"Write","tool_input":{"file_path":"C:\\x\\a.txt","content":"b"}}'
$installedOk = '{"version":2,"plugins":{"assistent-basis@renovatie-assistent":[{"scope":"project","installPath":"{I}","projectPath":"{W}"}]}}'
$cases = @(
    @{ n='package on: silent for PowerShell (no second question)'; o=@{}; i=$ps; want=$null }
    @{ n='package on: silent for an edit'; o=@{}; i=$edit; want=$null }
    @{ n='package switched off in the project file: PowerShell asks'; o=@{ project=$false }; i=$ps; want='ask' }
    @{ n='package switched off: an edit asks'; o=@{ project=$false }; i=$edit; want='ask' }
    @{ n='package switched off: a write asks'; o=@{ project=$false }; i=$write; want='ask' }
    @{ n='switched off in the local file wins over on in the project file'; o=@{ local=$false }; i=$ps; want='ask' }
    @{ n='on in the local file wins over off in the project file'; o=@{ project=$false; local=$true }; i=$ps; want=$null }
    @{ n='off in the user file, on in the project file: the project wins'; o=@{ user=$false }; i=$ps; want=$null }
    @{ n='not switched on anywhere: asks'; o=@{ project=$null }; i=$ps; want='ask' }
    @{ n='on only in the user file, installed for this folder: silent'; o=@{ project=$null; user=$true }; i=$ps; want=$null }
    @{ n='package removed (not installed): asks'; o=@{ notInstalled=$true }; i=$ps; want='ask' }
    @{ n='installed for another folder only: asks'; o=@{ otherProject=$true }; i=$ps; want='ask' }
    @{ n='installed for the user (all folders): silent'; o=@{ userScope=$true }; i=$ps; want=$null }
    @{ n='package guard file missing: asks'; o=@{ noGuard=$true }; i=$ps; want='ask' }
    @{ n='a settings file it cannot read: asks'; o=@{ brokenLocal=$true }; i=$ps; want='ask' }
    @{ n='input it cannot read, package on: asks'; o=@{}; i='not json'; want='ask' }
    # Claude Code reads the settings as JSON: a key in other letters is another key, and only true switches on.
    @{ n='key in capitals in the local file does not count: project off asks'; o=@{ project=$false; localRaw='{"enabledPlugins":{"ASSISTENT-BASIS@renovatie-assistent":true}}' }; i=$ps; want='ask' }
    @{ n='"true" as text is not on: asks'; o=@{ projectRaw='{"enabledPlugins":{"assistent-basis@renovatie-assistent":"true"}}' }; i=$ps; want='ask' }
    @{ n='1 is not on: asks'; o=@{ projectRaw='{"enabledPlugins":{"assistent-basis@renovatie-assistent":1}}' }; i=$ps; want='ask' }
    @{ n='installed under a key in capitals does not count: asks'; o=@{ installedRaw=$installedOk.Replace('assistent-basis@', 'Assistent-Basis@') }; i=$ps; want='ask' }
    @{ n='installed under the exact key: silent'; o=@{ installedRaw=$installedOk }; i=$ps; want=$null }
    # The settings can say on while this session never loaded the package's hooks (switched on during the session,
    # or the folder not trusted). Only the mark of the package's start hook for this very session proves they run.
    @{ n='no mark of the package for this session: asks'; o=@{ mark=$null }; i=$ps; want='ask' }
    @{ n='a mark of another session only: asks'; o=@{ mark='s2' }; i=$ps; want='ask' }
    @{ n='a mark that is a folder, not a file: asks'; o=@{ mark='folder' }; i=$ps; want='ask' }
    @{ n='no session id in the input: asks'; o=@{}; i='{"tool_name":"PowerShell","tool_input":{"command":"Get-Date"}}'; want='ask' }
    @{ n='a session id that walks out of the mark folder: asks'; o=@{ mark='..\s1' }; i=$ps.Replace('"s1"', '"..\\s1"'); want='ask' }
)
foreach ($c in $cases) {
    $s = New-Setup $c.o
    try {
        $r = Invoke-Reserve $s $c.i
        Test-That $c.n ($r.code -eq 0 -and $r.decision -eq $c.want)
    } finally { Remove-Item -Recurse -Force -LiteralPath $s.root }
}

# Without CLAUDE_CONFIG_DIR the profile is the user's own .claude folder.
foreach ($c in @(@{ n='no profile variable: package on in %USERPROFILE%\.claude is seen'; o=@{ viaHome=$true }; want=$null },
                 @{ n='no profile variable: package off asks'; o=@{ viaHome=$true; project=$false }; want='ask' })) {
    $s = New-Setup $c.o
    try { $r = Invoke-Reserve $s $ps -viaHome; Test-That $c.n ($r.code -eq 0 -and $r.decision -eq $c.want) }
    finally { Remove-Item -Recurse -Force -LiteralPath $s.root }
}

# The question is Dutch and ASCII on the wire (the hook runs without a window, like the package guard).
$s = New-Setup @{ project = $false }
try {
    $r = Invoke-Reserve $s $ps
    Test-That 'the question says the guard is off, in Dutch' ($r.out -match 'Bewaking' -and $r.out -match 'staat uit')
    Test-That 'only ASCII on the wire' (-not ($r.out -match '[^\x00-\x7F]'))
} finally { Remove-Item -Recurse -Force -LiteralPath $s.root }
Test-That 'the script is ASCII only' (-not ([IO.File]::ReadAllText($source) -match '[^\x00-\x7F]'))

"$($cases.Count + 5 - $fail)/$($cases.Count + 5) passed"
if ($fail) { exit 1 }
