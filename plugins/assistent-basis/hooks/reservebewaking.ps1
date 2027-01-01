# Reserve guard (GRD-13). The install copies this file into the work folder (.claude\reservebewaking.ps1) and registers
# it in the work folder's local settings file. The install writes no allow rule (TASK-119), but an older install's
# rules, a rule the user added or a permission mode can still let PowerShell or an edit run. If the package is
# switched off or removed, its guard no longer runs; then this file asks before every PowerShell call and every edit.
# It says nothing only when all of this holds, so the package guard alone decides and there is never a second question:
# the package is installed for this work folder (or the user), switched on (exactly true, under its exact name, in the
# settings that win: local over project over user), its guard is there, and the package's start hook left its mark
# for this very session (start.ps1): the settings alone cannot show that this session loaded the package's hooks.
# Anything it cannot read asks. Windows PowerShell 5.1; ASCII only.
$ErrorActionPreference = 'Stop'
$plugin = 'assistent-basis@renovatie-assistent'
$askOff = 'Bewaking: het pakket met de bewaking staat uit of ontbreekt. Niemand kijkt deze actie na. Mag ze toch door?'

function Write-Ask([string]$reason) {
    $out = @{ hookSpecificOutput = @{
        hookEventName = 'PreToolUse'
        permissionDecision = 'ask'
        permissionDecisionReason = $reason
    } }
    [Console]::Out.Write(($out | ConvertTo-Json -Depth 5 -Compress))
    exit 0
}

function Read-Settings([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    return [IO.File]::ReadAllText($path) | ConvertFrom-Json
}

# The property with exactly this name (JSON keys are case-sensitive; PowerShell's own lookup is not).
function Get-Exact($object, [string]$name) {
    if (-not $object) { return $null }
    $hit = @($object.PSObject.Properties | Where-Object { $_.Name -ceq $name })
    if ($hit.Count -ne 1) { return $null }
    return $hit[0]
}

function Get-FullPath([string]$path) { return [IO.Path]::GetFullPath($path).TrimEnd('\') }

function Test-PackageOn([string]$werkmap, [string]$config) {
    $on = $null
    foreach ($file in @((Join-Path $werkmap '.claude\settings.local.json'), (Join-Path $werkmap '.claude\settings.json'),
                        (Join-Path $config 'settings.json'))) {
        if ($null -ne $on) { break }
        $settings = Read-Settings $file
        $group = Get-Exact $settings 'enabledPlugins'
        if ($group) {
            $entry = Get-Exact $group.Value $plugin
            if ($entry) { $on = $entry.Value }
        }
    }
    if (-not ($on -is [bool] -and $on)) { return $false }
    $installed = Read-Settings (Join-Path $config 'plugins\installed_plugins.json')
    $plugins = Get-Exact $installed 'plugins'
    if (-not $plugins) { return $false }
    $list = Get-Exact $plugins.Value $plugin
    if (-not $list) { return $false }
    foreach ($item in @($list.Value)) {
        $forUs = ($item.scope -ceq 'user') -or ($item.scope -ceq 'project' -and $item.projectPath -is [string] -and
            [string]::Equals((Get-FullPath $item.projectPath), $werkmap, [StringComparison]::OrdinalIgnoreCase))
        if (-not $forUs -or -not ($item.installPath -is [string])) { continue }
        $hooks = Join-Path $item.installPath 'hooks\hooks.json'
        if ((Test-Path -LiteralPath (Join-Path $item.installPath 'hooks\guard.ps1') -PathType Leaf) -and
            (Test-Path -LiteralPath $hooks -PathType Leaf) -and [IO.File]::ReadAllText($hooks).Contains('hooks/guard.ps1')) { return $true }
    }
    return $false
}

try {
    # Read as UTF-8, like the package guard (the hook runs without a window, on an old code page).
    $stdin = New-Object IO.StreamReader ([Console]::OpenStandardInput()), (New-Object Text.UTF8Encoding $false)
    $in = $stdin.ReadToEnd() | ConvertFrom-Json
    $session = $in.session_id
    if (-not ($session -is [string]) -or $session -cnotmatch '^[A-Za-z0-9_-]{1,128}$') { Write-Ask $askOff }
    $werkmap = Get-FullPath (Split-Path -Parent $PSScriptRoot)
    $mark = Join-Path $werkmap ('.claude\bewaking-sessies\' + $session)
    if (-not (Test-Path -LiteralPath $mark -PathType Leaf)) { Write-Ask $askOff }
    $config = $env:CLAUDE_CONFIG_DIR
    if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
    if (Test-PackageOn $werkmap $config) { exit 0 }
    Write-Ask $askOff
} catch {
    Write-Ask $askOff
}
