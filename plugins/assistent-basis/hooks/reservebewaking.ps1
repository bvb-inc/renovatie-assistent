# Reserve guard (GRD-13). The install copies this file into the work folder (.claude\reservebewaking.ps1) and registers
# it in the work folder's local settings file, next to its two allow rules (all PowerShell, edits in the work folder).
# Those rules are safe only with the package guard. If the package is switched off or removed, its guard no longer
# runs, but the rules stay; then this file asks before every PowerShell call and every file edit.
# While the package is installed for this work folder, switched on, and its guard is there, it says nothing, so the
# package guard alone decides and there is never a second question. Anything it cannot read asks.
# Windows PowerShell 5.1; ASCII only.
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

function Get-FullPath([string]$path) { return [IO.Path]::GetFullPath($path).TrimEnd('\') }

# True only when the package is installed for this work folder (or for the user), switched on in the settings that
# win (local over project over user), and its guard is registered and present.
function Test-PackageOn([string]$werkmap, [string]$config) {
    $on = $null
    foreach ($file in @((Join-Path $werkmap '.claude\settings.local.json'), (Join-Path $werkmap '.claude\settings.json'),
                        (Join-Path $config 'settings.json'))) {
        $settings = Read-Settings $file
        if ($null -eq $on -and $settings -and $settings.enabledPlugins) {
            $entry = $settings.enabledPlugins.PSObject.Properties[$plugin]
            if ($entry) { $on = $entry.Value }
        }
    }
    if ($on -ne $true) { return $false }
    $installed = Read-Settings (Join-Path $config 'plugins\installed_plugins.json')
    if (-not $installed -or -not $installed.plugins) { return $false }
    $list = $installed.plugins.PSObject.Properties[$plugin]
    if (-not $list) { return $false }
    foreach ($item in @($list.Value)) {
        $forUs = ($item.scope -eq 'user') -or
            ($item.projectPath -is [string] -and [string]::Equals((Get-FullPath $item.projectPath), $werkmap, [StringComparison]::OrdinalIgnoreCase))
        if (-not $forUs -or -not ($item.installPath -is [string])) { continue }
        $hooks = Join-Path $item.installPath 'hooks\hooks.json'
        if ((Test-Path -LiteralPath (Join-Path $item.installPath 'hooks\guard.ps1')) -and (Test-Path -LiteralPath $hooks) -and
            [IO.File]::ReadAllText($hooks).Contains('hooks/guard.ps1')) { return $true }
    }
    return $false
}

try {
    # The tool call itself is not needed: with the package on its guard judges it, with the package off all ask.
    [Console]::In.ReadToEnd() | Out-Null
    $werkmap = Get-FullPath (Split-Path -Parent $PSScriptRoot)
    $config = $env:CLAUDE_CONFIG_DIR
    if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
    if (Test-PackageOn $werkmap $config) { exit 0 }
    Write-Ask $askOff
} catch {
    Write-Ask $askOff
}
