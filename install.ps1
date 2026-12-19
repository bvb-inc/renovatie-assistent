# Install of the renovation assistant (trial: package assistent-basis only).
# Runs twice safely: a second run repairs and never touches CLAUDE.md or the user's data.
# Windows PowerShell 5.1 compatible; ASCII only. Messages to the user are Dutch.
param(
    [string]$Werkmap = (Join-Path $env:USERPROFILE 'Claude-Werkmap'),
    [string]$Catalogus = 'bvb-inc/renovatie-assistent',
    [string]$Bureaublad = [Environment]::GetFolderPath('Desktop'),
    [string]$IcoonNaam = 'Renovatie-assistent'
)
$ErrorActionPreference = 'Stop'
$plugin = 'assistent-basis@renovatie-assistent'
function Stop-Install([string]$message) { Write-Output $message; exit 1 }
# Text on stderr must not stop the script (Windows PowerShell 5.1 throws on it under 'Stop'); the exit code decides.
function Invoke-Claude([string[]]$arguments) {
    $saved = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { $out = & claude @arguments 2>&1 | Out-String } finally { $ErrorActionPreference = $saved }
    if ($LASTEXITCODE -ne 0) { Stop-Install ("Installatie mislukt bij 'claude " + ($arguments -join ' ') + "': " + $out.Trim()) }
}
function Write-Utf8([string]$path, [string]$text) {
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding $false))
}

# 1. Room and internet, before any change (INS-09)
$free = (New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($Werkmap))).AvailableFreeSpace
if ($free -lt 1GB) { Stop-Install ("Te weinig ruimte: {0:N1} GB vrij, 1 GB nodig." -f ($free / 1GB)) }
if ($Catalogus -match '^[\w.-]+/[\w.-]+$') {
    try { Invoke-WebRequest -Uri 'https://github.com' -Method Head -UseBasicParsing -TimeoutSec 15 | Out-Null }
    catch { Stop-Install 'Geen internet. Probeer later opnieuw.' }
}

# 2. The claude command (INS-03): the official install line when it is missing
if (-not (Get-Command claude -ErrorAction SilentlyContinue)) {
    Write-Output 'De claude-opdracht ontbreekt. Ik installeer ze.'
    # In its own process: the official script sets strict mode and may call exit, which must not end this script.
    $saved = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { & powershell -NoProfile -ExecutionPolicy Bypass -Command "irm https://claude.ai/install.ps1 | iex" 2>&1 | Out-Null }
    finally { $ErrorActionPreference = $saved }
    $env:Path = $env:Path + ';' + (Join-Path $env:USERPROFILE '.local\bin')
    if (-not (Get-Command claude -ErrorAction SilentlyContinue)) { Stop-Install 'De claude-opdracht kon niet geinstalleerd worden.' }
}

# 3. Work folder; CLAUDE.md only when it is missing (LRN-02)
New-Item -ItemType Directory -Force -Path $Werkmap, (Join-Path $Werkmap '_te_verwijderen') | Out-Null
$memory = Join-Path $Werkmap 'CLAUDE.md'
if (-not (Test-Path -LiteralPath $memory)) {
    Write-Utf8 $memory ("# Afspraken`r`n`r`nClaude zet hier een regel met de datum als je " + [char]0x201C + 'Onthouden? ja' + [char]0x201D + " kiest.`r`n")
}

# 4. Catalogue and package, for this work folder only (INS-04)
Push-Location -LiteralPath $Werkmap
try {
    Invoke-Claude @('plugin', 'marketplace', 'add', $Catalogus, '--scope', 'project')
    Invoke-Claude @('plugin', 'install', $plugin, '--scope', 'project')
} finally { Pop-Location }

# 5. Update switch on, Claude Code's own memory off (INS-04)
$settingsPath = Join-Path $Werkmap '.claude\settings.json'
$settings = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
$entry = $settings.extraKnownMarketplaces.'renovatie-assistent'
if (-not $entry) { Stop-Install 'Installatie mislukt: de catalogus staat niet in de instellingen.' }
$entry | Add-Member -NotePropertyName autoUpdate -NotePropertyValue $true -Force
$settings | Add-Member -NotePropertyName autoMemoryEnabled -NotePropertyValue $false -Force
# A second run switches the package on again if it was switched off (INS-05).
$settings.enabledPlugins | Add-Member -NotePropertyName $plugin -NotePropertyValue $true -Force
Write-Utf8 $settingsPath ($settings | ConvertTo-Json -Depth 20)

# 5b. The reserve guard (GRD-13): a copy in the work folder, outside the package. If the package is ever switched off
# or removed, its guard stops, but the allow rules below would stay; then the reserve guard asks before each call.
$config = $env:CLAUDE_CONFIG_DIR
if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
$full = [IO.Path]::GetFullPath($Werkmap).TrimEnd('\')
try { $installed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json }
catch { Stop-Install 'Installatie mislukt: de lijst met geinstalleerde pakketten is niet te lezen.' }
# Is this the work folder? Claude Code may write it down in another form (a link, a short 8.3 name): a test file
# made here must show up there.
function Test-SameFolder([string]$other) {
    if (-not $other) { return $false }
    if ([string]::Equals([IO.Path]::GetFullPath($other).TrimEnd('\'), $full, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    $name = 'ra-proef-' + [Guid]::NewGuid().ToString('N')
    $probe = Join-Path $full ('.claude\' + $name)
    [IO.File]::WriteAllText($probe, '')
    try { return [IO.File]::Exists((Join-Path $other ('.claude\' + $name))) } finally { Remove-Item -LiteralPath $probe }
}
$ours = @()
if ($installed -and $installed.plugins) {
    $ours = @(@($installed.plugins.PSObject.Properties | Where-Object { $_.Name -ceq $plugin } | ForEach-Object { @($_.Value) }) |
        Where-Object { $_.projectPath -is [string] -and $_.installPath -is [string] -and (Test-SameFolder $_.projectPath) })
}
if (-not $ours) { Stop-Install 'Installatie mislukt: het pakket staat niet bij de geinstalleerde pakketten.' }
# The copy is named by the folder as Claude Code knows it, which is also the folder the reserve guard compares.
$reserve = Join-Path ([IO.Path]::GetFullPath($ours[0].projectPath).TrimEnd('\')) '.claude\reservebewaking.ps1'
Copy-Item -LiteralPath (Join-Path $ours[0].installPath 'hooks\reservebewaking.ps1') -Destination $reserve -Force

# 5c. Allow all PowerShell (Q1) and Claude's own edit tool in the work folder (Q4): without them Claude Code asks
# before every Excel/Word read, dossier read, note and Onthouden line. Our guard is then the only check for both.
# In the local file: an allow rule in the project file waits for the folder's trust. The reserve guard is registered
# in the same write, for exactly the tools these rules open; a guard that fails blocks the call (GRD-06).
$localPath = Join-Path $Werkmap '.claude\settings.local.json'
$local = [pscustomobject]@{}
if (Test-Path -LiteralPath $localPath) { $local = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json }
if (-not $local.permissions) { $local | Add-Member -NotePropertyName permissions -NotePropertyValue ([pscustomobject]@{}) -Force }
$allow = @($local.permissions.allow | Where-Object { $_ })
foreach ($rule in @('PowerShell', 'Edit(./**)')) { if ($allow -cnotcontains $rule) { $allow += $rule } }
$local.permissions | Add-Member -NotePropertyName allow -NotePropertyValue $allow -Force
# A switch-off of the package in the local file would win over the project file: a second run removes it (INS-05).
if ($local.enabledPlugins) {
    foreach ($p in @($local.enabledPlugins.PSObject.Properties | Where-Object { $_.Name -ceq $plugin })) { $local.enabledPlugins.PSObject.Properties.Remove($p.Name) }
    if (@($local.enabledPlugins.PSObject.Properties).Count -eq 0) { $local.PSObject.Properties.Remove('enabledPlugins') }
}
if (-not $local.hooks) { $local | Add-Member -NotePropertyName hooks -NotePropertyValue ([pscustomobject]@{}) -Force }
# A second run replaces our hook and never adds it twice (INS-05). Only our own hook object goes, found by its exact
# path; the user's hooks stay, also in the same group, and so does another work folder's entry.
$pre = @()
foreach ($group in @($local.hooks.PreToolUse | Where-Object { $_ })) {
    $all = @($group.hooks)
    $rest = @($all | Where-Object { -not (@($_.args) | Where-Object { [string]::Equals([string]$_, $reserve, [StringComparison]::OrdinalIgnoreCase) }) })
    if ($rest.Count -eq $all.Count) { $pre += $group; continue }
    if ($rest.Count) { $group.hooks = $rest; $pre += $group }
}
$pre += [pscustomobject]@{
    matcher = 'PowerShell|Edit|Write|MultiEdit|NotebookEdit'
    hooks = @([pscustomobject]@{ type = 'command'; command = 'powershell'
        args = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $reserve); onFailure = 'block' })
}
$local.hooks | Add-Member -NotePropertyName PreToolUse -NotePropertyValue $pre -Force
Write-Utf8 $localPath ($local | ConvertTo-Json -Depth 20)

# 6. Desktop icon (INS-08); the app asks to confirm the folder (support article 14729294)
$icon = Join-Path $Bureaublad ($IcoonNaam + '.url')
[IO.File]::WriteAllText($icon, "[InternetShortcut]`r`nURL=claude://code/new?folder=" + [Uri]::EscapeDataString($Werkmap) + "`r`n", [Text.Encoding]::ASCII)

Write-Output ("Klaar. Klik op het icoon '" + $IcoonNaam + "' op je bureaublad.")
exit 0
