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
$installed = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json
$ours = @($installed.plugins.$plugin | Where-Object {
    $_.projectPath -is [string] -and [string]::Equals([IO.Path]::GetFullPath($_.projectPath).TrimEnd('\'), $full, [StringComparison]::OrdinalIgnoreCase) })
if (-not $ours) { Stop-Install 'Installatie mislukt: het pakket staat niet bij de geinstalleerde pakketten.' }
$reserve = Join-Path $full '.claude\reservebewaking.ps1'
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
if (-not $local.hooks) { $local | Add-Member -NotePropertyName hooks -NotePropertyValue ([pscustomobject]@{}) -Force }
# A second run replaces our entry and never adds it twice (INS-05); the user's own hooks stay.
$pre = @($local.hooks.PreToolUse | Where-Object { $_ -and -not (@($_.hooks) | Where-Object { @($_.args) -like '*\.claude\reservebewaking.ps1' }) })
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
