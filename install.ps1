# Install of the renovation assistant (trial: package assistent-basis only).
# Runs twice safely: a second run repairs and never touches CLAUDE.md or the user's data.
# Windows PowerShell 5.1 compatible; ASCII only. Messages to the user are Dutch.
param(
    [string]$Werkmap = (Join-Path $env:USERPROFILE 'Claude-Werkmap'),
    [string]$Catalogus = 'Berndvb/renovatie-assistent',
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
Write-Utf8 $settingsPath ($settings | ConvertTo-Json -Depth 20)

# 5b. Allow all PowerShell (Q1) and Claude's own edit tool in the work folder (Q4): without them Claude Code asks
# before every Excel/Word read, dossier read, note and Onthouden line. Our guard is then the only check for both.
# In the local file: an allow rule in the project file waits for the folder's trust.
$localPath = Join-Path $Werkmap '.claude\settings.local.json'
$local = [pscustomobject]@{}
if (Test-Path -LiteralPath $localPath) { $local = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json }
if (-not $local.permissions) { $local | Add-Member -NotePropertyName permissions -NotePropertyValue ([pscustomobject]@{}) -Force }
$allow = @($local.permissions.allow | Where-Object { $_ })
foreach ($rule in @('PowerShell', 'Edit(./**)')) { if ($allow -cnotcontains $rule) { $allow += $rule } }
$local.permissions | Add-Member -NotePropertyName allow -NotePropertyValue $allow -Force
Write-Utf8 $localPath ($local | ConvertTo-Json -Depth 20)

# 6. Desktop icon (INS-08); the app asks to confirm the folder (support article 14729294)
$icon = Join-Path $Bureaublad ($IcoonNaam + '.url')
[IO.File]::WriteAllText($icon, "[InternetShortcut]`r`nURL=claude://code/new?folder=" + [Uri]::EscapeDataString($Werkmap) + "`r`n", [Text.Encoding]::ASCII)

Write-Output ("Klaar. Klik op het icoon '" + $IcoonNaam + "' op je bureaublad.")
exit 0
