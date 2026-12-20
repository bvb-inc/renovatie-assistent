# Undo of the renovation assistant (UND-01 to UND-03). Without -Ja it only offers the choices and lists what goes and
# what stays; it changes nothing. With -Wat expertise -Ja the expertise module and sqlite3.exe go; with -Wat alles -Ja
# our modules, our catalogue, our settings lines, sqlite3.exe and the icon go. It always keeps CLAUDE.md, the database,
# the copies and the Excel files. Claude runs it with -Ja only after the user's "ja" (rules, line 14).
# Windows PowerShell 5.1 compatible; ASCII only. Messages to the user are Dutch.
param(
    [string]$Werkmap = (Get-Location).Path,
    [string]$Bureaublad = [Environment]::GetFolderPath('Desktop'),
    [string]$Wat = '',
    [switch]$Ja
)
$ErrorActionPreference = 'Stop'
$plugin = 'assistent-basis@renovatie-assistent'
$pluginX = 'assistent-expertise@renovatie-assistent'
$settingsPath = Join-Path $Werkmap '.claude\settings.json'
function Stop-Undo([string]$message) { Write-Output $message; exit 1 }
if (-not (Test-Path -LiteralPath $settingsPath)) { Stop-Undo 'Geen werkmap van de assistent gevonden.' }
$settings = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
# A switched-off package (false) is still ours: its allow rules must go too (GRD-13).
if (-not ($settings.enabledPlugins -and $settings.enabledPlugins.PSObject.Properties[$plugin])) { Stop-Undo 'Geen werkmap van de assistent gevonden.' }
$hasExpertise = [bool]$settings.enabledPlugins.PSObject.Properties[$pluginX]

# UND-01, UND-02: the choices and, for each, what goes and what stays. Nothing changes without -Ja.
$keep = 'CLAUDE.md met je afspraken, de database, de kopieen, de Excel-bestanden en al je andere mappen en bestanden'
$goAll = 'de modules, hun catalogus, de toelatingsregels, de reservebewaking, de instellingen van de assistent, het icoon'
if ($hasExpertise) { $goAll += ' en sqlite3.exe' }
if (-not $Ja) {
    if ($hasExpertise) {
        Write-Output 'Kies wat weg mag: expertise of alles.'
        Write-Output 'Bij expertise gaat weg: de module expertise en sqlite3.exe.'
        Write-Output "Bij expertise blijft: de module utilities, $keep."
    } else {
        Write-Output 'Kies: alles.'
    }
    Write-Output "Bij alles gaat weg: $goAll."
    Write-Output "Bij alles blijft: $keep."
    Write-Output ("Er is niets veranderd. Na ja: powershell -NoProfile -ExecutionPolicy Bypass -File '" + $PSCommandPath +
        "' -Werkmap '" + $Werkmap + "' -Wat <keuze> -Ja")
    exit 0
}
if (@('expertise', 'alles') -notcontains $Wat) { Stop-Undo 'Kies wat weg mag met -Wat expertise of -Wat alles. Er is niets veranderd.' }
if ($Wat -eq 'expertise' -and -not $hasExpertise) { Stop-Undo 'De module expertise staat niet in deze werkmap. Er is niets veranderd.' }

function Save-Settings($object, [string]$path) {
    if (@($object.PSObject.Properties).Count -eq 0) { Remove-Item -LiteralPath $path }
    else { [IO.File]::WriteAllText($path, ($object | ConvertTo-Json -Depth 20), (New-Object Text.UTF8Encoding $false)) }
}
# True when a path is this work folder's reserve guard copy: the same text, or a test file made in this .claude folder
# shows up next to it (a link or a short 8.3 name).
function Test-OurReserve([string]$path) {
    if ($path -notlike '*\.claude\reservebewaking.ps1') { return $false }
    $mine = [IO.Path]::GetFullPath((Join-Path $Werkmap '.claude\reservebewaking.ps1'))
    if ([string]::Equals([IO.Path]::GetFullPath($path), $mine, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    $name = 'ra-proef-' + [Guid]::NewGuid().ToString('N')
    $probe = Join-Path (Split-Path -Parent $mine) $name
    try {
        [IO.File]::WriteAllText($probe, '')
        return [IO.File]::Exists((Join-Path (Split-Path -Parent $path) $name))
    } catch { return $false } finally { if ([IO.File]::Exists($probe)) { [IO.File]::Delete($probe) } }
}
$localPath = Join-Path $Werkmap '.claude\settings.local.json'
if ($Wat -eq 'alles' -and (Test-Path -LiteralPath $localPath)) {
    # First the install's allow rules go, before the packages and their guard: if a later step fails, PowerShell and
    # edits are never allowed without the guard (Q4 review). Rules the user added himself (also "don't ask again") stay.
    $local = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    if ($local.permissions) {
        $allow = @($local.permissions.allow | Where-Object { $_ -and $_ -cne 'PowerShell' -and $_ -cne 'Edit(./**)' })
        if ($allow.Count) { $local.permissions.allow = $allow } else { $local.permissions.PSObject.Properties.Remove('allow') }
        if (@($local.permissions.PSObject.Properties).Count -eq 0) { $local.PSObject.Properties.Remove('permissions') }
    }
    # The reserve guard (GRD-13) goes in the same write: with the allow rules gone, nothing needs it any more. Only our
    # own hook object goes: its path is this work folder's copy (also when written through a link or a short name).
    # The user's hooks stay, also in the same group, and so does another work folder's entry.
    if ($local.hooks -and $local.hooks.PreToolUse) {
        $pre = @()
        foreach ($group in @($local.hooks.PreToolUse | Where-Object { $_ })) {
            $all = @($group.hooks)
            $rest = @($all | Where-Object { -not (@($_.args) | Where-Object { Test-OurReserve ([string]$_) }) })
            if ($rest.Count -eq $all.Count) { $pre += $group; continue }
            if ($rest.Count) { $group.hooks = $rest; $pre += $group }
        }
        if ($pre.Count) { $local.hooks.PreToolUse = $pre } else { $local.hooks.PSObject.Properties.Remove('PreToolUse') }
        if (@($local.hooks.PSObject.Properties).Count -eq 0) { $local.PSObject.Properties.Remove('hooks') }
    }
    Save-Settings $local $localPath
}
if ($Wat -eq 'alles') {
    # Then the copy and the start hook's session marks.
    $reserve = Join-Path $Werkmap '.claude\reservebewaking.ps1'
    if (Test-Path -LiteralPath $reserve) { Remove-Item -LiteralPath $reserve }
    $marks = Join-Path $Werkmap '.claude\bewaking-sessies'
    if (Test-Path -LiteralPath $marks) { Remove-Item -LiteralPath $marks -Recurse }
}
# sqlite3.exe goes with the expertise module (UND-03); the database stays.
$sqlite = Join-Path $Werkmap '.claude\sqlite3.exe'
if (Test-Path -LiteralPath $sqlite) { Remove-Item -LiteralPath $sqlite }

# Right after the install the app still has the old PATH: then use the official install folder.
$claude = (Get-Command claude -ErrorAction SilentlyContinue).Source
if (-not $claude) {
    $fallback = Join-Path $env:USERPROFILE '.local\bin\claude.exe'
    if (Test-Path -LiteralPath $fallback) { $claude = $fallback }
}
if (-not $claude) { Stop-Undo 'De claude-opdracht is niet gevonden. Sluit de Claude-app, open hem opnieuw en probeer nog eens.' }

# Text on stderr must not stop the script (Windows PowerShell 5.1 throws on it under 'Stop'); the exit code decides.
function Invoke-Claude([string[]]$arguments) {
    $saved = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { $out = & $claude @arguments 2>&1 | Out-String } finally { $ErrorActionPreference = $saved }
    if ($LASTEXITCODE -ne 0) { Stop-Undo ('Verwijderen mislukt: ' + $out.Trim()) }
}
Push-Location -LiteralPath $Werkmap
try {
    # Expertise needs utilities, so it goes first.
    if ($hasExpertise) { Invoke-Claude @('plugin', 'uninstall', $pluginX, '--scope', 'project') }
    if ($Wat -eq 'alles') {
        Invoke-Claude @('plugin', 'uninstall', $plugin, '--scope', 'project')
        Invoke-Claude @('plugin', 'marketplace', 'remove', 'renovatie-assistent', '--scope', 'project')
    }
} finally { Pop-Location }

# Our settings lines go; a settings file with nothing left goes too, so .claude\ is as before the install.
$settings = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
$names = @($pluginX)
if ($Wat -eq 'alles') {
    $names += @($plugin, 'renovatie-assistent')
    $settings.PSObject.Properties.Remove('autoMemoryEnabled')
}
foreach ($group in @('extraKnownMarketplaces', 'enabledPlugins')) {
    $value = $settings.$group
    if ($value) {
        foreach ($name in $names) { $value.PSObject.Properties.Remove($name) }
        if (@($value.PSObject.Properties).Count -eq 0) { $settings.PSObject.Properties.Remove($group) }
    }
}
Save-Settings $settings $settingsPath
# A switch-off of expertise in the local file is ours too.
if (Test-Path -LiteralPath $localPath) {
    $local = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json
    if ($local.enabledPlugins -and $local.enabledPlugins.PSObject.Properties[$pluginX]) {
        $local.enabledPlugins.PSObject.Properties.Remove($pluginX)
        if (@($local.enabledPlugins.PSObject.Properties).Count -eq 0) { $local.PSObject.Properties.Remove('enabledPlugins') }
        Save-Settings $local $localPath
    }
}
if ($Wat -eq 'expertise') {
    Write-Output 'Verwijderd: de module expertise en sqlite3.exe.'
    Write-Output "Bewaard: de module utilities, $keep."
    exit 0
}
$folder = Split-Path -Parent $settingsPath
if (-not (Get-ChildItem -LiteralPath $folder -Force)) { Remove-Item -LiteralPath $folder }
# Every desktop shortcut whose URL line opens exactly this work folder goes, whatever its name.
# A shortcut that cannot be read is left alone, so it can never stop the undo halfway.
$urlLine = '(?im)^URL=claude://code/new\?folder=' + [regex]::Escape([Uri]::EscapeDataString($Werkmap)) + '\s*$'
$removed = 0
foreach ($file in @(Get-ChildItem -LiteralPath $Bureaublad -Filter '*.url' -File -ErrorAction SilentlyContinue)) {
    try {
        if ([IO.File]::ReadAllText($file.FullName) -match $urlLine) { Remove-Item -LiteralPath $file.FullName; $removed++ }
    } catch { continue }
}

if ($removed -gt 0) { Write-Output 'Verwijderd: de assistent, zijn catalogus, zijn instellingen en het icoon.' }
else { Write-Output 'Verwijderd: de assistent, zijn catalogus en zijn instellingen. Er stond geen icoon op het bureaublad.' }
Write-Output "Bewaard: $keep."
exit 0
