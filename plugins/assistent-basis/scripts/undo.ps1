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

# A text as one argument of a PowerShell command line that reads back exactly, whatever a folder is named: plain
# ASCII in single quotes (each ' doubled), every other letter as [char]0xNNNN, joined with +. A curly quote (U+2018 to
# U+201B) is never put inside the quotes, where Windows PowerShell 5.1 can read it as a straight one, and the line
# stays ASCII, so no code page can change it. The same function is in assistent.ps1 (each plugin has its own folder).
function ConvertTo-Quoted([string]$text) {
    $parts = @(); $plain = ''
    foreach ($c in $text.ToCharArray()) {
        if ([int]$c -ge 32 -and [int]$c -le 126) { $plain += $c; continue }
        if ($plain -or -not $parts) { $parts += "'" + $plain.Replace("'", "''") + "'" }
        $plain = ''
        $parts += '[char]0x' + ([int]$c).ToString('X4')
    }
    if ($plain -or -not $parts) { $parts += "'" + $plain.Replace("'", "''") + "'" }
    if ($parts.Count -eq 1) { return $parts[0] }
    return '(' + ($parts -join ' + ') + ')'
}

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
    Write-Output ("Er is niets veranderd. Na ja: powershell -NoProfile -ExecutionPolicy Bypass -File " + (ConvertTo-Quoted $PSCommandPath) +
        " -Werkmap " + (ConvertTo-Quoted $Werkmap) + " -Wat <keuze> -Ja")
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
# True while Claude Code lists a module as installed for this work folder (also when written through a link or a
# short name: a test file made here shows up there). A list that cannot be read counts as listed, so undo stops.
function Test-Listed([string]$name) {
    $config = $env:CLAUDE_CONFIG_DIR
    if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
    $path = Join-Path $config 'plugins\installed_plugins.json'
    if (-not (Test-Path -LiteralPath $path)) { return $false }
    try { $list = [IO.File]::ReadAllText($path) | ConvertFrom-Json } catch { return $true }
    $mine = [IO.Path]::GetFullPath($Werkmap).TrimEnd('\')
    foreach ($entry in @($list.plugins.$name | Where-Object { $_ })) {
        if ($entry.projectPath -isnot [string]) { continue }
        if ([string]::Equals([IO.Path]::GetFullPath($entry.projectPath).TrimEnd('\'), $mine, [StringComparison]::OrdinalIgnoreCase)) { return $true }
        $probeName = 'ra-proef-' + [Guid]::NewGuid().ToString('N')
        $probe = Join-Path $mine ('.claude\' + $probeName)
        try {
            [IO.File]::WriteAllText($probe, '')
            if ([IO.File]::Exists((Join-Path $entry.projectPath ('.claude\' + $probeName)))) { return $true }
        } catch { return $true } finally { if ([IO.File]::Exists($probe)) { [IO.File]::Delete($probe) } }
    }
    return $false
}
# An uninstall that fails for a module Claude Code no longer lists for this folder counts as done, so undo never
# gets stuck on a module that is already gone.
function Remove-Module([string]$name) {
    $saved = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { $out = & $claude plugin uninstall $name --scope project 2>&1 | Out-String } finally { $ErrorActionPreference = $saved }
    if ($LASTEXITCODE -ne 0 -and (Test-Listed $name)) { Stop-Undo ('Verwijderen mislukt: ' + $out.Trim()) }
}
Push-Location -LiteralPath $Werkmap
try {
    # Expertise needs utilities, so it goes first. sqlite3.exe and the Outlook mark go only after the module is gone
    # (UND-03); the database stays.
    if ($hasExpertise) {
        Remove-Module $pluginX
        foreach ($name in @('sqlite3.exe', 'outlook-stappen-getoond')) {
            $file = Join-Path $Werkmap ('.claude\' + $name)
            if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file }
        }
    }
    if ($Wat -eq 'alles') {
        Remove-Module $plugin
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
