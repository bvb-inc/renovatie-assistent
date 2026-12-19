# Undo of the renovation assistant (UND-03): removes our package, our catalogue, our settings lines and the icon.
# Keeps CLAUDE.md and all data. Claude runs it only after the user's "ja" (rules, line 14).
# Windows PowerShell 5.1 compatible; ASCII only. Messages to the user are Dutch.
param(
    [string]$Werkmap = (Get-Location).Path,
    [string]$Bureaublad = [Environment]::GetFolderPath('Desktop')
)
$ErrorActionPreference = 'Stop'
$plugin = 'assistent-basis@renovatie-assistent'
$settingsPath = Join-Path $Werkmap '.claude\settings.json'
function Stop-Undo([string]$message) { Write-Output $message; exit 1 }
if (-not (Test-Path -LiteralPath $settingsPath)) { Stop-Undo 'Geen werkmap van de assistent gevonden.' }
$settings = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
# A switched-off package (false) is still ours: its allow rules must go too (GRD-13).
if (-not ($settings.enabledPlugins -and $settings.enabledPlugins.PSObject.Properties[$plugin])) { Stop-Undo 'Geen werkmap van de assistent gevonden.' }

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
# First the install's allow rules go, before the package and its guard: if a later step fails, PowerShell and edits
# are never allowed without the guard (Q4 review). Rules the user added himself (also "don't ask again") stay.
$localPath = Join-Path $Werkmap '.claude\settings.local.json'
if (Test-Path -LiteralPath $localPath) {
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
# Then the copy and the start hook's session marks.
$reserve = Join-Path $Werkmap '.claude\reservebewaking.ps1'
if (Test-Path -LiteralPath $reserve) { Remove-Item -LiteralPath $reserve }
$marks = Join-Path $Werkmap '.claude\bewaking-sessies'
if (Test-Path -LiteralPath $marks) { Remove-Item -LiteralPath $marks -Recurse }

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
    Invoke-Claude @('plugin', 'uninstall', $plugin, '--scope', 'project')
    Invoke-Claude @('plugin', 'marketplace', 'remove', 'renovatie-assistent', '--scope', 'project')
} finally { Pop-Location }

# Our settings lines go; a settings file with nothing left goes too, so .claude\ is as before the install.
$settings = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
foreach ($name in @('autoMemoryEnabled')) { $settings.PSObject.Properties.Remove($name) }
foreach ($group in @('extraKnownMarketplaces', 'enabledPlugins')) {
    $value = $settings.$group
    if ($value) {
        $value.PSObject.Properties.Remove('renovatie-assistent')
        $value.PSObject.Properties.Remove($plugin)
        if (@($value.PSObject.Properties).Count -eq 0) { $settings.PSObject.Properties.Remove($group) }
    }
}
Save-Settings $settings $settingsPath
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
Write-Output 'Bewaard: CLAUDE.md met je afspraken, en al je mappen en bestanden.'
exit 0
