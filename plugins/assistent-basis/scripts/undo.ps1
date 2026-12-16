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
if (-not $settings.enabledPlugins.$plugin) { Stop-Undo 'Geen werkmap van de assistent gevonden.' }

# Right after the install the app still has the old PATH: then use the official install folder.
$claude = (Get-Command claude -ErrorAction SilentlyContinue).Source
if (-not $claude) {
    $fallback = Join-Path $env:USERPROFILE '.local\bin\claude.exe'
    if (Test-Path -LiteralPath $fallback) { $claude = $fallback }
}
if (-not $claude) { Stop-Undo 'De claude-opdracht is niet gevonden. Sluit de Claude-app, open hem opnieuw en probeer nog eens.' }

Push-Location -LiteralPath $Werkmap
try {
    $out = & $claude plugin uninstall $plugin --scope project 2>&1 | Out-String
    if ($LASTEXITCODE -ne 0) { Stop-Undo ('Verwijderen mislukt: ' + $out.Trim()) }
    $out = & $claude plugin marketplace remove renovatie-assistent --scope project 2>&1 | Out-String
    if ($LASTEXITCODE -ne 0) { Stop-Undo ('Verwijderen mislukt: ' + $out.Trim()) }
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
if (@($settings.PSObject.Properties).Count -eq 0) {
    Remove-Item -LiteralPath $settingsPath
    $folder = Split-Path -Parent $settingsPath
    if (-not (Get-ChildItem -LiteralPath $folder -Force)) { Remove-Item -LiteralPath $folder }
} else {
    [IO.File]::WriteAllText($settingsPath, ($settings | ConvertTo-Json -Depth 20), (New-Object Text.UTF8Encoding $false))
}
# Every desktop shortcut that opens this work folder goes, whatever name the install gave it.
$target = 'folder=' + [Uri]::EscapeDataString($Werkmap)
Get-ChildItem -LiteralPath $Bureaublad -Filter '*.url' -File -ErrorAction SilentlyContinue |
    Where-Object { [IO.File]::ReadAllText($_.FullName).IndexOf($target, [StringComparison]::OrdinalIgnoreCase) -ge 0 } |
    ForEach-Object { Remove-Item -LiteralPath $_.FullName }

Write-Output 'Verwijderd: de assistent, zijn catalogus, zijn instellingen en het icoon.'
Write-Output 'Bewaard: CLAUDE.md met je afspraken, en al je mappen en bestanden.'
exit 0
