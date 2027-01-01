# Install of the renovation assistant: always everything (INS-02, TASK-119): both plugins (assistent-basis and
# assistent-expertise), sqlite3.exe and an empty database. There is no choice to make.
# It writes no permission allow rules (TASK-119): the package guard allows what it judges safe. A second run removes
# the two allow rules that earlier installs wrote.
# Runs twice safely: a second run repairs, lists what it did, and never touches CLAUDE.md or the user's data.
# Windows PowerShell 5.1 compatible; ASCII only. Messages to the user are Dutch.
param(
    [string]$Werkmap = (Join-Path $env:USERPROFILE 'Claude-Werkmap'),
    [string]$Catalogus = 'bvb-inc/renovatie-assistent',
    [string]$Bureaublad = [Environment]::GetFolderPath('Desktop'),
    [string]$IcoonNaam = 'Renovatie-assistent'
)
$ErrorActionPreference = 'Stop'
# A closing backslash would escape the closing quote when the path is passed on to another PowerShell (self-test,
# database): drop it, but keep a drive root such as C:\ as it is.
function Get-TrimmedWerkmap([string]$path) {
    $root = [IO.Path]::GetPathRoot($path)
    $trimmed = $path.TrimEnd('\', '/')
    if ($trimmed.Length -lt $root.Length) { return $root }
    return $trimmed
}
# Fix round 2: a relative path or forward slashes become the full path first (from PowerShell's own folder), so the
# link walk below and every later step see the real folder.
$Werkmap = Get-TrimmedWerkmap $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Werkmap)
$plugin = 'assistent-basis@renovatie-assistent'
$pluginX = 'assistent-expertise@renovatie-assistent'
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
function Get-Sha256([string]$path) {
    $stream = [IO.File]::OpenRead($path)
    try { return -join ([Security.Cryptography.SHA256]::Create().ComputeHash($stream) | ForEach-Object { $_.ToString('x2') }) }
    finally { $stream.Dispose() }
}

# 0. A work folder that runs through a link (a junction, a symbolic link), before any change (TASK-119 fix round 1):
# the store script refuses such a folder, so the install would stop halfway at the database.
$walk = [IO.Path]::GetPathRoot($Werkmap).TrimEnd('\')
foreach ($part in @($Werkmap.Substring([IO.Path]::GetPathRoot($Werkmap).Length).Split('\', [StringSplitOptions]::RemoveEmptyEntries))) {
    $walk = $walk + '\' + $part
    if (-not (Test-Path -LiteralPath $walk)) { break }
    if ((Get-Item -LiteralPath $walk -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) {
        Stop-Install "De werkmap '$Werkmap' loopt via een koppeling naar een andere map. Kies een gewone map; er is niets veranderd."
    }
}

# 1. Room and internet, before any change (INS-09). The tests set the free space (ASSISTENT_VRIJ, bytes) and the
# internet probe (ASSISTENT_INTERNETPROEF), and give sqlite3's zip as a local file (ASSISTENT_SQLITE3_ZIP).
$free = (New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($Werkmap))).AvailableFreeSpace
if ($env:ASSISTENT_VRIJ) { $free = [long]$env:ASSISTENT_VRIJ }
if ($free -lt 1GB) { Stop-Install ("Te weinig ruimte: {0:N1} GB vrij, 1 GB nodig." -f ($free / 1GB)) }
# Reading what an earlier install left changes nothing. An older install with utilities only gets expertise (INS-11).
$settingsPath = Join-Path $Werkmap '.claude\settings.json'
$hadExpertise = $false; $wasOn = $false; $wasOnX = $false
# A second run (INS-05) lists what it repaired: what was missing or changed and is now back. It is a second run only
# when our own module is in the work folder's settings; a settings file of the user's own does not count.
$repairRun = $false
$done = New-Object Collections.ArrayList
function Add-Done([string]$what) { if (-not $done.Contains($what)) { [void]$done.Add($what) } }
if (Test-Path -LiteralPath $settingsPath) {
    try { $old = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json } catch { $old = $null }
    if ($old -and $old.enabledPlugins) {
        $repairRun = [bool]$old.enabledPlugins.PSObject.Properties[$plugin]
        $hadExpertise = [bool]$old.enabledPlugins.PSObject.Properties[$pluginX]
        $wasOn = $old.enabledPlugins.$plugin -eq $true
        $wasOnX = $old.enabledPlugins.$pluginX -eq $true
    }
}
$config = $env:CLAUDE_CONFIG_DIR
if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
# True when the expertise module installed for this work folder pins exactly the sqlite3.exe that is there: then
# nothing needs a download. Only reads; a folder written in another form is not found and counts as false.
function Test-SoundSqlite {
    try {
        $list = [IO.File]::ReadAllText((Join-Path $config 'plugins\installed_plugins.json')) | ConvertFrom-Json
        $full = [IO.Path]::GetFullPath($Werkmap).TrimEnd('\')
        $entry = @(@($list.plugins.$pluginX) | Where-Object { $_ -and $_.projectPath -is [string] -and $_.installPath -is [string] -and
            [string]::Equals([IO.Path]::GetFullPath($_.projectPath).TrimEnd('\'), $full, [StringComparison]::OrdinalIgnoreCase) })
        if (-not $entry) { return $false }
        $pin = [IO.File]::ReadAllText((Join-Path $entry[0].installPath 'sqlite3.json')) | ConvertFrom-Json
        $exe = Join-Path $Werkmap ('.claude\' + $pin.exe)
        return (Test-Path -LiteralPath $exe) -and (Get-Sha256 $exe) -eq $pin.exe_sha256
    } catch { return $false }
}
$probe = 'https://github.com'
if ($env:ASSISTENT_INTERNETPROEF) { $probe = $env:ASSISTENT_INTERNETPROEF }
# The install downloads sqlite3.exe from its official site (INS-06), so it needs internet also with a local catalogue,
# unless a repair finds the pinned sqlite3.exe already in place.
if ($Catalogus -match '^[\w.-]+/[\w.-]+$' -or (-not $env:ASSISTENT_SQLITE3_ZIP -and -not ($hadExpertise -and (Test-SoundSqlite)))) {
    try { Invoke-WebRequest -Uri $probe -Method Head -UseBasicParsing -TimeoutSec 15 | Out-Null }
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
if (-not (Test-Path -LiteralPath (Join-Path $Werkmap '_te_verwijderen'))) { Add-Done 'map _te_verwijderen' }
New-Item -ItemType Directory -Force -Path $Werkmap, (Join-Path $Werkmap '_te_verwijderen') | Out-Null
$memory = Join-Path $Werkmap 'CLAUDE.md'
if (-not (Test-Path -LiteralPath $memory)) {
    Add-Done 'CLAUDE.md'
    # LRN-06: both headings from the start; Claude puts a line under one of them (rule 12).
    Write-Utf8 $memory ("# Afspraken`r`n`r`nClaude zet hier een regel met de datum als je " + [char]0x201C + 'Onthouden?' + [char]0x201D + " beantwoordt.`r`n`r`n## Algemeen`r`n`r`n## Per firma`r`n")
}

# 4. Catalogue and package, for this work folder only (INS-04)
Push-Location -LiteralPath $Werkmap
try {
    Invoke-Claude @('plugin', 'marketplace', 'add', $Catalogus, '--scope', 'project')
    Invoke-Claude @('plugin', 'install', $plugin, '--scope', 'project')
    Invoke-Claude @('plugin', 'install', $pluginX, '--scope', 'project')
} finally { Pop-Location }

# 5. Update switch on, Claude Code's own memory off (INS-04)
$settings = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
$entry = $settings.extraKnownMarketplaces.'renovatie-assistent'
if (-not $entry) { Stop-Install 'Installatie mislukt: de catalogus staat niet in de instellingen.' }
$entry | Add-Member -NotePropertyName autoUpdate -NotePropertyValue $true -Force
$settings | Add-Member -NotePropertyName autoMemoryEnabled -NotePropertyValue $false -Force
# A second run switches the package on again if it was switched off (INS-05).
$settings.enabledPlugins | Add-Member -NotePropertyName $plugin -NotePropertyValue $true -Force
$settings.enabledPlugins | Add-Member -NotePropertyName $pluginX -NotePropertyValue $true -Force
if (-not $wasOn) { Add-Done 'module utilities aangezet' }
if (-not $hadExpertise) { Add-Done 'module expertise toegevoegd' }
elseif (-not $wasOnX) { Add-Done 'module expertise aangezet' }
Write-Utf8 $settingsPath ($settings | ConvertTo-Json -Depth 20)

# 5b. The reserve guard (GRD-13): a copy in the work folder, outside the package. If the package is ever switched off
# or removed, its guard stops; then the reserve guard asks before each PowerShell call and edit, also where an allow
# rule of an older install or a permission mode would let it run unasked.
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
# The entries of one of our modules installed for this work folder.
function Get-Ours([string]$name) {
    if (-not ($installed -and $installed.plugins)) { return @() }
    return @(@($installed.plugins.PSObject.Properties | Where-Object { $_.Name -ceq $name } | ForEach-Object { @($_.Value) }) |
        Where-Object { $_.projectPath -is [string] -and $_.installPath -is [string] -and (Test-SameFolder $_.projectPath) })
}
$ours = @(Get-Ours $plugin)
if (-not $ours) { Stop-Install 'Installatie mislukt: het pakket staat niet bij de geinstalleerde pakketten.' }
# The copy is named by the folder as Claude Code knows it, which is also the folder the reserve guard compares.
$reserve = Join-Path ([IO.Path]::GetFullPath($ours[0].projectPath).TrimEnd('\')) '.claude\reservebewaking.ps1'
$reserveSource = Join-Path $ours[0].installPath 'hooks\reservebewaking.ps1'
if (-not (Test-Path -LiteralPath $reserve) -or (Get-Sha256 $reserve) -ne (Get-Sha256 $reserveSource)) { Add-Done 'reservebewaking' }
Copy-Item -LiteralPath $reserveSource -Destination $reserve -Force

# 5c. No allow rules (TASK-119): Claude in the app refused to run an install that loosens its own permissions. The
# package guard allows each PowerShell call and file edit it judges safe. The two rules of older installs (all
# PowerShell, Q1; Edit(./**), Q4) go here, as in undo; rules the user added himself stay. The reserve guard is
# registered in the local file; a guard that fails blocks the call (GRD-06).
$localPath = Join-Path $Werkmap '.claude\settings.local.json'
$local = [pscustomobject]@{}
if (Test-Path -LiteralPath $localPath) { $local = [IO.File]::ReadAllText($localPath) | ConvertFrom-Json }
if ($local.permissions -and $local.permissions.allow) {
    $allow = @($local.permissions.allow | Where-Object { $_ })
    $kept = @($allow | Where-Object { $_ -cne 'PowerShell' -and $_ -cne 'Edit(./**)' })
    if ($kept.Count -ne $allow.Count) { Add-Done 'oude toelatingsregels verwijderd' }
    if ($kept.Count) { $local.permissions.allow = $kept } else { $local.permissions.PSObject.Properties.Remove('allow') }
    if (@($local.permissions.PSObject.Properties).Count -eq 0) { $local.PSObject.Properties.Remove('permissions') }
}
# A switch-off of the package in the local file would win over the project file: a second run removes it (INS-05).
if ($local.enabledPlugins) {
    foreach ($p in @($local.enabledPlugins.PSObject.Properties | Where-Object { $_.Name -ceq $plugin -or $_.Name -ceq $pluginX })) {
        $local.enabledPlugins.PSObject.Properties.Remove($p.Name)
        if ($p.Name -ceq $plugin) { Add-Done 'module utilities aangezet' } else { Add-Done 'module expertise aangezet' }
    }
    if (@($local.enabledPlugins.PSObject.Properties).Count -eq 0) { $local.PSObject.Properties.Remove('enabledPlugins') }
}
if (-not $local.hooks) { $local | Add-Member -NotePropertyName hooks -NotePropertyValue ([pscustomobject]@{}) -Force }
# A second run replaces our hook and never adds it twice (INS-05). Only our own hook object goes, found by its exact
# path; the user's hooks stay, also in the same group, and so does another work folder's entry.
$pre = @(); $found = $false
foreach ($group in @($local.hooks.PreToolUse | Where-Object { $_ })) {
    $all = @($group.hooks)
    $rest = @($all | Where-Object { -not (@($_.args) | Where-Object { [string]::Equals([string]$_, $reserve, [StringComparison]::OrdinalIgnoreCase) }) })
    if ($rest.Count -eq $all.Count) { $pre += $group; continue }
    $found = $true
    if ($rest.Count) { $group.hooks = $rest; $pre += $group }
}
if (-not $found) { Add-Done 'reservebewaking' }
$pre += [pscustomobject]@{
    matcher = 'PowerShell|Edit|Write|MultiEdit|NotebookEdit'
    hooks = @([pscustomobject]@{ type = 'command'; command = 'powershell'
        args = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $reserve); onFailure = 'block' })
}
$local.hooks | Add-Member -NotePropertyName PreToolUse -NotePropertyValue $pre -Force
Write-Utf8 $localPath ($local | ConvertTo-Json -Depth 20)

# 5d. Expertise (INS-06): the official sqlite3.exe and an empty database. The exe sits in the work folder's .claude,
# outside the package: each package version gets a folder of its own, so a copy inside it would be gone after every
# update. Its pin is the package's own sqlite3.json, the one assistent.ps1 checks at every call. A download with
# another fingerprint is never placed; it stops with one line and leaves nothing: no exe, no database, no download,
# and the expertise module is taken away again when this run added it.
$oursX = @(Get-Ours $pluginX)
if (-not $oursX) { Stop-Install 'Installatie mislukt: de module expertise staat niet bij de geinstalleerde pakketten.' }
try { $pin = [IO.File]::ReadAllText((Join-Path $oursX[0].installPath 'sqlite3.json')) | ConvertFrom-Json }
catch { Stop-Install 'Installatie mislukt: sqlite3.json van de module expertise is niet te lezen.' }
$sqlite = Join-Path $Werkmap ('.claude\' + $pin.exe)
# A file that cannot be read (held open by another program) counts as not the pinned one.
$sound = $false
try { $sound = (Test-Path -LiteralPath $sqlite) -and (Get-Sha256 $sqlite) -eq $pin.exe_sha256 } catch { }
if (-not $sound) {
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('ra-sqlite-' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    # The step that was running when it stopped, and why: a download, the fingerprint, or placing the exe.
    $state = 'download'; $reason = ''
    try {
        $zip = Join-Path $tmp 'sqlite.zip'
        if ($env:ASSISTENT_SQLITE3_ZIP) { Copy-Item -LiteralPath $env:ASSISTENT_SQLITE3_ZIP -Destination $zip }
        else {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            # Windows PowerShell 5.1 slows a download down a lot while it draws its progress bar.
            $ProgressPreference = 'SilentlyContinue'
            Invoke-WebRequest -Uri $pin.url -OutFile $zip -UseBasicParsing -TimeoutSec 300
        }
        $state = 'plaatsen'
        if ((Get-Sha256 $zip) -ne $pin.zip_sha256) { $state = 'vingerafdruk' }
        else {
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $archive = [IO.Compression.ZipFile]::OpenRead($zip)
            try {
                $item = @($archive.Entries | Where-Object { $_.FullName -ceq $pin.exe })
                if ($item.Count -eq 1) { [IO.Compression.ZipFileExtensions]::ExtractToFile($item[0], (Join-Path $tmp $pin.exe)) }
            } finally { $archive.Dispose() }
            $exe = Join-Path $tmp $pin.exe
            if (-not ((Test-Path -LiteralPath $exe) -and (Get-Sha256 $exe) -eq $pin.exe_sha256)) { $state = 'vingerafdruk' }
            else {
                Move-Item -LiteralPath $exe -Destination $sqlite -Force
                $state = 'klaar'; Add-Done 'sqlite3.exe'
            }
        }
    } catch { $reason = ($_.Exception.Message -replace '\s+', ' ').Trim() }
    finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    if ($state -ne 'klaar') {
        if (-not $hadExpertise) {
            Push-Location -LiteralPath $Werkmap
            try { Invoke-Claude @('plugin', 'uninstall', $pluginX, '--scope', 'project') } finally { Pop-Location }
        }
        $added = 'Expertise is niet toegevoegd'
        if ($hadExpertise) { $added = 'Expertise heeft nog geen werkende sqlite3.exe' }
        if ($state -eq 'download') { Stop-Install "sqlite3.exe kon ik niet downloaden ($reason). $added; probeer later opnieuw." }
        if ($state -eq 'plaatsen') { Stop-Install "sqlite3.exe kon ik niet plaatsen ($reason). $added; sluit andere programma's en probeer opnieuw." }
        Stop-Install "sqlite3.exe klopt niet (vingerafdruk). $added; er is niets geplaatst."
    }
}
# The database only when it is missing: an existing one is never touched (INS-05, INS-11).
if (-not (Test-Path -LiteralPath (Join-Path $Werkmap 'assistent.db'))) {
    $saved = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { $out = & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $oursX[0].installPath 'scripts\assistent.ps1') aanmaken -Werkmap $Werkmap 2>&1 | Out-String }
    finally { $ErrorActionPreference = $saved }
    if ($LASTEXITCODE -ne 0) { Stop-Install ('Installatie mislukt bij de database: ' + $out.Trim()) }
    Add-Done 'database'
}

# 6. Desktop icon (INS-08); the app asks to confirm the folder (support article 14729294)
$icon = Join-Path $Bureaublad ($IcoonNaam + '.url')
$iconText = "[InternetShortcut]`r`nURL=claude://code/new?folder=" + [Uri]::EscapeDataString($Werkmap) + "`r`n"
if (-not (Test-Path -LiteralPath $icon) -or [IO.File]::ReadAllText($icon) -cne $iconText) { Add-Done 'icoon' }
[IO.File]::WriteAllText($icon, $iconText, [Text.Encoding]::ASCII)

if ($repairRun) {
    if ($done.Count) { Write-Output ('Hersteld: ' + ($done -join ', ') + '.') }
    else { Write-Output 'Niets hersteld: alles was in orde.' }
}

# 7. Self-test (INS-10): the installed pieces each answer once, as they will in a session. Silent when all pass; the
# first failure is one line to send on, and the install ends without Klaar, so it is not complete.
function Invoke-Check([string]$file, [string[]]$arguments, [string]$stdin) {
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', ((@('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $file) + $arguments |
        ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.EnvironmentVariables['CLAUDE_PROJECT_DIR'] = $Werkmap
    $p = [Diagnostics.Process]::Start($psi)
    $errTask = $p.StandardError.ReadToEndAsync()
    $p.StandardInput.Write($stdin); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    return @{ code = $p.ExitCode; out = ($out + $errTask.Result).Trim() }
}
function Get-FailedCheck {
    $s = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
    if ($s.enabledPlugins.$plugin -ne $true -or $s.autoMemoryEnabled -ne $false -or $s.enabledPlugins.$pluginX -ne $true) {
        return @('instellingen', 'een module staat uit of het eigen geheugen staat aan')
    }
    if (-not (Test-Path -LiteralPath $memory)) { return @('afspraken', 'CLAUDE.md ontbreekt') }
    if ((Get-Sha256 $reserve) -ne (Get-Sha256 $reserveSource)) { return @('reservebewaking', 'de kopie wijkt af van het pakket') }
    # The guard must ask before a delete.
    $call = '{"session_id":"zelftest","hook_event_name":"PreToolUse","tool_name":"PowerShell","tool_input":{"command":"Remove-Item proef.txt"}}'
    $r = Invoke-Check (Join-Path $ours[0].installPath 'hooks\guard.ps1') @() $call
    if ($r.out -notmatch '"ask"') { return @('bewaking', ('de bewaking vroeg niets bij verwijderen: ' + $r.out)) }
    # TASK-119: with no allow rules, the guard must allow a safe read, or every read would ask.
    $call = '{"session_id":"zelftest","hook_event_name":"PreToolUse","tool_name":"PowerShell","tool_input":{"command":"Get-Date"}}'
    $r = Invoke-Check (Join-Path $ours[0].installPath 'hooks\guard.ps1') @() $call
    if ($r.out -notmatch '"allow"') { return @('bewaking', ('de bewaking liet een veilige leesactie niet door: ' + $r.out)) }
    # A search: the script, sqlite3.exe and the database answer together. It changes no data; like every verb it
    # may first upgrade a database in an older layout, in one transaction and without data loss (DB-11, 20 Dec).
    $r = Invoke-Check (Join-Path $oursX[0].installPath 'scripts\assistent.ps1') @('zoek', '-Soort', 'klant', '-Naam', 'zelftest', '-Werkmap', $Werkmap) ''
    if ($r.code -ne 0) { return @('database', $r.out) }
    return $null
}
$failed = Get-FailedCheck
if ($failed) { Stop-Install ('Controle ' + $failed[0] + ' mislukt. Stuur deze regel naar wie je de installatielink stuurde: ' + ($failed[1] -replace '\s+', ' ')) }

# 8. Outlook (INS-07): the steps to connect it, until one run with expertise ended with Klaar. A mark in the work
# folder's .claude says that run happened, so a first install that stopped halfway shows them at the rerun. Claude
# shows them and then runs one search (install page request); when that fails it says the Archivaris works without
# inbox and goes on.
$outlookMark = Join-Path $Werkmap '.claude\outlook-stappen-getoond'
if (-not (Test-Path -LiteralPath $outlookMark)) {
    Write-Output ('Outlook koppelen: open in de Claude-app Instellingen > Connectors, kies Microsoft 365 en klik op Verbinden. ' +
        'Meld je aan met je werkaccount en sta de toegang toe.')
}

Write-Output ("Klaar. Klik op het icoon '" + $IcoonNaam + "' op je bureaublad.")
if (-not (Test-Path -LiteralPath $outlookMark)) { [IO.File]::WriteAllText($outlookMark, '') }
exit 0
