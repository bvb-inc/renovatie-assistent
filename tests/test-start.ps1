# Tests start.ps1 (TRY-01): the start hook prints the rules as plain text for Claude's context.
param([string]$Hook = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\hooks\start.ps1'))
$pluginRoot = (Resolve-Path (Join-Path $PSScriptRoot '..\plugins\assistent-basis')).Path
$json = '{"hook_event_name":"SessionStart","source":"startup","session_id":"t1"}'
$psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Hook`""
$psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
$psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
$p = [Diagnostics.Process]::Start($psi)
$p.StandardInput.Write($json); $p.StandardInput.Close()
$out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
$checks = @(
    @{ n='exit code 0';              ok=($p.ExitCode -eq 0) }
    @{ n='holds the proefcode';      ok=($out -match 'Proefcode: [A-Z]+-\d+') }
    @{ n='holds the rules title';    ok=($out -match 'Werkregels') }
    @{ n='Dutch letters intact';     ok=($out.Contains([string][char]0x00E9)) }
    @{ n='undo path filled in';      ok=($out.Contains((Join-Path $pluginRoot 'scripts\undo.ps1'))) }
    @{ n='reader path filled in';    ok=($out.Contains((Join-Path $pluginRoot 'scripts\lees.ps1'))) }
    @{ n='no placeholder left';      ok=(-not $out.Contains('{PLUGIN}')) }
    @{ n='write script path filled in (GRD-08)'; ok=($out.Contains((Join-Path $pluginRoot 'scripts\schrijf.ps1')) -and $out.Contains("-Werkmap '") -and
        $out.Contains(' kopieer ') -and $out.Contains(' verplaats ') -and $out.Contains(' hernoem ') -and $out.Contains(' map ')) }
    @{ n='write steps shown in a working order: map first'; ok=($out -match "-Werkmap '<werkmap>' map '<map>' kopieer") }
    @{ n='reader file in single quotes (a $ stays text)'; ok=$out.Contains("lees.ps1`" '<bestand>'") }
    @{ n='no list of forms that avoid a question'; ok=(-not $out.Contains('Copy-Item -LiteralPath') -and -not $out.Contains('zonder vraag')) }
    @{ n='stop after a no (RPL-07)'; ok=($out -match '(?m)^17\. .*\bnee\b') }
    @{ n='under 10000 characters';   ok=($out.Length -gt 0 -and $out.Length -lt 10000) }
)

# GRD-13: the start hook leaves a mark for its session in the work folder's .claude folder, so the reserve guard knows
# the package's hooks run in this session. Only a plain session id; only in a folder that has .claude.
function Invoke-Start([string]$projectDir, [string]$text) {
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Hook`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
    $psi.EnvironmentVariables['CLAUDE_PROJECT_DIR'] = $projectDir
    $q = [Diagnostics.Process]::Start($psi)
    $q.StandardInput.Write($text); $q.StandardInput.Close()
    $null = $q.StandardOutput.ReadToEnd(); $q.WaitForExit()
    return $q.ExitCode
}
$tmp = Join-Path $env:TEMP ('ra-st-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$werk = Join-Path $tmp 'Werkmap'; $bare = Join-Path $tmp 'Kaal'
New-Item -ItemType Directory -Force -Path (Join-Path $werk '.claude'), $bare | Out-Null
try {
    $code = Invoke-Start $werk '{"hook_event_name":"SessionStart","source":"startup","session_id":"abc-123_x"}'
    $checks += @{ n='GRD-13: mark for this session in .claude\bewaking-sessies'; ok=($code -eq 0 -and (Test-Path -LiteralPath (Join-Path $werk '.claude\bewaking-sessies\abc-123_x') -PathType Leaf)) }
    $code = Invoke-Start $werk '{"hook_event_name":"SessionStart","source":"startup","session_id":"..\\weg"}'
    $checks += @{ n='GRD-13: a session id with a path makes no mark'; ok=($code -eq 0 -and -not (Test-Path -LiteralPath (Join-Path $werk '.claude\weg')) -and
        @(Get-ChildItem -LiteralPath (Join-Path $werk '.claude\bewaking-sessies')).Count -eq 1) }
    $code = Invoke-Start $bare '{"hook_event_name":"SessionStart","source":"startup","session_id":"abc"}'
    $checks += @{ n='GRD-13: no mark in a folder without .claude'; ok=($code -eq 0 -and -not (Test-Path -LiteralPath (Join-Path $bare '.claude'))) }
} finally { Remove-Item -Recurse -Force -LiteralPath $tmp }

# UPK-01, STA-05: with the expertise plugin installed for this work folder, the start hook also runs its start check
# (assistent.ps1 start); with utilities only it checks nothing (STA-01). The plugin is found the way Claude Code lists
# it: plugins\installed_plugins.json in the config folder (CLAUDE_CONFIG_DIR here, a made-up one).
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
$expertise = (Resolve-Path (Join-Path $PSScriptRoot '..\plugins\assistent-expertise')).Path
$assistent = Join-Path $expertise 'scripts\assistent.ps1'
Add-Type -Namespace TestStart -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestStart.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$tmp = Join-Path $longTemp.ToString() ('ra-st-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$werk = Join-Path $tmp 'Werkmap'; $config = Join-Path $tmp 'config'
function Invoke-StartCheck([string]$projectDir) {
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Hook`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $psi.EnvironmentVariables['CLAUDE_PROJECT_DIR'] = $projectDir
    $psi.EnvironmentVariables['CLAUDE_CONFIG_DIR'] = $config
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $q = [Diagnostics.Process]::Start($psi)
    $errTask = $q.StandardError.ReadToEndAsync()
    $q.StandardInput.Write('{"hook_event_name":"SessionStart","source":"startup","session_id":"upk-1"}'); $q.StandardInput.Close()
    $o = $q.StandardOutput.ReadToEnd(); $q.WaitForExit(); $clock.Stop()
    return @{ out = $o; err = $errTask.Result; code = $q.ExitCode; seconds = $clock.Elapsed.TotalSeconds }
}
function Set-Installed([string[]]$plugins, [string]$installPath = $expertise) {
    $entries = ($plugins | ForEach-Object { "`"$_`": [ { `"scope`": `"project`", `"projectPath`": " + (ConvertTo-Json $werk) + ", `"installPath`": " + (ConvertTo-Json $installPath) + ' } ]' }) -join ', '
    [IO.File]::WriteAllText((Join-Path $config 'plugins\installed_plugins.json'), "{ `"version`": 2, `"plugins`": { $entries } }")
}
function Invoke-Sqlite([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $env:ASSISTENT_SQLITE3, "-batch -bail `"$werk\assistent.db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.WriteLine($sql); $p.StandardInput.Close()
    $null = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    if ($p.ExitCode -ne 0) { throw 'sqlite3 refused the test data' }
}
New-Item -ItemType Directory -Force -Path (Join-Path $werk '.claude'), (Join-Path $werk '_te_verwijderen'), (Join-Path $config 'plugins') | Out-Null
try {
    Set-Installed @('assistent-basis@renovatie-assistent')
    $r = Invoke-StartCheck $werk
    $checks += @{ n='STA-01: utilities only: the start check does not run'; ok=($r.code -eq 0 -and $r.out -match 'Werkregels' -and $r.out -notmatch 'Startcontrole') }
    Set-Installed @('assistent-basis@renovatie-assistent', 'assistent-expertise@renovatie-assistent')
    $r = Invoke-StartCheck $werk
    $checks += @{ n='STA-05: expertise without a database: the rules, then exactly the install line'; ok=($r.code -eq 0 -and $r.out -match 'Werkregels' -and
        $r.out -match "(?m)^Installatie onvolledig\. Klik opnieuw op de installatielink\.\r?$") }
    $checks += @{ n='GRD-13: the session mark is still written with the start check'; ok=(Test-Path -LiteralPath (Join-Path $werk '.claude\bewaking-sessies\upk-1') -PathType Leaf) }
    $checks += @{ n='UPK-01: rules plus check stay under 10000 characters'; ok=($r.out.Length -lt 10000) }
    # ARC-09 (TASK-20): with expertise, Claude gets the call of its store script, so it can read the date of the last
    # search run (projectgegevens) without looking for the script; utilities only: no such line.
    $checks += @{ n='ARC-09: expertise: the store script call is in the context, and projectgegevens gives the last search'; ok=($r.out.Contains("-File '$assistent' <opdracht>") -and
        $r.out.Contains("-Werkmap '$werk'") -and $r.out -match 'laatste_zoektocht. \(.projectgegevens') }
    # A ' in a path (a profile such as O'Testers) is doubled inside the single quotes (review 1 of TASK-20).
    $real = $werk; $werk = Join-Path $tmp "Werk O'Testers"
    New-Item -ItemType Directory -Force -Path (Join-Path $werk '.claude') | Out-Null
    Set-Installed @('assistent-basis@renovatie-assistent', 'assistent-expertise@renovatie-assistent')
    $rq = Invoke-StartCheck $werk
    $werk = $real
    $checks += @{ n="ARC-09: a ' in the work folder is doubled in the call"; ok=($rq.out.Contains("-Werkmap '" + $tmp + "\Werk O''Testers'")) }
    # TASK-22: with expertise, the project rules follow the rules of the basis plugin, every call with the real script
    # path and work folder in the one-command form of the guard (GRD-14); a ' in the work folder doubled there too.
    $checks += @{ n='STA-01, TAK-04: expertise: the project rules are in the context, after the basis rules'; ok=($r.out -match '(?m)^# Werkregels voor projecten' -and
        $r.out.IndexOf('Werkregels van de renovatie-assistent') -lt $r.out.IndexOf('Werkregels voor projecten')) }
    $checks += @{ n='GRD-14: the project rules give the store script call with its real path and work folder'; ok=($r.out.Contains("-File '$assistent' <opdracht> -<naam> '<waarde>' -Werkmap '$werk'")) }
    $checks += @{ n='TAK-03: the project rules give the write script call for a Klaar Taak'; ok=($r.out.Contains("-File `"$(Join-Path $pluginRoot 'scripts\schrijf.ps1')`" -Werkmap '$werk' map '<bord>\completed' verplaats")) }
    $checks += @{ n='the project rules leave no placeholder'; ok=($r.out -notmatch '\{(ARCHIEF|WERKMAP|PLUGIN)\}') }
    $checks += @{ n="the project rules double a ' in the work folder (rules head, Klaar move)"; ok=(([regex]::Matches($rq.out, [regex]::Escape("-Werkmap '" + $tmp + "\Werk O''Testers'"))).Count -ge 2) }
    Set-Installed @('assistent-basis@renovatie-assistent')
    $ru = Invoke-StartCheck $werk
    $checks += @{ n='ARC-09: utilities only: no store script line'; ok=($ru.out -notmatch 'assistent\.ps1') }
    $checks += @{ n='STA-01: utilities only: no project rules'; ok=($ru.out -match 'Werkregels' -and $ru.out -notmatch 'Werkregels voor projecten') }
    Set-Installed @('assistent-basis@renovatie-assistent', 'assistent-expertise@renovatie-assistent')
    # Claude Code may list the work folder in another form (here a second name through a junction): still found,
    # and the probe file used to compare the two leaves no trace.
    $second = Join-Path $tmp 'TweedeNaam'
    [void](cmd /c mklink /J $second $werk)
    $real = $werk; $werk = $second; Set-Installed @('assistent-expertise@renovatie-assistent'); $werk = $real
    $r2 = Invoke-StartCheck $werk
    [IO.Directory]::Delete($second, $false)
    $checks += @{ n='UPK-01: the plugin listed under another name of the work folder: the check still runs'; ok=($r2.code -eq 0 -and
        $r2.out -match '(?m)^Installatie onvolledig\.' -and @(Get-ChildItem -LiteralPath (Join-Path $werk '.claude') -Filter 'ra-proef-*').Count -eq 0) }

    # Entries of other projects that cannot be probed never stop the search: one on a drive that is gone (a USB disk,
    # a subst drive), and one under a second name while .claude takes no new file. The real entry after them counts.
    $used = @([IO.DriveInfo]::GetDrives() | ForEach-Object { $_.Name.Substring(0, 1).ToUpperInvariant() })
    $free = @([char[]]'QRSTUVWXYZ' | Where-Object { $used -notcontains [string]$_ })[0]
    [void](cmd /c mklink /J $second $werk)
    $entry = { param($project) "{ `"scope`": `"project`", `"projectPath`": " + (ConvertTo-Json $project) + ", `"installPath`": " + (ConvertTo-Json $expertise) + ' }' }
    $list = Join-Path $config 'plugins\installed_plugins.json'
    $claudeDir = Join-Path $werk '.claude'
    [IO.File]::WriteAllText($list, "{ `"version`": 2, `"plugins`": { `"assistent-expertise@renovatie-assistent`": [ " +
        (& $entry "$($free):\weg\Werkmap") + ', ' + (& $entry $second) + ', ' + (& $entry $werk) + ' ] } }')
    [void](icacls $claudeDir /deny "$($env:USERNAME):(WD,AD)")
    try { $r2 = Invoke-StartCheck $werk } finally { [void](icacls $claudeDir /remove:d $env:USERNAME) }
    $checks += @{ n="UPK-01: an entry on a drive that is gone ($($free):) and a .claude without write right: no crash, the real entry still runs the check"; ok=($r2.code -eq 0 -and
        $r2.out -match 'Werkregels' -and $r2.out -match '(?m)^Installatie onvolledig\.' -and $r2.err -notmatch 'no start check') }
    $checks += @{ n='UPK-01: ... and no probe file is left'; ok=(@(Get-ChildItem -LiteralPath $claudeDir -Filter 'ra-proef-*').Count -eq 0) }
    # Only the entry under the second name, .claude without write right: no check, no crash (the plain comparison fails).
    [IO.File]::WriteAllText($list, "{ `"version`": 2, `"plugins`": { `"assistent-expertise@renovatie-assistent`": [ " + (& $entry $second) + ' ] } }')
    [void](icacls $claudeDir /deny "$($env:USERNAME):(WD,AD)")
    try { $r2 = Invoke-StartCheck $werk } finally { [void](icacls $claudeDir /remove:d $env:USERNAME) }
    [IO.Directory]::Delete($second, $false)
    $checks += @{ n='UPK-01: a probe that cannot be written falls back to the plain comparison: rules, no check, no error'; ok=($r2.code -eq 0 -and
        $r2.out -match 'Werkregels' -and $r2.out -notmatch 'Startcontrole' -and $r2.err -notmatch 'no start check' -and
        @(Get-ChildItem -LiteralPath $claudeDir -Filter 'ra-proef-*').Count -eq 0) }
    Set-Installed @('assistent-basis@renovatie-assistent', 'assistent-expertise@renovatie-assistent')
    # A start check that breaks never blocks the session: the rules come, the error goes to stderr only.
    $broken = Join-Path $tmp 'kapot'
    New-Item -ItemType Directory -Force -Path (Join-Path $broken 'scripts') | Out-Null
    [IO.File]::WriteAllText((Join-Path $broken 'scripts\assistent.ps1'), "[Console]::Error.WriteLine('stuk'); exit 1")
    Set-Installed @('assistent-expertise@renovatie-assistent') $broken
    $r = Invoke-StartCheck $werk
    $checks += @{ n='UPK-01: a broken start check: exit 0, the rules, the error only on stderr'; ok=($r.code -eq 0 -and $r.out -match 'Werkregels' -and
        $r.out -notmatch 'stuk' -and $r.err -match 'start check: stuk') }
    # A check that hangs is stopped after 20 seconds, with one line; an unreadable list of plugins skips the check.
    [IO.File]::WriteAllText((Join-Path $broken 'scripts\assistent.ps1'), 'Start-Sleep -Seconds 60')
    $r = Invoke-StartCheck $werk
    $checks += @{ n="UPK-01: a hanging check is stopped after 20 s with one line ($($r.seconds.ToString('0')) s)"; ok=($r.code -eq 0 -and $r.out -match 'Werkregels' -and
        $r.out -match '(?m)^Startcontrole: .*De startcontrole duurde te lang en is gestopt\.' -and $r.seconds -lt 30) }
    [IO.File]::WriteAllText((Join-Path $config 'plugins\installed_plugins.json'), '{ kapot')
    $r = Invoke-StartCheck $werk
    $checks += @{ n='UPK-01: an unreadable plugin list: the rules, no check, a note on stderr'; ok=($r.code -eq 0 -and $r.out -match 'Werkregels' -and
        $r.out -notmatch 'Startcontrole' -and $r.err -match 'no start check') }
    Set-Installed @('assistent-expertise@renovatie-assistent')

    # TESTPLAN line 93: a work folder with 40 Projects and 2,000 copies, all fine: no check output, within 3 seconds.
    $made = & powershell -NoProfile -ExecutionPolicy Bypass -File $assistent aanmaken -Werkmap $werk
    $checks += @{ n="the test database is made (sqlite3.exe through ASSISTENT_SQLITE3): $made"; ok=($LASTEXITCODE -eq 0) }
    $values = New-Object Text.StringBuilder
    for ($d = 1; $d -le 2000; $d++) {
        $project = [int](($d - 1) % 40) + 1
        $rel = "P$project\kopie-$d.pdf"
        if ($d -eq 1) { [void]$values.Append(' ') } else { [void]$values.Append(', ') }
        [void]$values.Append("($project, '$($d.ToString('x64'))', '$rel')")
        $dir = Join-Path $werk "P$project"
        if (-not [IO.Directory]::Exists($dir)) { [void][IO.Directory]::CreateDirectory($dir) }
        [IO.File]::WriteAllBytes((Join-Path $werk $rel), [byte[]](1, 2, 3))
    }
    Invoke-Sqlite ("INSERT INTO klanten (naam) VALUES ('Klant Proef');" +
        "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 40) INSERT INTO projecten (klant_id, naam, code) SELECT 1, 'Project ' || i, 'P' || i || '-PRF' FROM n;" +
        "INSERT INTO documenten (project_id, vingerafdruk, kopie_pad) VALUES $values;" +
        "INSERT INTO instellingen (sleutel, waarde) VALUES ('hoofdmap', '$tmp');")
    $null = Invoke-StartCheck $werk
    $times = @(1..3 | ForEach-Object { (Invoke-StartCheck $werk).seconds })
    $r = Invoke-StartCheck $werk
    $slowest = ($times | Measure-Object -Maximum).Maximum
    "      start hook with the check, 40 Projects, 2000 copies: $(($times | ForEach-Object { $_.ToString('0.00') }) -join ' s, ') s"
    $checks += @{ n='UPK-01: all fine on 40 Projects and 2,000 copies: no check output'; ok=($r.code -eq 0 -and $r.out -match 'Werkregels' -and $r.out -notmatch 'Startcontrole') }
    $checks += @{ n="UPK-01: the start hook with the check takes under 3 seconds (slowest of 3: $($slowest.ToString('0.00')) s)"; ok=($slowest -lt 3) }
    [IO.File]::Delete((Join-Path $werk 'P7\kopie-7.pdf'))
    $r = Invoke-StartCheck $werk
    $checks += @{ n='UPK-01: a missing copy reaches Claude as one line after the rules'; ok=($r.out -match "(?m)^1 kopie ontbreekt in de werkmap: 'P7\\kopie-7\.pdf'\.\r?$") }

    # Review 1 of TASK-22: the biggest start output stays under the 10,000 characters Claude Code takes from a hook:
    # a long OneDrive-like work folder path (made up), the project rules, 30 missing copies and 60 items with long names
    # in _te_verwijderen. The delete question names at most 5 items and says how many more there are.
    $real = $werk
    $werk = Join-Path $tmp 'OneDrive - Testbedrijf Renovaties BV\Documenten\Werkmap van de renovatie-assistent proef'
    New-Item -ItemType Directory -Force -Path (Join-Path $werk '.claude'), (Join-Path $werk '_te_verwijderen') | Out-Null
    Set-Installed @('assistent-basis@renovatie-assistent', 'assistent-expertise@renovatie-assistent')
    $null = & powershell -NoProfile -ExecutionPolicy Bypass -File $assistent aanmaken -Werkmap $werk
    $long = 'Oude kopie van een offerte met een heel lange naam zoals Windows die maakt'
    for ($d = 1; $d -le 60; $d++) { [IO.File]::WriteAllText((Join-Path $werk "_te_verwijderen\$long $d.pdf"), 'x') }
    $values = @(for ($d = 1; $d -le 30; $d++) { "(1, '$($d.ToString('x64'))', 'klanten\Klant Proef\Project\Offertes\$long $d.pdf')" }) -join ', '
    Invoke-Sqlite ("INSERT INTO klanten (naam) VALUES ('Klant Proef'); INSERT INTO projecten (klant_id, naam, code) VALUES (1, 'Project', 'P1-PRF');" +
        "INSERT INTO documenten (project_id, vingerafdruk, kopie_pad) VALUES $values;")
    $r = Invoke-StartCheck $werk
    $werk = $real
    $checks += @{ n="the biggest start output stays under 10000 characters ($($r.out.Length))"; ok=($r.code -eq 0 -and $r.out.Length -lt 10000 -and
        $r.out -match 'Werkregels voor projecten' -and $r.out -match '30 kopie.n ontbreken' -and $r.out -match 'Leegmaken\? \(ja/nee\)') }
    $checks += @{ n='UPK-02: the delete question names at most 5 items and the number of the others'; ok=($r.out -match 'staan 60 items' -and
        $r.out -match 'en 55 andere' -and ([regex]::Matches($r.out, [regex]::Escape($long))).Count -le 10) }
} finally {
    Get-ChildItem -LiteralPath $tmp -Recurse -Force | ForEach-Object { $_.Attributes = 'Normal' }
    [IO.Directory]::Delete($tmp, $true)
}

$fail = 0
foreach ($c in $checks) { if ($c.ok) { "ok    $($c.n)" } else { $fail++; "FAIL  $($c.n)" } }
"$($checks.Count - $fail)/$($checks.Count) passed"
if ($fail) { exit 1 }
