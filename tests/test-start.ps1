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

$fail = 0
foreach ($c in $checks) { if ($c.ok) { "ok    $($c.n)" } else { $fail++; "FAIL  $($c.n)" } }
"$($checks.Count - $fail)/$($checks.Count) passed"
if ($fail) { exit 1 }
