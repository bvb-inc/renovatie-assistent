# Start hook (SessionStart): prints the rules as plain text; Claude Code adds a SessionStart hook's stdout
# to Claude's context (docs: hooks, max 10,000 characters). {PLUGIN} becomes this package's folder.
# Windows PowerShell 5.1 compatible; ASCII only (the rules file itself is UTF-8).
$ErrorActionPreference = 'Stop'

# Is $other the work folder $full? Claude Code may write it down in another form (a junction, a short 8.3 name, a
# subst drive): as in install.ps1, a probe file made in the work folder's .claude must show up there too. The probe
# is removed at once; without a .claude folder only the plain comparison counts. Any error (an entry of another project
# on a drive that is gone, a path Windows refuses, a .claude that takes no file) means "not this folder", so the search
# goes on with the next entry. Paths are joined with [IO.Path]::Combine: Join-Path fails on a drive that is gone.
function Test-SameFolder([string]$other, [string]$full) {
    try {
        if ([string]::Equals([IO.Path]::GetFullPath($other).TrimEnd('\'), $full, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    } catch { return $false }
    $claude = [IO.Path]::Combine($full, '.claude')
    if (-not [IO.Directory]::Exists($claude)) { return $false }
    $probe = [IO.Path]::Combine($claude, 'ra-proef-' + [Guid]::NewGuid().ToString('N'))
    try {
        [IO.File]::WriteAllText($probe, '')
        return [IO.File]::Exists([IO.Path]::Combine($other, '.claude', [IO.Path]::GetFileName($probe)))
    } catch { return $false }
    finally { try { if ([IO.File]::Exists($probe)) { [IO.File]::Delete($probe) } } catch { } }
}

# The output of the expertise plugin's start check (assistent.ps1 start) for this work folder, or '' when that plugin
# is not installed for it. Claude Code lists each installed plugin with its folder in plugins\installed_plugins.json of
# its config folder (as install.ps1 reads it); a project install names the work folder in projectPath.
function Get-StartCheck {
    $werkmap = [string]$env:CLAUDE_PROJECT_DIR
    if (-not $werkmap) { return '' }
    $config = $env:CLAUDE_CONFIG_DIR
    if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
    $list = Join-Path $config 'plugins\installed_plugins.json'
    if (-not [IO.File]::Exists($list)) { return '' }
    $installed = [IO.File]::ReadAllText($list) | ConvertFrom-Json
    $full = [IO.Path]::GetFullPath($werkmap).TrimEnd('\')
    $script = $null
    foreach ($p in @($installed.plugins.PSObject.Properties | Where-Object { $_.Name -ceq 'assistent-expertise@renovatie-assistent' } | ForEach-Object { @($_.Value) })) {
        if ($p.projectPath -is [string] -and $p.installPath -is [string] -and (Test-SameFolder $p.projectPath $full)) {
            $candidate = Join-Path $p.installPath 'scripts\assistent.ps1'
            if ([IO.File]::Exists($candidate)) { $script = $candidate; break }
        }
    }
    if (-not $script) { return '' }
    # ARC-09: the call of the store script, in the form the guard lets through for its reading verbs, so Claude can
    # read a Project's data (such as the date of its last search run) without looking for the script.
    # A ' in a path (a profile such as O'Testers) is doubled, as PowerShell reads it inside single quotes; so are the
    # curly single quotes, which PowerShell reads as ' too (U+2018, U+2019, U+201A, U+201B).
    $quotes = "['" + [char]0x2018 + [char]0x2019 + [char]0x201A + [char]0x201B + ']'
    $quotedScript = [regex]::Replace($script, $quotes, '$0$0'); $quotedWerkmap = [regex]::Replace($full, $quotes, '$0$0')
    $call = "`nHet archiefscript van de expertise: powershell -NoProfile -ExecutionPolicy Bypass -File '$quotedScript' projectgegevens -Code '<projectcode>' -Werkmap '$quotedWerkmap'" +
        " geeft van een project onder meer de datum van de laatste zoekronde (laatste_zoektocht).`n"
    # STA-01, TAK-04 (TASK-22): the project rules of the expertise plugin (its regels.md) follow, with the real paths in
    # every call: {ARCHIEF} the store script, {WERKMAP} the work folder (both inside single quotes, so a ' is doubled),
    # {PLUGIN} this basis plugin (its write script). A missing file only leaves them out.
    $projectRules = [IO.Path]::Combine((Split-Path -Parent (Split-Path -Parent $script)), 'regels.md')
    if ([IO.File]::Exists($projectRules)) {
        # The rules give the call form with the real paths themselves (and projectgegevens in rule 9), so the call line
        # above is left out: the whole start output must stay under 10,000 characters (TASK-22 review 1).
        $text = [IO.File]::ReadAllText($projectRules, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF)
        $call = "`n" + $text.Replace('{ARCHIEF}', $quotedScript).Replace('{WERKMAP}', $quotedWerkmap).Replace('{PLUGIN}', (Split-Path -Parent $PSScriptRoot)).Trim() + "`n"
    }
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$script`" start -Werkmap `"$full`""
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $errTask = $p.StandardError.ReadToEndAsync()
    $outTask = $p.StandardOutput.ReadToEndAsync()
    # A check that hangs must not hold up the session: after 20 seconds it is stopped and said in one line.
    if (-not $p.WaitForExit(20000)) {
        try { $p.Kill() } catch { }
        return $call + "`nStartcontrole: zeg dit tegen de gebruiker: De startcontrole duurde te lang en is gestopt.`n"
    }
    $err = $errTask.Result.Trim()
    if ($err) { [Console]::Error.WriteLine("start check: $err") }
    $out = $outTask.Result
    if (-not $out) { return $call }
    return $call + "`n" + $out
}

try {
    [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false
    $stdin = New-Object IO.StreamReader ([Console]::OpenStandardInput()), (New-Object Text.UTF8Encoding $false)
    $text = $stdin.ReadToEnd()
    # GRD-13: a mark for this session in the work folder's .claude folder tells the reserve guard that the package's
    # hooks run in this session. It is written here, before any tool call, because the reserve guard and the package
    # guard run side by side on each call. Only a plain session id; only in a folder that already has .claude.
    try {
        $session = ($text | ConvertFrom-Json).session_id
        $claudeDir = [string]$env:CLAUDE_PROJECT_DIR + '\.claude'
        if ($env:CLAUDE_PROJECT_DIR -and $session -is [string] -and $session -cmatch '^[A-Za-z0-9_-]{1,128}$' -and
            (Test-Path -LiteralPath $claudeDir -PathType Container)) {
            $marks = New-Item -ItemType Directory -Force -Path (Join-Path $claudeDir 'bewaking-sessies')
            [IO.File]::WriteAllText((Join-Path $marks.FullName $session), '')
        }
    } catch { [Console]::Error.WriteLine("start: no session mark: $($_.Exception.Message)") }
    $root = Split-Path -Parent $PSScriptRoot
    $rules = [IO.File]::ReadAllText((Join-Path $root 'regels.md'), [Text.Encoding]::UTF8)
    [Console]::Out.Write($rules.Replace('{PLUGIN}', $root))
    # UPK-01, STA-05: with the expertise plugin installed for this work folder, its start check runs here, in the same
    # start (one start path). It prints nothing when all is fine; its lines follow the rules. Utilities only: no check.
    try {
        $check = Get-StartCheck
        if ($check) { [Console]::Out.Write($check) }
    } catch { [Console]::Error.WriteLine("start: no start check: $($_.Exception.Message)") }
    exit 0
} catch {
    # A broken start hook must never block the session: report on stderr.
    [Console]::Error.WriteLine("start: $($_.Exception.Message)")
    exit 0
}
