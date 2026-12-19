# Start hook (SessionStart): prints the rules as plain text; Claude Code adds a SessionStart hook's stdout
# to Claude's context (docs: hooks, max 10,000 characters). {PLUGIN} becomes this package's folder.
# Windows PowerShell 5.1 compatible; ASCII only (the rules file itself is UTF-8).
$ErrorActionPreference = 'Stop'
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
    exit 0
} catch {
    # A broken start hook must never block the session: report on stderr.
    [Console]::Error.WriteLine("start: $($_.Exception.Message)")
    exit 0
}
