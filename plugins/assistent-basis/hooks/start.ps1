# Start hook (SessionStart): prints the rules as plain text; Claude Code adds a SessionStart hook's stdout
# to Claude's context (docs: hooks, max 10,000 characters). {PLUGIN} becomes this package's folder.
# Windows PowerShell 5.1 compatible; ASCII only (the rules file itself is UTF-8).
$ErrorActionPreference = 'Stop'
try {
    [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false
    $null = [Console]::In.ReadToEnd()
    $root = Split-Path -Parent $PSScriptRoot
    $rules = [IO.File]::ReadAllText((Join-Path $root 'regels.md'), [Text.Encoding]::UTF8)
    [Console]::Out.Write($rules.Replace('{PLUGIN}', $root))
    exit 0
} catch {
    # A broken start hook must never block the session: report on stderr.
    [Console]::Error.WriteLine("start: $($_.Exception.Message)")
    exit 0
}
