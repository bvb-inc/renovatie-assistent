# Guard (PreToolUse on Bash, PowerShell and every MCP tool). It never denies: the user decides at the prompt.
# MCP: Microsoft 365 read, search and download go on; every other MCP tool asks, drafts too (GRD-05).
# PowerShell: the command is parsed. A delete, a .Delete() call, git clean or rm, cmd, robocopy, Invoke-Expression,
# another program that runs code, or a script that is not in this package asks (GRD-03). Bash: the same by pattern.
# Input it cannot read or parse asks (GRD-06). Windows PowerShell 5.1 compatible; ASCII only.
$ErrorActionPreference = 'Stop'
$readTools = @(
    'outlook_email_search', 'read_resource', 'sharepoint_search', 'sharepoint_folder_search',
    'search_people', 'outlook_calendar_search', 'get_me', 'get_granted_scopes'
)
$deleteCommands = @('remove-item', 'ri', 'rm', 'rmdir', 'rd', 'del', 'erase', 'clear-content', 'clc', 'remove-itemproperty', 'rp',
    'clear-recyclebin', 'format-volume', 'clear-disk', 'remove-partition', 'initialize-disk')
$codeCommands = @('cmd', 'cmd.exe', 'robocopy', 'robocopy.exe', 'invoke-expression', 'iex', 'python', 'python.exe', 'python3',
    'py', 'py.exe', 'node', 'node.exe', 'cscript', 'wscript', 'bash', 'bash.exe', 'sh', 'wsl', 'wsl.exe', 'start-process', 'saps', 'start')
$shells = @('powershell', 'powershell.exe', 'pwsh', 'pwsh.exe')
$packageRoot = Split-Path -Parent $PSScriptRoot
$askDelete = 'Bewaking: Claude wil iets verwijderen. Mag dat?'
$askCode = 'Bewaking: Claude wil een script of een ander programma starten. Dat kan bestanden wijzigen of wissen. Mag dat?'
$askUnreadable = 'Bewaking: deze actie is niet te lezen. Mag ze toch door?'

function Write-Ask([string]$reason) {
    $out = @{ hookSpecificOutput = @{
        hookEventName = 'PreToolUse'
        permissionDecision = 'ask'
        permissionDecisionReason = $reason
    } }
    [Console]::Out.Write(($out | ConvertTo-Json -Depth 5 -Compress))
    exit 0
}

function Test-PackageScript([string]$path) {
    try { $full = [IO.Path]::GetFullPath($path.Trim('"', "'")) } catch { return $false }
    return $full.StartsWith($packageRoot + '\', [StringComparison]::OrdinalIgnoreCase)
}

# Returns $askDelete, $askCode, $askUnreadable or $null for one PowerShell command line.
function Get-PowerShellRisk([string]$command) {
    $tokens = $null; $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseInput($command, [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) { return $askUnreadable }
    $calls = $ast.FindAll({ param($n) $n -is [Management.Automation.Language.InvokeMemberExpressionAst] }, $true)
    foreach ($call in $calls) {
        if ($call.Member.Extent.Text.Trim('"', "'") -ieq 'Delete') { return $askDelete }
    }
    $commands = $ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] }, $true)
    foreach ($c in $commands) {
        $name = $c.GetCommandName()
        if (-not $name -or $name.IndexOfAny([char[]]'*?[') -ge 0) { return $askCode }
        # A module-qualified name (Microsoft.PowerShell.Management\Remove-Item) counts as the plain command.
        $lower = ($name -replace '^.*[\\/]', '').ToLowerInvariant()
        $rest = @($c.CommandElements | Select-Object -Skip 1 | ForEach-Object { $_.Extent.Text.Trim('"', "'") })
        if ($deleteCommands -contains $lower) { return $askDelete }
        if ($lower -eq 'git' -and ($rest -contains 'clean' -or $rest -contains 'rm' -or $rest -contains 'restore' -or
                ($rest -contains 'reset' -and $rest -contains '--hard') -or ($rest -contains 'checkout' -and $rest -contains '--'))) { return $askDelete }
        if (($lower -eq 'foreach-object' -or $lower -eq '%') -and ($rest -contains 'Delete')) { return $askDelete }
        if ($codeCommands -contains $lower) { return $askCode }
        if ($shells -contains $lower) {
            # Only "powershell [-NoProfile] [-ExecutionPolicy x] -File <script in this package> ..." passes.
            $i = 0; $ours = $false
            while ($i -lt $rest.Count) {
                if ($rest[$i] -match '^(?i)-(noprofile|nop|noninteractive|nologo)$') { $i++; continue }
                if ($rest[$i] -match '^(?i)-(executionpolicy|ep|ex|windowstyle|w)$') { $i += 2; continue }
                if ($rest[$i] -match '^(?i)-(f|file)$' -and ($i + 1) -lt $rest.Count) { $ours = Test-PackageScript $rest[$i + 1] }
                break
            }
            if (-not $ours) { return $askCode }
            continue
        }
        if ($lower -match '\.(ps1|psm1|bat|cmd|py|js|vbs|sh)$' -and -not (Test-PackageScript $name)) { return $askCode }
    }
    return $null
}

$start = '(^|[\s;&|(`{"''\[!/\\])'
$end = '(\s|$|[;)}"''\]])'
$bashDelete = '(?i)' + $start + '(rm|rmdir|rd|del|erase|unlink|shred|truncate)(\.exe)?' + $end +
    '|(?i)\bfind\b[^;|&]*\s-delete\b|(?i)\brsync\b[^;|&]*\s--delete|(?i)\bgit\s+(clean|rm|restore)\b' +
    '|(?i)\bgit\s+reset\b[^;|&]*\s--hard|(?i)\bgit\s+checkout\b[^;|&]*\s--(\s|$)|::Delete\s*\('
$bashCode = '(?i)' + $start + '(cmd|cmd\.exe|robocopy|powershell|powershell\.exe|pwsh|python3?|py|node|bash|sh|wsl|cscript|wscript)' + $end +
    '|(?i)(^|[;&|(]\s*)\.?[\w./\\-]+\.(sh|ps1|py|bat|cmd|js|vbs)' + $end

try {
    $in = [Console]::In.ReadToEnd() | ConvertFrom-Json
    $tool = $in.tool_name
    if (-not ($tool -is [string]) -or -not $tool) { Write-Ask $askUnreadable }
    if ($tool.StartsWith('mcp__')) {
        # The server part may be written in any case, with or without _ or -; the read tool name must match exactly.
        $read = '^mcp__(?i:(?:(?!__)[\w-])*?microsoft[_-]?365)__(' + ($readTools -join '|') + ')\z'
        if ($tool -cmatch $read) { exit 0 }
        Write-Ask "Bewaking: '$tool' is geen lees-actie in Outlook. Mag dat?"
    }
    if ($tool -eq 'Bash' -or $tool -eq 'PowerShell') {
        $command = $in.tool_input.command
        if (-not ($command -is [string])) { Write-Ask $askUnreadable }
        if ($tool -eq 'PowerShell') {
            $risk = Get-PowerShellRisk $command
            if ($risk) { Write-Ask $risk }
        } else {
            if ($command -match $bashDelete) { Write-Ask $askDelete }
            if ($command -match $bashCode) { Write-Ask $askCode }
        }
    }
    exit 0
} catch {
    Write-Ask $askUnreadable
}
