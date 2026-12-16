# Guard (PreToolUse on Bash, PowerShell and Microsoft 365 tools).
# Microsoft 365: read, search and download go on; every other tool asks, drafts too (GRD-05).
# Shell: a command that deletes asks (GRD-03). Input it cannot read asks (GRD-06). It never denies: the user decides.
# Windows PowerShell 5.1 compatible; ASCII only.
$ErrorActionPreference = 'Stop'
$readTools = @(
    'outlook_email_search', 'read_resource', 'sharepoint_search', 'sharepoint_folder_search',
    'search_people', 'outlook_calendar_search', 'get_me', 'get_granted_scopes'
)
$deletePattern = '(?i)(^|[\s;&|(`])(rm|rmdir|rd|del|erase|ri|Remove-Item)(\s|$)|::Delete\s*\('
function Write-Ask([string]$reason) {
    $out = @{ hookSpecificOutput = @{
        hookEventName = 'PreToolUse'
        permissionDecision = 'ask'
        permissionDecisionReason = $reason
    } }
    [Console]::Out.Write(($out | ConvertTo-Json -Depth 5 -Compress))
    exit 0
}
$unreadable = 'Bewaking: deze actie is niet te lezen. Mag ze toch door?'
try {
    $in = [Console]::In.ReadToEnd() | ConvertFrom-Json
    $tool = $in.tool_name
    if (-not ($tool -is [string]) -or -not $tool) { Write-Ask $unreadable }
    if ($tool -cmatch '^mcp__(?:(?!__)\w)*Microsoft_365__') {
        if ($tool -cmatch ('^mcp__(?:(?!__)\w)*Microsoft_365__(' + ($readTools -join '|') + ')\z')) { exit 0 }
        Write-Ask "Bewaking: '$tool' is geen lees-actie in Outlook. Mag dat?"
    }
    if ($tool -eq 'Bash' -or $tool -eq 'PowerShell') {
        $command = $in.tool_input.command
        if (-not ($command -is [string])) { Write-Ask $unreadable }
        if ($command -match $deletePattern) { Write-Ask 'Bewaking: Claude wil iets verwijderen. Mag dat?' }
    }
    exit 0
} catch {
    Write-Ask $unreadable
}
