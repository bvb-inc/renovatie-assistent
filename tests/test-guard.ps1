# Tests guard.ps1 (TRY-02, GRD-03, GRD-05, GRD-06): feeds tool calls as JSON, checks the decision.
# 'none' = no output: the call goes on to the normal permission check. 'ask' = the user gets a prompt.
param([string]$Hook = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\hooks\guard.ps1'))
$m = 'mcp__claude_ai_Microsoft_365__'
$cases = @(
    # GRD-05: Microsoft 365 read, search and download pass
    @{ n='search mail';        t="${m}outlook_email_search"; i=@{ query='vordering' }; want='none' }
    @{ n='save attachment';    t="${m}read_resource"; i=@{ uri='mail:///messages/x/attachments/y?as=file' }; want='none' }
    @{ n='search files';       t="${m}sharepoint_search"; i=@{ query='offerte' }; want='none' }
    @{ n='other server, read'; t='mcp__Microsoft_365__outlook_email_search'; i=@{}; want='none' }
    # GRD-05: everything else asks, drafts too (16 Dec)
    @{ n='create draft';       t="${m}outlook_create_draft"; i=@{ subject='s' }; want='ask' }
    @{ n='reply draft';        t="${m}outlook_create_reply_draft"; i=@{ id='m' }; want='ask' }
    @{ n='send mail';          t="${m}outlook_send_mail"; i=@{ to='x@example.com' }; want='ask' }
    @{ n='new tool';           t="${m}teams_post_message"; i=@{}; want='ask' }
    @{ n='read prefix trick';  t="${m}read_resource_and_send"; i=@{}; want='ask' }
    @{ n='read name in caps';  t="${m}GET_ME"; i=@{}; want='ask' }
    # GRD-03: a delete in a shell command asks
    @{ n='Remove-Item';        t='PowerShell'; i=@{ command='Remove-Item C:\x\a.pdf' }; want='ask' }
    @{ n='ri alias';           t='PowerShell'; i=@{ command='ri .\a.pdf' }; want='ask' }
    @{ n='del';                t='PowerShell'; i=@{ command='cmd /c del a.pdf' }; want='ask' }
    @{ n='rm in bash';         t='Bash'; i=@{ command='rm -f a.pdf' }; want='ask' }
    @{ n='rm after &&';        t='Bash'; i=@{ command='ls && rm a.pdf' }; want='ask' }
    @{ n='rmdir';              t='Bash'; i=@{ command='rmdir tmp' }; want='ask' }
    @{ n='.NET delete';        t='PowerShell'; i=@{ command='[IO.File]::Delete("a.pdf")' }; want='ask' }
    # GRD-01 / GRD-03: other commands pass; a word that only contains "rm" passes
    @{ n='list files';         t='PowerShell'; i=@{ command='Get-ChildItem C:\x' }; want='none' }
    @{ n='move inside';        t='PowerShell'; i=@{ command='Move-Item a.pdf _te_verwijderen\' }; want='none' }
    @{ n='word with rm';       t='Bash'; i=@{ command='echo format' }; want='none' }
    @{ n='read file';          t='Read'; i=@{ file_path='C:\x\a.pdf' }; want='none' }
    # GRD-06: input it cannot read asks
    @{ n='bad JSON';           t='RAW'; i='{not json'; want='ask' }
    @{ n='empty input';        t='RAW'; i=''; want='ask' }
    @{ n='no tool name';       t='RAW'; i='{"tool_input":{}}'; want='ask' }
    @{ n='tool name is a list'; t='RAW'; i='{"tool_name":["Read"]}'; want='ask' }
    @{ n='command not text';   t='RAW'; i='{"tool_name":"Bash","tool_input":{"command":["rm","a"]}}'; want='ask' }
)
$fail = 0
foreach ($c in $cases) {
    if ($c.t -eq 'RAW') { $json = $c.i } else {
        $json = @{ tool_name=$c.t; tool_input=$c.i; hook_event_name='PreToolUse' } | ConvertTo-Json -Compress
    }
    $out = $json | powershell -NoProfile -ExecutionPolicy Bypass -File $Hook
    $got = 'none'
    if ($out) { try { $got = ($out | ConvertFrom-Json).hookSpecificOutput.permissionDecision } catch { $got = "bad output: $out" } }
    if ($got -ne $c.want) { $fail++; "FAIL  $($c.n): want $($c.want), got $got" } else { "ok    $($c.n)" }
}
"$($cases.Count - $fail)/$($cases.Count) passed"
if ($fail) { exit 1 }
