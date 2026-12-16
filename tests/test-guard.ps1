# Tests guard.ps1 (TRY-02, GRD-03, GRD-05, GRD-06): feeds tool calls as JSON, checks the decision.
# 'none' = no output: the call goes on to the normal permission check. 'ask' = the user gets a prompt.
param([string]$Hook = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\hooks\guard.ps1'))
$root = (Resolve-Path (Join-Path (Split-Path -Parent $Hook) '..')).Path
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
    # Review 17 Dec: deletes inside blocks, loops, cmd, .Delete(), and any run of a script that is not ours ask
    @{ n='loop with Remove-Item'; t='PowerShell'; i=@{ command='Get-ChildItem *.tmp | ForEach-Object {Remove-Item $_.FullName}' }; want='ask' }
    @{ n='foreach Remove-Item';   t='PowerShell'; i=@{ command='foreach ($f in $files) {Remove-Item $f}' }; want='ask' }
    @{ n='rm in an if block';     t='PowerShell'; i=@{ command='if (Test-Path a) {rm a}' }; want='ask' }
    @{ n='pipe, then more';       t='PowerShell'; i=@{ command='gci | Remove-Item; Write-Output klaar' }; want='ask' }
    @{ n='cmd rd quoted';         t='PowerShell'; i=@{ command='cmd /c "rd /s /q C:\x"' }; want='ask' }
    @{ n='cmd rd glued';          t='PowerShell'; i=@{ command='cmd /c rd/s/q x' }; want='ask' }
    @{ n='Delete method';         t='PowerShell'; i=@{ command='(Get-Item x).Delete()' }; want='ask' }
    @{ n='run a script file';     t='PowerShell'; i=@{ command='powershell -File .\opruimen.ps1' }; want='ask' }
    @{ n='call a script';         t='PowerShell'; i=@{ command='& .\opruimen.ps1' }; want='ask' }
    @{ n='script by path';        t='PowerShell'; i=@{ command='.\opruimen.ps1' }; want='ask' }
    @{ n='run python';            t='PowerShell'; i=@{ command='python x.py' }; want='ask' }
    @{ n='git clean';             t='PowerShell'; i=@{ command='git clean -fdx' }; want='ask' }
    @{ n='robocopy mirror';       t='PowerShell'; i=@{ command='robocopy a b /MIR' }; want='ask' }
    @{ n='Clear-Content';         t='PowerShell'; i=@{ command='Clear-Content a.pdf' }; want='ask' }
    @{ n='Invoke-Expression';     t='PowerShell'; i=@{ command='Invoke-Expression $x' }; want='ask' }
    @{ n='encoded command';       t='PowerShell'; i=@{ command='powershell -EncodedCommand ZQBjAGgAbwA=' }; want='ask' }
    @{ n='PowerShell it cannot parse'; t='PowerShell'; i=@{ command='Remove-Item (' }; want='ask' }
    @{ n='module-qualified delete'; t='PowerShell'; i=@{ command='Microsoft.PowerShell.Management\Remove-Item a' }; want='ask' }
    @{ n='empty the recycle bin';  t='PowerShell'; i=@{ command='Clear-RecycleBin -Force' }; want='ask' }
    @{ n='format a drive';         t='PowerShell'; i=@{ command='Format-Volume -DriveLetter D' }; want='ask' }
    @{ n='wildcard command name';  t='PowerShell'; i=@{ command='Remove-Item*' }; want='ask' }
    @{ n='git reset hard';         t='PowerShell'; i=@{ command='git reset --hard' }; want='ask' }
    @{ n='git checkout files';     t='PowerShell'; i=@{ command='git checkout -- .' }; want='ask' }
    @{ n='rm only as text';       t='PowerShell'; i=@{ command="Write-Output 'rm a'" }; want='none' }
    @{ n='git status';            t='PowerShell'; i=@{ command='git status' }; want='none' }
    @{ n='Get-Item';              t='PowerShell'; i=@{ command='Get-Item a.pdf' }; want='none' }
    @{ n='our own script';        t='PowerShell'; i=@{ command=('powershell -NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $root 'scripts\undo.ps1') + '"') }; want='none' }
    @{ n='bash rm in if';         t='Bash'; i=@{ command='if [ -f a ]; then rm a; fi' }; want='ask' }
    @{ n='bash find -delete';     t='Bash'; i=@{ command="find . -name '*.tmp' -delete" }; want='ask' }
    @{ n='bash git clean';        t='Bash'; i=@{ command='git clean -fd' }; want='ask' }
    @{ n='bash cmd rd';           t='Bash'; i=@{ command='cmd //c "rd /s /q x"' }; want='ask' }
    @{ n='bash python';           t='Bash'; i=@{ command='python x.py' }; want='ask' }
    @{ n='bash script';           t='Bash'; i=@{ command='bash opruim.sh' }; want='ask' }
    @{ n='bash escaped rm';       t='Bash'; i=@{ command='\rm a' }; want='ask' }
    @{ n='bash rm with its path'; t='Bash'; i=@{ command='/usr/bin/rm a' }; want='ask' }
    @{ n='bash rm.exe';           t='Bash'; i=@{ command='rm.exe a' }; want='ask' }
    @{ n='bash del.exe';          t='Bash'; i=@{ command='del.exe a' }; want='ask' }
    @{ n='bash truncate';         t='Bash'; i=@{ command='truncate -s 0 a.pdf' }; want='ask' }
    @{ n='bash rsync delete';     t='Bash'; i=@{ command='rsync -a --delete empty/ x/' }; want='ask' }
    @{ n='bash git reset hard';   t='Bash'; i=@{ command='git reset --hard' }; want='ask' }
    @{ n='bash git log';          t='Bash'; i=@{ command='git log --format=rm' }; want='none' }
    @{ n='bash ls';               t='Bash'; i=@{ command='ls -la' }; want='none' }
    @{ n='bash rm only in a name'; t='Bash'; i=@{ command='cat rmfile.txt' }; want='none' }
    # Review 17 Dec: Microsoft 365 under another server name, and any other MCP tool
    @{ n='server in lower case, send'; t='mcp__claude_ai_microsoft_365__outlook_send_mail'; i=@{}; want='ask' }
    @{ n='server without _, send';     t='mcp__Microsoft365__outlook_send_mail'; i=@{}; want='ask' }
    @{ n='server with -, send';        t='mcp__claude_ai_Microsoft-365__outlook_send_mail'; i=@{}; want='ask' }
    @{ n='short server name, send';    t='mcp__ms365__send_mail'; i=@{}; want='ask' }
    @{ n='other MCP tool';             t='mcp__serena__find_symbol'; i=@{}; want='ask' }
    @{ n='server in lower case, read'; t='mcp__claude_ai_microsoft_365__outlook_email_search'; i=@{}; want='none' }
    @{ n='server without _, read';     t='mcp__Microsoft365__outlook_email_search'; i=@{}; want='none' }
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
