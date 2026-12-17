using namespace System.Management.Automation.Language
# Guard (PreToolUse on Bash, PowerShell, Claude's file and web tools, and every MCP tool). It never denies: the user
# decides at the prompt. The install allows all PowerShell (Q1), so for PowerShell this guard is the only check.
# MCP: Microsoft 365 read, search and download go on; every other MCP tool asks, drafts too (GRD-05).
# PowerShell commands use an allow list (GRD-07). A command passes only when every part of it is known to read,
# list or search, or is a write in the one strict form (GRD-08). Everything else asks: deletes (GRD-03), other
# programs and scripts, web and mail commands, commands named at run time, methods and types outside the list,
# writing with >, paths on non-file drives and network paths (GRD-11). Read commands take only fixed paths.
# Strict form: full command and parameter names, fixed full paths, never an overwrite; a copy comes in from anywhere,
# a move, rename or new folder stays in the work folder, never through a link (GRD-10) or into a file that steers
# Claude (GRD-04). Claude's own write and edit tools pass only inside the work folder (GRD-09). The web tools always
# ask (GRD-12). Bash: every command asks. Of our own scripts only the Excel/Word reader passes; undo asks.
# Input it cannot read or parse asks (GRD-06). Windows PowerShell 5.1; ASCII only.
$ErrorActionPreference = 'Stop'
$readTools = @(
    'outlook_email_search', 'read_resource', 'sharepoint_search', 'sharepoint_folder_search',
    'search_people', 'outlook_calendar_search', 'get_me', 'get_granted_scopes'
)
$askDelete = 'Bewaking: Claude wil iets verwijderen. Mag dat?'
$askOther = 'Bewaking: Claude wil iets doen dat niet op de lijst van veilige acties staat. Dat kan bestanden wijzigen of wissen. Mag dat?'
$askUnreadable = 'Bewaking: deze actie is niet te lezen. Mag ze toch door?'
$askWrite = "Bewaking: Claude wil een bestand of map verplaatsen, kopi$([char]0x00EB)ren, hernoemen of maken. Mag dat?"
$askFile = 'Bewaking: Claude wil een bestand maken of wijzigen buiten de werkmap, of een bestand dat Claude zelf stuurt: {0}. Mag dat?'
$fileTools = @('Write', 'Edit', 'MultiEdit', 'NotebookEdit')
$askWeb = 'Bewaking: Claude wil iets op internet opzoeken of openen. Zo kan ook informatie naar buiten gaan. Mag dat?'
$packageRoot = Split-Path -Parent $PSScriptRoot
# Names of files and folders that steer Claude: settings, tools, instructions (GRD-04).
$steering = @('.claude', '.git', '.mcp.json', 'claude.md', 'claude.local.md')

# Drives that hold commands, variables or settings instead of files.
$otherDrives = '(?i)^\s*(alias|function|variable|env|hk\w*|cert|wsman)\s*:|(alias|function|variable|environment|registry|certificate|wsman)::'
# Network paths: the path itself can carry data out, and Windows may send the user's login to that server (GRD-11).
$networkPath = '(?i)^\s*(\\\\|//)|filesystem::'

# --- PowerShell allow list ---
$psRead = @('get-childitem', 'gci', 'ls', 'dir', 'get-item', 'gi', 'get-itemproperty', 'gp', 'get-content', 'gc', 'cat', 'type',
    'select-string', 'sls', 'test-path', 'resolve-path', 'rvpa', 'split-path', 'join-path', 'convert-path', 'cvpa',
    'get-location', 'gl', 'pwd', 'get-filehash', 'get-date', 'get-culture', 'get-member', 'gm',
    'where-object', 'where', '?', 'select-object', 'select', 'sort-object', 'sort', 'group-object', 'group',
    'measure-object', 'measure', 'compare-object', 'compare', 'diff', 'foreach-object', 'foreach', '%',
    'format-table', 'ft', 'format-list', 'fl', 'format-wide', 'fw', 'format-custom', 'fc', 'format-hex', 'fhx',
    'out-string', 'out-host', 'oh', 'out-null', 'write-output', 'echo', 'write', 'write-host',
    'convertto-json', 'convertfrom-json', 'convertto-csv', 'convertfrom-csv', 'import-csv', 'ipcsv',
    'start-sleep', 'sleep')
$psNavigate = @('set-location', 'cd', 'chdir', 'sl', 'push-location', 'pushd', 'pop-location', 'popd')
$psWrite = @('move-item', 'mi', 'move', 'mv', 'copy-item', 'cpi', 'copy', 'cp', 'rename-item', 'rni', 'ren',
    'new-item', 'ni', 'mkdir', 'md')
$psForEach = @('foreach-object', 'foreach', '%')
# Read commands that open a path: every value must be fixed text, so no path to a variable, function or
# alias store can be built at run time. From a pipe they take only files listed by Get-ChildItem or Get-Item.
$psPathReaders = @('get-childitem', 'gci', 'ls', 'dir', 'get-item', 'gi', 'get-itemproperty', 'gp', 'get-content', 'gc',
    'cat', 'type', 'select-string', 'sls', 'test-path', 'resolve-path', 'rvpa', 'convert-path', 'cvpa', 'get-filehash',
    'format-hex', 'fhx', 'import-csv', 'ipcsv')
$psItemSources = @('get-childitem', 'gci', 'ls', 'dir', 'get-item', 'gi')
$psPassThrough = @('where-object', 'where', '?', 'sort-object', 'sort')
$deleteCommands = @('remove-item', 'ri', 'rm', 'rmdir', 'rd', 'del', 'erase', 'clear-content', 'clc', 'remove-itemproperty', 'rp',
    'clear-recyclebin', 'format-volume', 'clear-disk', 'remove-partition', 'initialize-disk')
$shells = @('powershell', 'powershell.exe', 'pwsh', 'pwsh.exe')
$instanceMethods = @('tostring', 'tolower', 'toupper', 'tolowerinvariant', 'toupperinvariant', 'trim', 'trimstart', 'trimend',
    'split', 'substring', 'contains', 'startswith', 'endswith', 'indexof', 'indexofany', 'lastindexof', 'padleft', 'padright',
    'equals', 'compareto', 'gettype', 'gethashcode', 'clone', 'toarray', 'add', 'addrange', 'containskey', 'containsvalue',
    'insert', 'append', 'appendline', 'appendformat', 'normalize', 'match', 'matches', 'ismatch', 'getbytes', 'getstring',
    'getenumerator', 'movenext', 'selectnodes', 'selectsinglenode', 'getelementsbytagname', 'getattribute',
    'getfiles', 'getdirectories', 'getfilesysteminfos', 'enumeratefiles', 'enumeratedirectories',
    'adddays', 'addmonths', 'addyears', 'addhours', 'addminutes', 'addseconds', 'tolocaltime', 'touniversaltime',
    'toshortdatestring', 'tolongdatestring')
$parseMethods = @('parse', 'tryparse')
$newOnly = @('new')
$staticMethods = @{
    'math' = @('*')
    'io.path' = @('combine', 'getfilename', 'getfilenamewithoutextension', 'getextension', 'getdirectoryname', 'getfullpath',
        'ispathrooted', 'hasextension', 'changeextension', 'getpathroot', 'getinvalidfilenamechars', 'getinvalidpathchars')
    'string' = @('join', 'format', 'isnullorempty', 'isnullorwhitespace', 'concat', 'compare', 'equals')
    'regex' = @('match', 'matches', 'ismatch', 'replace', 'split', 'escape', 'unescape')
    'text.regularexpressions.regex' = @('match', 'matches', 'ismatch', 'replace', 'split', 'escape', 'unescape')
    'io.file' = @('readalltext', 'readalllines', 'readallbytes', 'readlines', 'exists', 'getlastwritetime', 'getcreationtime', 'getattributes')
    'io.directory' = @('exists', 'getfiles', 'getdirectories', 'getfilesystementries', 'enumeratefiles', 'enumeratedirectories',
        'enumeratefilesystementries', 'getcurrentdirectory', 'getlastwritetime', 'getparent')
    'datetime' = @('parse', 'parseexact', 'tryparse', 'tryparseexact', 'fromoadate', 'daysinmonth', 'isleapyear', 'new')
    'timespan' = @('fromdays', 'fromhours', 'fromminutes', 'fromseconds', 'frommilliseconds', 'parse', 'new')
    'convert' = @('toint32', 'toint64', 'todouble', 'todecimal', 'tostring', 'toboolean', 'todatetime', 'tobase64string',
        'frombase64string', 'tobyte', 'tochar', 'tosingle')
    'int' = $parseMethods; 'int32' = $parseMethods; 'int64' = $parseMethods; 'long' = $parseMethods; 'double' = $parseMethods
    'decimal' = $parseMethods; 'single' = $parseMethods; 'float' = $parseMethods; 'byte' = $parseMethods
    'char' = @('isdigit', 'isletter', 'iswhitespace', 'isupper', 'islower', 'isletterordigit', 'ispunctuation', 'toupper', 'tolower')
    'text.encoding' = @('getencoding')
    'environment' = @('getfolderpath', 'getenvironmentvariable', 'expandenvironmentvariables')
    'guid' = @('newguid', 'parse')
    'globalization.cultureinfo' = @('getcultureinfo', 'new')
    'uri' = @('escapedatastring', 'unescapedatastring')
    'array' = @('indexof', 'sort', 'reverse')
    'collections.arraylist' = $newOnly; 'collections.generic.list' = $newOnly; 'collections.generic.dictionary' = $newOnly
    'collections.hashtable' = $newOnly; 'collections.generic.hashset' = $newOnly; 'text.stringbuilder' = $newOnly
}
$safeTypes = @($staticMethods.Keys) + @('bool', 'boolean', 'object', 'ordered', 'pscustomobject',
    'psobject', 'hashtable', 'void', 'ref', 'switch', 'text.regularexpressions.regexoptions', 'io.searchoption',
    'stringcomparison', 'globalization.numberstyles')
$riskyVariables = @('executioncontext', 'psdefaultparametervalues', 'psmoduleautoloadingpreference')
# Setting these on a file object changes the file itself.
$fileProperties = @('attributes', 'isreadonly', 'lastwritetime', 'lastwritetimeutc', 'creationtime', 'creationtimeutc',
    'lastaccesstime', 'lastaccesstimeutc')

function Write-Ask([string]$reason) {
    $out = @{ hookSpecificOutput = @{
        hookEventName = 'PreToolUse'
        permissionDecision = 'ask'
        permissionDecisionReason = $reason
    } }
    # Claude Code starts the hook without a window, so the console uses an old code page: send only ASCII.
    $json = $out | ConvertTo-Json -Depth 5 -Compress
    [Console]::Out.Write([regex]::Replace($json, '[^\x00-\x7F]', { param($m) '\u{0:x4}' -f [int][char]$m.Value }))
    exit 0
}

# True only for our Excel/Word reader, judged by the real value of the path (not its written text).
function Test-ReaderScript($e) {
    if (-not ($e -is [StringConstantExpressionAst])) { return $false }
    try { $full = [IO.Path]::GetFullPath($e.Value) } catch { return $false }
    return $full -eq [IO.Path]::GetFullPath((Join-Path $packageRoot 'scripts\lees.ps1'))
}

# 'System.Collections.Generic.List[string]' -> 'collections.generic.list', 'string'
function Get-TypeParts([string]$fullName) {
    return @(($fullName.ToLowerInvariant() -split '[\[\],\s]+') | Where-Object { $_ } | ForEach-Object { $_ -replace '^system\.', '' })
}

# The command name in lower case; a module-qualified name counts as the plain command. $null when not a constant.
function Get-PlainName($c) {
    $name = $c.GetCommandName()
    if (-not $name) { return $null }
    $name = $name.ToLowerInvariant()
    if ($name -match '^microsoft\.powershell\.(management|utility|core)\\(.+)$') { $name = $Matches[2] }
    return $name
}

# A path argument: plain, or text with only environment variables in it ("$env:USERPROFILE\Desktop").
function Test-PathArgument($e) {
    if (Test-PlainArgument $e) { return $true }
    if ($e -is [ExpandableStringExpressionAst]) {
        foreach ($x in $e.NestedExpressions) {
            if (-not ($x -is [VariableExpressionAst] -and $x.VariablePath.DriveName -eq 'env')) { return $false }
        }
        return $true
    }
    return $false
}

# A plain argument is fixed text, a number, a switch, or a list of those. It cannot change at run time.
function Test-PlainArgument($e) {
    if ($e -is [ConstantExpressionAst]) { return $true }
    if ($e -is [ArrayLiteralAst]) {
        foreach ($x in $e.Elements) { if (-not (Test-PlainArgument $x)) { return $false } }
        return $true
    }
    if ($e -is [CommandParameterAst]) { return (-not $e.Argument) -or (Test-PlainArgument $e.Argument) }
    return $false
}

function Test-ParameterName($e, [string[]]$full) {
    if (-not ($e -is [CommandParameterAst]) -or -not $e.ParameterName) { return $false }
    $p = $e.ParameterName.ToLowerInvariant()
    foreach ($f in $full) { if ($f.StartsWith($p)) { return $true } }
    return $false
}

# A full path with a drive letter and nothing that Windows or PowerShell reads in another way (GRD-08).
function Test-FullPath([string]$path) {
    if ($path -cnotmatch '^[A-Za-z]:\\[^\\]' -or $path -match '[\x00-\x1f"<>|*?\[\]~/]') { return $false }
    foreach ($part in $path.Substring(3).Split('\')) {
        if (-not $part -or $part -match '[.\s]$' -or $part.Contains(':')) { return $false }
    }
    return $true
}

function Test-Link([string]$path) {
    try { return [bool]((Get-Item -LiteralPath $path -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) } catch { return $true }
}

# A full path inside the work folder, not through a link, not into a file that steers Claude (GRD-04, GRD-10).
# $exists: $true or $false must match the disk; $null does not care.
function Test-WorkPath([string]$path, $exists) {
    if (-not $workRoot -or -not (Test-FullPath $path)) { return $false }
    if (-not $path.StartsWith($workRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { return $false }
    $parts = $path.Substring($workRoot.Length + 1).Split('\')
    foreach ($part in $parts) { if ($steering -contains $part.ToLowerInvariant()) { return $false } }
    if (Test-Link $workRoot) { return $false }
    $walk = $workRoot
    foreach ($part in $parts) {
        $walk = $walk + '\' + $part
        if (-not (Test-Path -LiteralPath $walk)) { break }
        if (Test-Link $walk) { return $false }
    }
    return ($null -eq $exists) -or ((Test-Path -LiteralPath $path) -eq $exists)
}

# True when a move, copy, rename or new folder has the one strict form of GRD-08.
function Test-StrictWrite($c) {
    $pipe = $c.Parent
    if (-not ($pipe -is [PipelineAst]) -or $pipe.PipelineElements.Count -ne 1 -or $c.Redirections.Count) { return $false }
    if (-not ($pipe.Parent -is [NamedBlockAst]) -or $pipe.Parent.Parent -ne $rootAst) { return $false }
    $elements = $c.CommandElements
    if (-not ($elements[0] -is [StringConstantExpressionAst]) -or ($elements.Count % 2) -ne 1) { return $false }
    $values = @{}
    for ($i = 1; $i -lt $elements.Count; $i += 2) {
        $key = $elements[$i]; $value = $elements[$i + 1]
        if (-not ($key -is [CommandParameterAst]) -or $key.Argument -or -not ($value -is [StringConstantExpressionAst])) { return $false }
        $name = $key.ParameterName.ToLowerInvariant()
        if ($values.ContainsKey($name)) { return $false }
        $values[$name] = $value.Value
    }
    $names = (@($values.Keys) | Sort-Object) -join ','
    switch ($elements[0].Value.ToLowerInvariant()) {
        'copy-item' {
            if ($names -ne 'destination,literalpath' -or -not (Test-FullPath $values.literalpath)) { return $false }
            return (Test-Path -LiteralPath $values.literalpath -PathType Leaf) -and (Test-WorkPath $values.destination $false)
        }
        'move-item' {
            return $names -eq 'destination,literalpath' -and (Test-WorkPath $values.literalpath $true) -and (Test-WorkPath $values.destination $false)
        }
        'rename-item' {
            if ($names -ne 'literalpath,newname' -or $values.newname.Contains('\') -or -not (Test-WorkPath $values.literalpath $true)) { return $false }
            return Test-WorkPath ((Split-Path -Parent $values.literalpath) + '\' + $values.newname) $false
        }
        'new-item' {
            return $names -eq 'itemtype,path' -and $values.itemtype -eq 'Directory' -and (Test-WorkPath $values.path $false)
        }
    }
    return $false
}

function Get-CommandRisk($c) {
    if ($c.InvocationOperator -ne 'Unknown') { return $askOther }
    $name = Get-PlainName $c
    if (-not $name) { return $askOther }
    $elements = @($c.CommandElements | Select-Object -Skip 1)
    if ($shells -contains $name) {
        # Only "powershell [-NoProfile] [-ExecutionPolicy x] -File <our reader> ..." passes, with the path written out.
        $i = 0
        while ($i -lt $elements.Count) {
            $text = $elements[$i].Extent.Text
            if ($text -match '^(?i)-(noprofile|nop|noninteractive|nologo)$') { $i++; continue }
            if ($text -match '^(?i)-(executionpolicy|ep|ex)$') { $i += 2; continue }
            if ($text -match '^(?i)-(f|file)$' -and ($i + 1) -lt $elements.Count -and (Test-ReaderScript $elements[$i + 1])) { return $null }
            break
        }
        return $askOther
    }
    if ($psForEach -contains $name) {
        # ForEach-Object runs only written-out blocks; a name ("foreach Delete") would call that method.
        if (-not ($elements | Where-Object { $_ -is [ScriptBlockExpressionAst] -or $_.Argument -is [ScriptBlockExpressionAst] })) { return $askOther }
        for ($i = 0; $i -lt $elements.Count; $i++) {
            $e = $elements[$i]
            if ($e -is [ScriptBlockExpressionAst]) { continue }
            if ((Test-ParameterName $e @('begin', 'process', 'end', 'remainingscripts')) -and
                (-not $e.Argument -or $e.Argument -is [ScriptBlockExpressionAst])) { continue }
            return $askOther
        }
        return $null
    }
    if ($psPathReaders -contains $name) {
        foreach ($e in $elements) { if (-not (Test-PathArgument $e)) { return $askOther } }
        if ($c.Parent -is [PipelineAst]) {
            $index = $c.Parent.PipelineElements.IndexOf($c)
            for ($k = 0; $k -lt $index; $k++) {
                $up = $c.Parent.PipelineElements[$k]
                if (-not ($up -is [CommandAst])) { return $askOther }
                $upName = Get-PlainName $up
                if ($psPassThrough -contains $upName) { continue }
                if ($psItemSources -notcontains $upName) { return $askOther }
            }
        }
        return $null
    }
    if ($psRead -contains $name) { return $null }
    if ($psNavigate -contains $name) {
        foreach ($e in $elements) { if (-not (Test-PlainArgument $e)) { return $askOther } }
        return $null
    }
    if ($psWrite -contains $name) {
        if (Test-StrictWrite $c) { return $null }
        return $askWrite
    }
    return $askOther
}

function Get-NodeRisk($n) {
    if ($n -is [CommandAst]) { return Get-CommandRisk $n }
    if ($n -is [UsingStatementAst]) { if ($n.UsingStatementKind -ne 'Namespace') { return $askOther }; return $null }
    if ($n -is [FileRedirectionAst]) {
        if ($n.Location -is [VariableExpressionAst] -and $n.Location.VariablePath.UserPath -eq 'null') { return $null }
        return $askOther
    }
    if ($n -is [InvokeMemberExpressionAst]) {
        if (-not ($n.Member -is [StringConstantExpressionAst])) { return $askOther }
        $method = $n.Member.Value.ToLowerInvariant()
        if ($n.Static) {
            if (-not ($n.Expression -is [TypeExpressionAst])) { return $askOther }
            $allowed = $staticMethods[@(Get-TypeParts $n.Expression.TypeName.FullName)[0]]
            if ($allowed -and ($allowed -contains '*' -or $allowed -contains $method)) { return $null }
            return $askOther
        }
        if ($method -eq 'foreach' -or $method -eq 'where') {
            if ($n.Arguments -and $n.Arguments[0] -is [ScriptBlockExpressionAst]) { return $null }
            return $askOther
        }
        if ($instanceMethods -contains $method) { return $null }
        return $askOther
    }
    if ($n -is [TypeExpressionAst] -or $n -is [TypeConstraintAst]) {
        foreach ($part in (Get-TypeParts $n.TypeName.FullName)) { if ($safeTypes -notcontains $part) { return $askOther } }
        return $null
    }
    if ($n -is [BinaryExpressionAst]) {
        if ($n.Operator -eq 'As' -and -not ($n.Right -is [TypeExpressionAst])) { return $askOther }
        return $null
    }
    if ($n -is [VariableExpressionAst]) {
        $plain = $n.VariablePath.UserPath.ToLowerInvariant() -replace '^(global|script|local|private):', ''
        if ($riskyVariables -contains $plain) { return $askOther }
        return $null
    }
    if ($n -is [AssignmentStatementAst]) {
        foreach ($v in $n.Left.FindAll({ param($x) $x -is [VariableExpressionAst] }, $true)) {
            if ($v.VariablePath.IsDriveQualified) { return $askOther }
        }
        if ($n.Left -is [MemberExpressionAst] -and -not ($n.Left.Member -is [StringConstantExpressionAst] -and
            $fileProperties -notcontains $n.Left.Member.Value.ToLowerInvariant())) { return $askOther }
        return $null
    }
    if ($n -is [StringConstantExpressionAst] -or $n -is [ExpandableStringExpressionAst]) {
        if ($n.Value -match $otherDrives -or $n.Value -match $networkPath) { return $askOther }
    }
    return $null
}

# Returns $askDelete, $askOther, $askUnreadable or $null for one PowerShell command line.
function Get-PowerShellRisk([string]$command) {
    $tokens = $null; $errors = $null
    $ast = [Parser]::ParseInput($command, [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) { return $askUnreadable }
    if ($ast.ScriptRequirements) { return $askOther }
    $script:rootAst = $ast
    $nodes = @($ast.FindAll({ $true }, $true))
    # A delete anywhere gets the delete message.
    foreach ($n in $nodes) {
        if ($n -is [CommandAst] -and $deleteCommands -contains (Get-PlainName $n)) { return $askDelete }
        if ($n -is [InvokeMemberExpressionAst] -and $n.Member -is [StringConstantExpressionAst] -and
            $n.Member.Value -like 'delete*') { return $askDelete }
    }
    foreach ($n in $nodes) {
        $risk = Get-NodeRisk $n
        if ($risk) { return $risk }
    }
    return $null
}

# --- Bash: every command asks ---
# The pattern only picks the clearer message for a delete; it is no safety check.
$bashDelete = '(?i)(^|[\s;&|(`{"''\[!/\\])(rm|rmdir|rd|del|erase|unlink|shred|truncate)(\.exe)?(\s|$|[;)}"''\]])|-delete\b'
$askBash = 'Bewaking: Claude wil een opdracht in Bash uitvoeren. Die kan ik niet nakijken. Mag dat?'
function Get-BashRisk([string]$command) {
    if ($command -match $bashDelete) { return $askDelete }
    return $askBash
}

try {
    # The work folder is the project folder Claude Code gives the hook; without a clean one every write asks.
    $workRoot = $null
    if ($env:CLAUDE_PROJECT_DIR -and (Test-FullPath $env:CLAUDE_PROJECT_DIR)) { $workRoot = $env:CLAUDE_PROJECT_DIR }
    $stdin = New-Object IO.StreamReader ([Console]::OpenStandardInput()), (New-Object Text.UTF8Encoding $false)
    $in = $stdin.ReadToEnd() | ConvertFrom-Json
    $tool = $in.tool_name
    if (-not ($tool -is [string]) -or -not $tool) { Write-Ask $askUnreadable }
    if ($tool.StartsWith('mcp__')) {
        # The server part may be written in any case, with or without _ or -; the read tool name must match exactly.
        $read = '^mcp__(?i:(?:(?!__)[\w-])*?microsoft[_-]?365)__(' + ($readTools -join '|') + ')\z'
        if ($tool -cmatch $read) { exit 0 }
        Write-Ask "Bewaking: '$tool' is geen lees-actie in Outlook. Mag dat?"
    }
    # Every file read is free, so a hidden order in a document could send data out through the web (GRD-12).
    if ($tool -eq 'WebFetch' -or $tool -eq 'WebSearch') { Write-Ask $askWeb }
    if ($fileTools -contains $tool) {
        $path = $in.tool_input.file_path
        if ($tool -eq 'NotebookEdit') { $path = $in.tool_input.notebook_path }
        if (-not ($path -is [string])) { Write-Ask $askUnreadable }
        $path = $path.Replace('/', '\')
        # The work folder's own CLAUDE.md holds the user's Afspraken; rule 12 writes it after his yes.
        $own = $workRoot -and $path -eq ($workRoot + '\CLAUDE.md') -and -not (Test-Link $workRoot) -and
            -not ((Test-Path -LiteralPath $path) -and (Test-Link $path))
        if ($own -or (Test-WorkPath $path $null)) { exit 0 }
        Write-Ask ($askFile -f $path)
    }
    if ($tool -eq 'Bash' -or $tool -eq 'PowerShell') {
        $command = $in.tool_input.command
        if (-not ($command -is [string])) { Write-Ask $askUnreadable }
        if ($tool -eq 'PowerShell') { $risk = Get-PowerShellRisk $command } else { $risk = Get-BashRisk $command }
        if ($risk) { Write-Ask $risk }
    }
    exit 0
} catch {
    Write-Ask $askUnreadable
}
