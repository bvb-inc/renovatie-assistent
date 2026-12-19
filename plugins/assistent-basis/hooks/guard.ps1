using namespace System.Management.Automation.Language
# Guard (PreToolUse on Bash, PowerShell, Claude's file and web tools, and every MCP tool). It never denies: the user
# decides at the prompt. The install allows all PowerShell (Q1) and Claude's edit tools in the work folder (Q4), so for
# both this guard is the only check: the work folder's CLAUDE.md and a Write over an existing file always ask.
# MCP: Microsoft 365 read, search and download go on, except mail: reading, searching or downloading mail asks
# (Q12); every other MCP tool asks, drafts too (GRD-05).
# PowerShell commands use an allow list (GRD-07). A command passes only when every part of it is known to read,
# list or search. Everything else asks: deletes (GRD-03), copies and moves (GRD-08), other programs and scripts,
# web and mail commands, commands named at run time, methods and types outside the list, writing with >, paths on
# non-file drives, network paths (GRD-11) and paths with a backtick escape. Read commands take only fixed paths.
# Two package scripts pass with fixed text only: the Excel/Word reader, and the write script with the project folder
# as -Werkmap; the write script checks every step itself when it runs (GRD-08). Undo asks.
# Claude's own write and edit tools pass only inside the work folder, never through a link or into a file that steers
# Claude (GRD-09, GRD-10, GRD-04). The web tools and Monitor always ask (GRD-12). Bash: every command asks.
# Input it cannot read or parse asks (GRD-06); a guard that fails blocks the call (hooks.json). PowerShell 5.1; ASCII.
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
$askMemory = 'Bewaking: Claude wil een afspraak in CLAUDE.md zetten of wijzigen. Die geldt voor elk volgend gesprek. Mag dat?'
$askOverwrite = 'Bewaking: Claude wil een bestaand bestand helemaal overschrijven: {0}. Mag dat?'
$fileTools = @('Write', 'Edit', 'MultiEdit', 'NotebookEdit')
$askWeb = 'Bewaking: Claude wil iets op internet opzoeken of openen. Zo kan ook informatie naar buiten gaan. Mag dat?'
$askMail = 'Bewaking: Claude wil je mail lezen of doorzoeken. Mag dat?'
$packageRoot = Split-Path -Parent $PSScriptRoot
# Names of files and folders that steer Claude: settings, tools, instructions (GRD-04).
$steering = @('.claude', '.git', '.mcp.json', 'claude.md', 'claude.local.md', 'agents.md', 'assistent.db')

# Drives that hold commands, variables or settings instead of files.
$otherDrives = '(?i)^\s*(alias|function|variable|env|hk\w*|cert|wsman)\s*:|(alias|function|variable|environment|registry|certificate|wsman)::'
# Network paths: the path itself can carry data out, and Windows may send the user's login to that server (GRD-11).
# .NET reads \\x, \/x, /\x and //x as \\x, and \??\UNC\ as a network path too (fourth review).
$networkPath = '(?i)^\s*[\\/]{2}|^\s*\\\?\?\\|filesystem::'
$fileTypes = @('io.file', 'io.directory')
$policies = @('bypass', 'remotesigned', 'unrestricted', 'allsigned', 'restricted', 'default', 'undefined')
# Files that make Windows contact a server by itself through an icon or link path (fifth review, GRD-11).
$contactFiles = '(?i)\.(url|lnk|scf|library-ms|searchconnector-ms|website)$|^desktop\.ini$'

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
    'format-hex', 'fhx', 'import-csv', 'ipcsv', 'join-path', 'split-path')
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

# Text that reads the same in Windows PowerShell 5.1 and PowerShell 7 (no backtick escape such as `u{5c}), and is
# no network path (GRD-07, GRD-11).
# Empty text and a double quote are not clean: Windows PowerShell 5.1 drops an empty argument and splits one at a
# double quote, so the arguments would shift.
function Test-CleanText($e) {
    $value = [string]$e.Value
    return -not $e.Extent.Text.Contains('`') -and -not ($value -match $networkPath) -and $value -ne '' -and -not $value.Contains('"')
}

# True only for one of our package scripts, written as its full real path.
function Test-PackageScript($e, [string]$file) {
    if (-not ($e -is [StringConstantExpressionAst]) -or -not (Test-CleanText $e) -or -not (Test-FullPath $e.Value)) { return $false }
    return [string]::Equals($e.Value, [IO.Path]::GetFullPath((Join-Path $packageRoot "scripts\$file")), [StringComparison]::OrdinalIgnoreCase)
}

function Test-FixedArguments($list) {
    foreach ($e in $list) { if (-not (Test-PlainArgument $e)) { return $false } }
    return $true
}

# The write script gets the project folder as -Werkmap and only fixed text; it checks each step itself (GRD-08).
function Test-WriteArguments($list) {
    if (-not $workRoot -or $list.Count -lt 2) { return $false }
    if (-not ($list[0] -is [CommandParameterAst]) -or $list[0].ParameterName -ne 'Werkmap' -or $list[0].Argument) { return $false }
    foreach ($e in @($list | Select-Object -Skip 1)) {
        if (-not ($e -is [StringConstantExpressionAst]) -or -not (Test-CleanText $e)) { return $false }
    }
    # Character by character: a culture compare treats a soft hyphen as nothing (fifth review).
    return [string]::Equals($list[1].Value, $workRoot, [StringComparison]::OrdinalIgnoreCase)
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
        # One environment variable, right at the start, whose value is a full local path: an empty or odd value in
        # front of "\\host" would build a network path at run time (fifth review).
        if ($e.NestedExpressions.Count -ne 1 -or -not (Test-CleanText $e)) { return $false }
        $x = $e.NestedExpressions[0]
        if (-not ($x -is [VariableExpressionAst] -and $x.VariablePath.DriveName -eq 'env')) { return $false }
        if ($x.Extent.StartOffset -ne $e.Extent.StartOffset + 1) { return $false }
        $value = [Environment]::GetEnvironmentVariable(($x.VariablePath.UserPath -replace '^env:', ''))
        return $value -and (Test-FullPath $value)
    }
    return $false
}

# A plain argument is fixed text, a number, a switch, or a list of those. It cannot change at run time.
function Test-PlainArgument($e) {
    if ($e -is [ConstantExpressionAst]) { return Test-CleanText $e }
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

# A full path inside the work folder, not through a link, not into a file that steers Claude (GRD-04, GRD-09, GRD-10).
function Test-WorkPath([string]$path) {
    if (-not $workRoot -or -not (Test-FullPath $path)) { return $false }
    if (-not $path.StartsWith($workRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { return $false }
    $parts = $path.Substring($workRoot.Length + 1).Split('\')
    foreach ($part in $parts) { if ($steering -contains $part.ToLowerInvariant() -or $part -match $contactFiles) { return $false } }
    if (Test-Link $workRoot) { return $false }
    $walk = $workRoot
    foreach ($part in $parts) {
        $walk = $walk + '\' + $part
        if (-not (Test-Path -LiteralPath $walk)) { break }
        if (Test-Link $walk) { return $false }
    }
    return $true
}

function Get-CommandRisk($c) {
    if ($c.InvocationOperator -ne 'Unknown') { return $askOther }
    $name = Get-PlainName $c
    if (-not $name) { return $askOther }
    $elements = @($c.CommandElements | Select-Object -Skip 1)
    if ($shells -contains $name) {
        # Only "powershell [-NoProfile] [-ExecutionPolicy x] -File <our reader or write script> <fixed text>" passes.
        $i = 0
        while ($i -lt $elements.Count) {
            $text = $elements[$i].Extent.Text
            if ($text -match '^(?i)-(noprofile|nop|noninteractive|nologo)$') { $i++; continue }
            if ($text -match '^(?i)-(executionpolicy|ep|ex)$') {
                # Only a plain policy word: a list or a built value could hand powershell a -Command (fifth review).
                $policy = $elements[$i + 1]
                if (-not ($policy -is [StringConstantExpressionAst]) -or
                    -not ($policies | Where-Object { [string]::Equals($_, $policy.Value, [StringComparison]::OrdinalIgnoreCase) })) { break }
                $i += 2; continue
            }
            if ($text -match '^(?i)-(f|file)$' -and ($i + 1) -lt $elements.Count) {
                $rest = @($elements | Select-Object -Skip ($i + 2))
                if ((Test-PackageScript $elements[$i + 1] 'lees.ps1') -and (Test-FixedArguments $rest)) { return $null }
                if ((Test-PackageScript $elements[$i + 1] 'schrijf.ps1') -and (Test-WriteArguments $rest)) { return $null }
            }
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
    # Writes go through our write script, which checks each step when it runs (GRD-08).
    if ($psWrite -contains $name) { return $askWrite }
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
            $type = @(Get-TypeParts $n.Expression.TypeName.FullName)[0]
            $allowed = $staticMethods[$type]
            if (-not ($allowed -and ($allowed -contains '*' -or $allowed -contains $method))) { return $askOther }
            # File and folder methods take only fixed paths, so no network path is built at run time (GRD-11).
            if ($fileTypes -contains $type) { foreach ($a in $n.Arguments) { if (-not (Test-PathArgument $a)) { return $askOther } } }
            return $null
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
        if ($tool -cmatch $read) {
            # Reading, searching or downloading mail asks (Q12, 19 Dec). A resource passes only with a uri of a known
            # non-message kind (files, drives, sites, pages, calendar); mail, chats, transcripts and the rest ask.
            $uri = $in.tool_input.uri
            $isMail = ($Matches[1] -eq 'outlook_email_search') -or
                ($Matches[1] -eq 'read_resource' -and -not ($uri -is [string] -and $uri -match '^(file|drive|site|page|calendar):'))
            if ($isMail) { Write-Ask $askMail }
            exit 0
        }
        Write-Ask "Bewaking: '$tool' is geen lees-actie in Outlook. Mag dat?"
    }
    # Every file read is free, so a hidden order in a document could send data out through the web (GRD-12).
    if ($tool -eq 'WebFetch' -or $tool -eq 'WebSearch') { Write-Ask $askWeb }
    # Monitor runs a shell command in the background, like Bash (GRD-12).
    if ($tool -eq 'Monitor') { Write-Ask $askBash }
    if ($fileTools -contains $tool) {
        $path = $in.tool_input.file_path
        if ($tool -eq 'NotebookEdit') { $path = $in.tool_input.notebook_path }
        if (-not ($path -is [string])) { Write-Ask $askUnreadable }
        $path = $path.Replace('/', '\')
        # The work folder's own CLAUDE.md steers every later session: the user confirms each Afspraak (Q4 review).
        if ($workRoot -and [string]::Equals($path, $workRoot + '\CLAUDE.md', [StringComparison]::OrdinalIgnoreCase)) { Write-Ask $askMemory }
        if (-not (Test-WorkPath $path)) { Write-Ask ($askFile -f $path) }
        # Write replaces a whole file; like the write script, it never overwrites without a question.
        if ($tool -eq 'Write' -and (Test-Path -LiteralPath $path)) { Write-Ask ($askOverwrite -f $path) }
        exit 0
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
