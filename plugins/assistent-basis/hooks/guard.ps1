using namespace System.Management.Automation.Language
# Guard (PreToolUse on Bash, PowerShell and every MCP tool). It never denies: the user decides at the prompt.
# MCP: Microsoft 365 read, search and download go on; every other MCP tool asks, drafts too (GRD-05).
# PowerShell commands use an allow list (GRD-07). A command passes only when every part of it is known to read,
# list, search, move, copy or make a folder. Everything else asks: deletes (GRD-03), other programs and scripts,
# commands named at run time, methods and types outside the list, writing with >, and paths on non-file drives.
# Moves, copies, renames and new items pass only inside the work folder, never into its .claude or CLAUDE.md
# (GRD-02); copying in from anywhere is a read and passes. Bash: every command asks, because a hand-made Bash
# reader missed quoting tricks in two reviews. Input it cannot read or parse asks (GRD-06).
# Windows PowerShell 5.1; ASCII only.
$ErrorActionPreference = 'Stop'
$readTools = @(
    'outlook_email_search', 'read_resource', 'sharepoint_search', 'sharepoint_folder_search',
    'search_people', 'outlook_calendar_search', 'get_me', 'get_granted_scopes'
)
$askDelete = 'Bewaking: Claude wil iets verwijderen. Mag dat?'
$askOther = 'Bewaking: Claude wil iets doen dat niet op de lijst van veilige acties staat. Dat kan bestanden wijzigen of wissen. Mag dat?'
$askUnreadable = 'Bewaking: deze actie is niet te lezen. Mag ze toch door?'
$packageRoot = Split-Path -Parent $PSScriptRoot
$script:cwd = (Get-Location).Path
$script:werkmap = $null

# Names that are never written, also inside the work folder: Claude settings and memory, start-up files, tool
# settings that can run programs (.git, .vscode, .ssh), and shortcuts.
$writeTargets = '(?i)(^|[\\/])(\.claude|\.bashrc|\.bash_profile|\.bash_login|\.profile|\.zshrc|\.config|\.git|\.gitconfig|\.ssh|\.vscode)([\\/]|$)' +
    '|profile\.ps1$|[\\/]start menu[\\/]programs[\\/]startup([\\/]|$)|[\\/](windowspowershell|powershell)([\\/]|$)' +
    '|(^|[\\/])claude\.md$|\.(url|lnk)$'
# Drives that hold commands, variables or settings instead of files.
$otherDrives = '(?i)^\s*(alias|function|variable|env|hk\w*|cert|wsman)\s*:|(alias|function|variable|environment|registry|certificate|wsman)::'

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
# Parameters of the write commands: which value is a source, a target or a new name. Anything else asks.
$commonValues = @('erroraction', 'ea', 'warningaction', 'wa', 'informationaction', 'infa', 'errorvariable', 'ev',
    'warningvariable', 'wv', 'informationvariable', 'iv', 'outvariable', 'ov', 'outbuffer', 'ob', 'pipelinevariable', 'pv')
$commonSwitches = @('verbose', 'vb', 'debug', 'db', 'whatif', 'wi', 'confirm', 'cf')
$writeParams = @{
    'copy'   = @{ source = @('path', 'literalpath', 'lp', 'pspath'); target = @('destination'); name = @()
                  pattern = @('filter', 'include', 'exclude'); switch = @('recurse', 'force', 'container', 'passthru')
                  position = @('source', 'target') }
    'move'   = @{ source = @('path', 'literalpath', 'lp', 'pspath'); target = @('destination'); name = @()
                  pattern = @('filter', 'include', 'exclude'); switch = @('force', 'passthru'); position = @('source', 'target') }
    'rename' = @{ source = @('path', 'literalpath', 'lp', 'pspath'); target = @(); name = @('newname')
                  pattern = @(); switch = @('force', 'passthru'); position = @('source', 'name') }
    'new'    = @{ source = @(); target = @('path'); name = @('name'); pattern = @('itemtype', 'type', 'value')
                  switch = @('force'); position = @('target') }
}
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
    'math' = @('*'); 'io.path' = @('*')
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

# Windows drops trailing dots and spaces in each part of a path.
function Get-TrimmedPath([string]$full) {
    return (($full -split '\\') | ForEach-Object { $_.TrimEnd('.', ' ') }) -join '\'
}

# Full paths for one path as written, from the current folder; wildcards are filled in from the disk.
# $null when the path cannot be checked: a short 8.3 name (CLAUDE~1), a file stream (a.txt:x), or bad text.
function Resolve-Paths([string]$path) {
    $p = $path.Trim()
    if (-not $p -or $p -match '~\d' -or $p.Substring([math]::Min(2, $p.Length)).Contains(':')) { return $null }
    if (-not [IO.Path]::IsPathRooted($p)) { $p = $script:cwd.TrimEnd('\') + '\' + $p }
    try {
        if ($p.IndexOfAny([char[]]'*?[') -ge 0) {
            return ,@(Resolve-Path -Path $p -ErrorAction SilentlyContinue | ForEach-Object { Get-TrimmedPath $_.ProviderPath })
        }
        return ,@(Get-TrimmedPath ([IO.Path]::GetFullPath($p)))
    } catch { return $null }
}

# True when a full path lies inside the work folder and is not one of the protected names there.
function Test-InWerkmap([string]$full) {
    if (-not $script:werkmap) { return $false }
    $root = (Get-TrimmedPath $script:werkmap).TrimEnd('\')
    if (-not $full.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { return $false }
    return -not ($full.Substring($root.Length) -match $writeTargets)
}

# True when a folder holds a protected name or a link (a junction can point anywhere), or is too big to check.
function Test-HoldsProtected([string]$dir) {
    if (-not [IO.Directory]::Exists($dir)) { return $false }
    $items = @(Get-ChildItem -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue | Select-Object -First 2001)
    if ($items.Count -gt 2000) { return $true }
    foreach ($item in $items) {
        if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { return $true }
        if ($item.FullName.Substring($dir.Length) -match $writeTargets) { return $true }
    }
    return $false
}

# Checks one move, copy, rename or new item. Every value must be plain text; the command may not take items from a
# pipe. Sources of a move or rename, and every target, must lie inside the work folder; a copied folder may not
# hold protected names; a new item is a file or a folder, never a link.
function Get-WriteRisk($c, [string]$name, $elements) {
    if ($c.Parent -is [PipelineAst] -and $c.Parent.PipelineElements.IndexOf($c) -gt 0) { return $askOther }
    $kind = switch -regex ($name) {
        '^(copy-item|cpi|copy|cp)$' { 'copy' }
        '^(move-item|mi|move|mv)$' { 'move' }
        '^(rename-item|rni|ren)$' { 'rename' }
        default { 'new' }
    }
    $spec = $writeParams[$kind]
    $values = @{ source = @(); target = @(); name = @(); pattern = @() }
    $position = 0; $pending = $null
    foreach ($e in $elements) {
        if (-not (Test-PlainArgument $e)) { return $askOther }
        if ($e -is [CommandParameterAst]) {
            $p = $e.ParameterName.ToLowerInvariant()
            $role = $null
            foreach ($r in @('source', 'target', 'name', 'pattern')) { foreach ($full in $spec[$r]) { if ($full.StartsWith($p)) { $role = $r } } }
            if (-not $role) { foreach ($full in $commonValues) { if ($full -eq $p) { $role = 'pattern' } } }
            if (-not $role) {
                $isSwitch = $false
                foreach ($full in ($spec['switch'] + $commonSwitches)) { if ($full.StartsWith($p)) { $isSwitch = $true } }
                if ($isSwitch) { continue }
                return $askOther
            }
            if ($e.Argument) { $values[$role] += @($e.Argument.FindAll({ param($x) $x -is [ConstantExpressionAst] }, $true) | ForEach-Object { [string]$_.Value }) }
            else { $pending = $role }
            continue
        }
        $texts = @($e.FindAll({ param($x) $x -is [ConstantExpressionAst] }, $true) | ForEach-Object { [string]$_.Value })
        if ($pending) { $values[$pending] += $texts; $pending = $null; continue }
        if ($position -ge $spec['position'].Count) { return $askOther }
        $values[$spec['position'][$position]] += $texts
        $position++
    }
    if ($pending) { return $askOther }
    if ($kind -eq 'new') {
        foreach ($v in $values['pattern']) { if ($v -match '^(?i)(junction|symboliclink|hardlink)$') { return $askOther } }
        if ($values['target'].Count -eq 0) { $values['target'] = @('.') }
    }
    if ($kind -eq 'copy' -or $kind -eq 'move') { if ($values['target'].Count -eq 0) { $values['target'] = @('.') } }
    if ($values['target'] | Where-Object { $_.IndexOfAny([char[]]'*?[') -ge 0 }) { return $askOther }
    $sources = @()
    foreach ($s in $values['source']) {
        $found = Resolve-Paths $s
        if ($null -eq $found) { return $askOther }
        foreach ($f in $found) {
            if ($kind -ne 'copy' -and -not (Test-InWerkmap $f)) { return $askOther }
            if (Test-HoldsProtected $f) { return $askOther }
            $sources += $f
        }
    }
    foreach ($n in $values['name']) {
        if ($n.IndexOfAny([char[]]'\/:*?') -ge 0 -or $n -match $writeTargets) { return $askOther }
    }
    foreach ($tgt in $values['target']) {
        $found = Resolve-Paths $tgt
        if ($null -eq $found -or $found.Count -ne 1) { return $askOther }
        $full = $found[0]
        if (-not (Test-InWerkmap $full)) { return $askOther }
        foreach ($n in $values['name']) { if (-not (Test-InWerkmap ($full.TrimEnd('\') + '\' + $n))) { return $askOther } }
        if ([IO.Directory]::Exists($full)) {
            foreach ($s in $sources) { if (-not (Test-InWerkmap ($full.TrimEnd('\') + '\' + (Split-Path -Leaf $s)))) { return $askOther } }
        }
    }
    if ($kind -eq 'rename') {
        foreach ($s in $sources) { foreach ($n in $values['name']) { if (-not (Test-InWerkmap ((Split-Path -Parent $s) + '\' + $n))) { return $askOther } } }
    }
    return $null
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

function Get-CommandRisk($c) {
    if ($c.InvocationOperator -ne 'Unknown') { return $askOther }
    $name = Get-PlainName $c
    if (-not $name) { return $askOther }
    $elements = @($c.CommandElements | Select-Object -Skip 1)
    if ($shells -contains $name) {
        # Only "powershell [-NoProfile] [-ExecutionPolicy x] -File <script in this package> ..." passes.
        $rest = @($elements | ForEach-Object { $_.Extent.Text.Trim('"', "'") })
        $i = 0; $ours = $false
        while ($i -lt $rest.Count) {
            if ($rest[$i] -match '^(?i)-(noprofile|nop|noninteractive|nologo)$') { $i++; continue }
            if ($rest[$i] -match '^(?i)-(executionpolicy|ep|ex|windowstyle|w)$') { $i += 2; continue }
            if ($rest[$i] -match '^(?i)-(f|file)$' -and ($i + 1) -lt $rest.Count) { $ours = Test-PackageScript $rest[$i + 1] }
            break
        }
        if ($ours) { return $null }
        return $askOther
    }
    if ($psForEach -contains $name) {
        # ForEach-Object runs only written-out blocks; a name ("foreach Delete") would call that method.
        for ($i = 0; $i -lt $elements.Count; $i++) {
            $e = $elements[$i]
            if ($e -is [ScriptBlockExpressionAst]) { continue }
            if ((Test-ParameterName $e @('begin', 'process', 'end', 'remainingscripts')) -and
                (-not $e.Argument -or $e.Argument -is [ScriptBlockExpressionAst])) { continue }
            return $askOther
        }
        return $null
    }
    if ($psRead -contains $name) { return $null }
    if ($psNavigate -contains $name) {
        foreach ($e in $elements) { if (-not (Test-PlainArgument $e)) { return $askOther } }
        # A folder change into a protected folder asks, so a later relative write is never made from there.
        foreach ($s in @($elements | ForEach-Object { $_.FindAll({ param($x) $x -is [StringConstantExpressionAst] }, $true) })) {
            $found = Resolve-Paths $s.Value
            if ($null -eq $found) { return $askOther }
            foreach ($f in $found) { if ($f -match $writeTargets) { return $askOther } }
        }
        return $null
    }
    if ($psWrite -contains $name) { return Get-WriteRisk $c $name $elements }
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
        return $null
    }
    if ($n -is [StringConstantExpressionAst] -or $n -is [ExpandableStringExpressionAst]) {
        if ($n.Value -match $otherDrives) { return $askOther }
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
    # A folder change and a write in one command: the write's relative paths cannot be checked.
    $names = @($nodes | Where-Object { $_ -is [CommandAst] } | ForEach-Object { Get-PlainName $_ })
    if (@($names | Where-Object { $psNavigate -contains $_ }).Count -gt 0 -and
        @($names | Where-Object { $psWrite -contains $_ }).Count -gt 0) { return $askOther }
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
        if ($in.cwd -is [string] -and $in.cwd -and [IO.Path]::IsPathRooted($in.cwd)) { $script:cwd = $in.cwd }
        # The work folder is Claude Code's project folder; without it, the current folder.
        $script:werkmap = $script:cwd
        if ($env:CLAUDE_PROJECT_DIR -and [IO.Path]::IsPathRooted($env:CLAUDE_PROJECT_DIR)) { $script:werkmap = $env:CLAUDE_PROJECT_DIR }
        if (-not ($command -is [string])) { Write-Ask $askUnreadable }
        if ($tool -eq 'PowerShell') { $risk = Get-PowerShellRisk $command } else { $risk = Get-BashRisk $command }
        if ($risk) { Write-Ask $risk }
    }
    exit 0
} catch {
    Write-Ask $askUnreadable
}
