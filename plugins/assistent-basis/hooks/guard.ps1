using namespace System.Management.Automation.Language
# Guard (PreToolUse on Bash, PowerShell and every MCP tool). It never denies: the user decides at the prompt.
# MCP: Microsoft 365 read, search and download go on; every other MCP tool asks, drafts too (GRD-05).
# Shell commands use an allow list (GRD-07). A command passes only when every part of it is known to read, list,
# search, move, copy or make a folder. Everything else asks: deletes (GRD-03), other programs and scripts, commands
# named at run time, methods and types outside the list, writing with >, paths on non-file drives, and copies or
# moves into start-up files. Input it cannot read or parse asks (GRD-06). Windows PowerShell 5.1; ASCII only.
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

# Paths that must never be written by a copy, move or new item: start-up files, Claude settings, shortcuts.
$writeTargets = '(?i)(^|[\\/])(\.claude|\.bashrc|\.bash_profile|\.bash_login|\.profile|\.zshrc|\.config)([\\/]|$)' +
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
$psFilter = @('where-object', 'where', '?')
# Only these may feed items into a move, copy, rename or new item: they give real files, not text from a file.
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

# True when a path is a start-up file, Claude's settings or a shortcut: as written, resolved from the current
# folder (trailing dots and spaces dropped, as Windows does), or after its wildcards are filled in.
# A short 8.3 name (CLAUDE~1) or a path that cannot be read counts as protected.
function Test-ProtectedPath([string]$path) {
    $p = $path.Trim()
    if (-not $p) { return $false }
    if ($p -match '~\d') { return $true }
    if ($p -match $writeTargets) { return $true }
    if ($p -match '^/([A-Za-z])(/|$)') { $p = $Matches[1] + ':\' + $p.Substring([math]::Min(3, $p.Length)) }
    if ($p -eq '~' -or $p.StartsWith('~/') -or $p.StartsWith('~\')) { $p = $env:USERPROFILE + $p.Substring(1) }
    $p = $p.Replace('/', '\')
    if ($p.IndexOfAny([char[]]'*?[') -ge 0) {
        $pattern = $p
        if (-not [IO.Path]::IsPathRooted($p)) { $pattern = $script:cwd.TrimEnd('\') + '\' + $p }
        foreach ($candidate in @($pattern, (Split-Path -Parent $pattern))) {
            if (-not $candidate) { continue }
            foreach ($f in @(Resolve-Path -Path $candidate -ErrorAction SilentlyContinue)) { if ($f.ProviderPath -match $writeTargets) { return $true } }
        }
        return $false
    }
    try { $full = [IO.Path]::GetFullPath([IO.Path]::Combine($script:cwd, $p)) } catch { return $true }
    $full = (($full -split '\\') | ForEach-Object { $_.TrimEnd('.', ' ') }) -join '\'
    return [bool]($full -match $writeTargets)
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
        foreach ($s in @($elements | ForEach-Object { $_.FindAll({ param($x) $x -is [StringConstantExpressionAst] }, $true) })) {
            if (Test-ProtectedPath $s.Value) { return $askOther }
        }
        return $null
    }
    if ($psWrite -contains $name) {
        $rename = @('rename-item', 'rni', 'ren') -contains $name
        for ($i = 0; $i -lt $elements.Count; $i++) {
            $e = $elements[$i]
            if (Test-PlainArgument $e) { continue }
            # Rename-Item -NewName { ... } only renames inside the same folder.
            if ($rename -and $e -is [ScriptBlockExpressionAst] -and $i -gt 0 -and (Test-ParameterName $elements[$i - 1] @('newname'))) { continue }
            if ($rename -and (Test-ParameterName $e @('newname')) -and $e.Argument -is [ScriptBlockExpressionAst]) { continue }
            return $askOther
        }
        foreach ($s in @($elements | ForEach-Object { $_.FindAll({ param($x) $x -is [StringConstantExpressionAst] }, $true) })) {
            if (Test-ProtectedPath $s.Value) { return $askOther }
        }
        # Items from a pipe must be real files from Get-ChildItem or Get-Item with plain, safe paths;
        # Where-Object and Sort-Object only pass them on. Text from a file (Get-Content) never feeds a write.
        if ($c.Parent -is [PipelineAst]) {
            $index = $c.Parent.PipelineElements.IndexOf($c)
            for ($k = 0; $k -lt $index; $k++) {
                $up = $c.Parent.PipelineElements[$k]
                if (-not ($up -is [CommandAst])) { return $askOther }
                $upName = Get-PlainName $up
                if ($psPassThrough -contains $upName) { continue }
                if ($psItemSources -notcontains $upName) { return $askOther }
                $upElements = @($up.CommandElements | Select-Object -Skip 1)
                foreach ($e in $upElements) { if (-not (Test-PlainArgument $e)) { return $askOther } }
                foreach ($s in @($upElements | ForEach-Object { $_.FindAll({ param($x) $x -is [StringConstantExpressionAst] }, $true) })) {
                    if (Test-ProtectedPath $s.Value) { return $askOther }
                }
            }
        }
        return $null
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

# --- Bash allow list ---
$bashAllowed = @('ls', 'cat', 'head', 'tail', 'grep', 'egrep', 'fgrep', 'wc', 'sort', 'cut', 'tr', 'echo', 'printf', 'pwd', 'cd',
    'find', 'stat', 'basename', 'dirname', 'realpath', 'readlink', 'du', 'df', 'diff', 'cmp', 'md5sum', 'sha1sum',
    'sha256sum', 'test', '[', 'true', 'false', 'mv', 'cp', 'mkdir', 'touch', 'which', 'column', 'nl', 'tac', 'rev', 'seq', 'sleep',
    'od', 'strings')
# sort runs a program with --compress-program and writes with -o or --output, also when shortened: only these pass.
$bashSortSafe = @('--reverse', '--numeric-sort', '--unique', '--ignore-case', '--general-numeric-sort', '--human-numeric-sort',
    '--version-sort', '--month-sort', '--stable', '--dictionary-order', '--ignore-leading-blanks', '--zero-terminated',
    '--key', '--field-separator')
$bashDelete = @('rm', 'rmdir', 'unlink', 'shred', 'truncate', 'del', 'erase', 'rd')
$bashKeywords = @('if', 'then', 'else', 'elif', 'do', 'while', 'until', 'fi', 'done', '!', '{', '}')
$bashSeparators = ";&|`n`r"

# Splits one Bash part into words on spaces outside quotes; words keep their quotes.
function Split-BashWords([string]$text) {
    $words = New-Object 'System.Collections.Generic.List[string]'
    $cur = New-Object Text.StringBuilder; $quote = [char]0; $has = $false
    foreach ($ch in $text.ToCharArray()) {
        if ($quote -ne [char]0) { [void]$cur.Append($ch); if ($ch -eq $quote) { $quote = [char]0 }; continue }
        if ($ch -eq [char]39 -or $ch -eq [char]34) { $quote = $ch; [void]$cur.Append($ch); $has = $true; continue }
        if ([char]::IsWhiteSpace($ch)) { if ($has) { $words.Add($cur.ToString()); [void]$cur.Clear(); $has = $false }; continue }
        [void]$cur.Append($ch); $has = $true
    }
    if ($has) { $words.Add($cur.ToString()) }
    return $words.ToArray()
}

# A Bash word as Bash sees it: quotes and backslash escapes removed ('-de"lete" and -\delete are -delete).
function Get-BashLiteral([string]$word) {
    $sb = New-Object Text.StringBuilder; $quote = [char]0
    for ($i = 0; $i -lt $word.Length; $i++) {
        $ch = $word[$i]
        if ($quote -eq [char]39) { if ($ch -eq [char]39) { $quote = [char]0 } else { [void]$sb.Append($ch) }; continue }
        if ($quote -eq [char]34) {
            if ($ch -eq [char]34) { $quote = [char]0; continue }
            if ($ch -eq '\' -and ($i + 1) -lt $word.Length -and ('"\$`').Contains([string]$word[$i + 1])) { $i++; [void]$sb.Append($word[$i]); continue }
            [void]$sb.Append($ch); continue
        }
        if ($ch -eq [char]39 -or $ch -eq [char]34) { $quote = $ch; continue }
        if ($ch -eq '\') { if (($i + 1) -lt $word.Length) { $i++; [void]$sb.Append($word[$i]) }; continue }
        [void]$sb.Append($ch)
    }
    return $sb.ToString()
}

function Get-BashRisk([string]$command) {
    if ($command -match '`|\$\(|<\(|>\(') { return $askOther }
    $parts = New-Object 'System.Collections.Generic.List[string]'
    $cur = New-Object Text.StringBuilder; $quote = [char]0; $i = 0; $n = $command.Length
    while ($i -lt $n) {
        $ch = $command[$i]
        if ($quote -ne [char]0) {
            [void]$cur.Append($ch)
            if ($ch -eq $quote) { $quote = [char]0 }
            elseif ($ch -eq '\' -and $quote -eq [char]34 -and ($i + 1) -lt $n) { $i++; [void]$cur.Append($command[$i]) }
            $i++; continue
        }
        if ($ch -eq [char]39 -or $ch -eq [char]34) { $quote = $ch; [void]$cur.Append($ch); $i++; continue }
        if ($ch -eq '\') { [void]$cur.Append($ch); if (($i + 1) -lt $n) { [void]$cur.Append($command[$i + 1]) }; $i += 2; continue }
        if ($ch -eq '>') {
            # Only a redirection to /dev/null or to another stream (2>&1, >&2) passes.
            $j = $i + 1
            if ($j -lt $n -and $command[$j] -eq '>') { $j++ }
            if ($j -lt $n -and $command[$j] -eq '&') {
                $j++; $digits = $j
                while ($j -lt $n -and [char]::IsDigit($command[$j])) { $j++ }
                if ($j -eq $digits) { return $askOther }
                $i = $j; continue
            }
            while ($j -lt $n -and $command[$j] -eq ' ') { $j++ }
            if (-not $command.Substring($j).StartsWith('/dev/null')) { return $askOther }
            $k = $j + 9
            if ($k -lt $n -and -not (' ' + $bashSeparators).Contains([string]$command[$k])) { return $askOther }
            $i = $k; continue
        }
        if ($bashSeparators.Contains([string]$ch)) { $parts.Add($cur.ToString()); [void]$cur.Clear(); $i++; continue }
        [void]$cur.Append($ch); $i++
    }
    if ($quote -ne [char]0) { return $askUnreadable }
    $parts.Add($cur.ToString())
    $navigates = $false; $writes = $false
    foreach ($part in $parts) {
        $words = @(Split-BashWords $part)
        $w = 0
        while ($w -lt $words.Count -and $bashKeywords -contains $words[$w]) { $w++ }
        if ($w -ge $words.Count) { continue }
        $first = $words[$w]
        $raws = @($words | Select-Object -Skip ($w + 1))
        $rest = @($raws | ForEach-Object { Get-BashLiteral $_ })
        $bare = (($first -replace '^.*[\\/]', '') -replace '(?i)\.exe$', '').ToLowerInvariant()
        if ($bashDelete -contains $bare) { return $askDelete }
        if ($first -notmatch '^(?i)[a-z][a-z0-9_.+-]*$' -and $first -ne '[') { return $askOther }
        if ($bashAllowed -notcontains $first) { return $askOther }
        if ($first -eq 'find') {
            if ($rest -contains '-delete') { return $askDelete }
            if ($rest | Where-Object { $_ -match '^-(exec|execdir|ok|okdir|fprint0?|fprintf|fls)$' }) { return $askOther }
        }
        if ($first -eq 'sort') {
            foreach ($r in $rest) {
                if ($r.StartsWith('--') -and $bashSortSafe -notcontains ($r -replace '=.*$', '')) { return $askOther }
                if ($r -match '^-[^-]' -and $r.Contains('o')) { return $askOther }
            }
        }
        if (@('mv', 'cp', 'mkdir', 'touch', 'cd') -contains $first) {
            if ($first -eq 'cd') { $navigates = $true } else { $writes = $true }
            for ($k = 0; $k -lt $raws.Count; $k++) {
                if ($raws[$k].Contains('$') -or $raws[$k].Contains('{')) { return $askOther }
                $lit = $rest[$k]
                if ($lit.StartsWith('-')) { if ($lit.Contains('=')) { $lit = $lit.Substring($lit.IndexOf('=') + 1) } else { continue } }
                if (Test-ProtectedPath $lit) { return $askOther }
            }
        }
    }
    # A folder change and a write in one command: the write's relative paths cannot be checked.
    if ($navigates -and $writes) { return $askOther }
    return $null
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
        if (-not ($command -is [string])) { Write-Ask $askUnreadable }
        if ($tool -eq 'PowerShell') { $risk = Get-PowerShellRisk $command } else { $risk = Get-BashRisk $command }
        if ($risk) { Write-Ask $risk }
    }
    exit 0
} catch {
    Write-Ask $askUnreadable
}
