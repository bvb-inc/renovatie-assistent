using namespace System.Management.Automation.Language
# Guard (PreToolUse on Bash, PowerShell, Claude's file and web tools, and every MCP tool). It asks: the user
# decides at the prompt; only a helper's call outside its role is refused (TASK-28, below). A PowerShell call or a
# file edit that passes every check below is allowed by this guard (TASK-119: the install writes no allow rules), so
# for both this guard is the only check: the work folder's CLAUDE.md and a Write over an existing file always ask.
# MCP: Microsoft 365 read, search and download go on, except mail: reading, searching or downloading mail asks
# (Q12); every other MCP tool asks, drafts too (GRD-05).
# PowerShell commands use an allow list (GRD-07). A command passes only when every part of it is known to read,
# list or search. Everything else asks: deletes (GRD-03), copies and moves (GRD-08), other programs and scripts,
# web and mail commands, commands named at run time, methods and types outside the list, writing with >, paths on
# non-file drives, network paths (GRD-11) and paths with a backtick escape. Read commands take only fixed paths, and
# only inside the work folder, the Hoofdmap and this session's tool results (GRD-17, TASK-119, Q23 a).
# Our own scripts pass with fixed text only (GRD-17): the Excel/Word reader (a file in those folders), the write script
# with the project folder as -Werkmap (it checks every step itself when it runs, GRD-08), and the store script of the
# expertise plugin called alone (GRD-14), every verb but hoofdmap, leegmaken, herstel, opruimen and start, and kopieer
# only from the Hoofdmap or the unpack folder. Undo asks.
# Claude's own write and edit tools are allowed only inside the work folder, never through a link or into a file that steers
# Claude (GRD-09, GRD-10, GRD-04). The web tools and Monitor always ask (GRD-12). Bash: every command asks. SendMessage is
# refused (GRD-16, TASK-76): it resumes a helper in the background and ends the chat's turn mid-check.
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
$denySendMessage = 'Bewaking: een helper verder laten werken met SendMessage loopt op de achtergrond, en dan stopt je beurt midden in het werk. Start de helper opnieuw, niet op de achtergrond, met de hele opdracht, en wacht op zijn antwoord.'
$packageRoot = Split-Path -Parent $PSScriptRoot
# Names of files and folders that steer Claude: settings, tools, instructions (GRD-04).
$steering = @('.claude', '.git', '.mcp.json', 'claude.md', 'claude.local.md', 'agents.md', 'assistent.db',
    # TASK-63: the side files SQLite keeps next to the database; Claude must not plant or change them either.
    'assistent.db-journal', 'assistent.db-wal', 'assistent.db-shm')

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

function Write-Ask([string]$reason, [string]$decision = 'ask') {
    # GRD-15: inside a helper a question becomes a refusal, except the calls that keep asking.
    if ($decision -eq 'ask' -and $script:helperName -and -not $script:keepAsk) {
        $decision = 'deny'; $reason = $denyHelper -f $script:helperName
    }
    $out = @{ hookSpecificOutput = @{
        hookEventName = 'PreToolUse'
        permissionDecision = $decision
        permissionDecisionReason = $reason
    } }
    # Claude Code starts the hook without a window, so the console uses an old code page: send only ASCII.
    $json = $out | ConvertTo-Json -Depth 5 -Compress
    [Console]::Out.Write([regex]::Replace($json, '[^\x00-\x7F]', { param($m) '\u{0:x4}' -f [int][char]$m.Value }))
    exit 0
}

# TASK-28: the one refusal, for a helper's call outside its role. Same output form, decision deny.
function Write-Deny([string]$reason) { Write-Ask $reason 'deny' }

# TASK-119: the install writes no allow rules (Claude in the app refused to run an install that loosens its own
# permissions). A PowerShell call or a file edit this guard judges safe is allowed here instead: the only way either
# runs without a question. So the allow is exactly what the old rules (all PowerShell, Edit(./**)) and this guard both
# let pass; with the package off, this guard does not run and Claude Code asks as usual.
function Write-Allow { Write-Ask 'Bewaking: veilige actie.' 'allow' }

# Text that reads the same in Windows PowerShell 5.1 and PowerShell 7 (no backtick escape such as `u{5c}), and is
# no network path (GRD-07, GRD-11).
# Empty text and a double quote are not clean: Windows PowerShell 5.1 drops an empty argument and splits one at a
# double quote, so the arguments would shift. A NUL is not clean either: Windows ends the text there.
function Test-CleanText($e) {
    $value = [string]$e.Value
    return -not $e.Extent.Text.Contains('`') -and -not ($value -match $networkPath) -and $value -ne '' -and -not $value.Contains('"') -and
        -not $value.Contains([string][char]0)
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
    if (-not [string]::Equals($list[1].Value, $workRoot, [StringComparison]::OrdinalIgnoreCase)) { return $false }
    # Fix round 1: a copy lands in the work folder, where it is read freely, so its source must be a file that may be
    # read without a question (GRD-17). The steps are read in the script's own order; at a word that is no step the
    # script stops, so nothing after it runs.
    $need = @{ 'kopieer' = 2; 'verplaats' = 2; 'hernoem' = 2; 'map' = 1 }
    $k = 2
    while ($k -lt $list.Count) {
        $step = ([string]$list[$k].Value).ToLowerInvariant()
        if (-not $need.ContainsKey($step)) { break }
        if ($step -eq 'kopieer' -and ($k + 1) -lt $list.Count) {
            $source = [string]$list[$k + 1].Value
            if (-not (Test-FullPath $source) -or -not (Test-ReadPath $source)) { return $false }
        }
        $k += 1 + $need[$step]
    }
    return $true
}

# GRD-14 (20 Dec): the store script of the expertise plugin. Its reading verbs, each with the only parameters it takes
# besides -Werkmap, go on without a question; they only read the database (the first call may upgrade its layout
# without data loss, DB-11). The other verbs store, change or copy; since GRD-17 they go on too ($storeAsks below).
# TASK-63 (c): "only read the database" does not mean "writes no file". A reading verb whose result is too long for the
# screen (Claude Code cuts it, TASK-45/46) saves it in full as 'Uitvoer <verb> <time>-<process>.txt|.json' in the work
# folder (Save-Uitvoer in assistent.ps1), and prints that path, so the result is read in pieces. That is kept on
# purpose, with no question: without it a long controle or waarden is cut off and the user gets a wrong answer. The write is
# safe because the file name is new every run (never overwrites), it holds only the verb's own output, Get-WorkProblem
# lets it land only in the work folder (no link on the way, no steering name), and the guard does not read it as code.
$storeReads = @{
    'zoek' = @('soort', 'naam'); 'zoeklijst' = @('soort', 'bestand', 'lijst'); 'waarden' = @('project'); 'totalen' = @('project')
    'controle' = @('project'); 'fouten' = @('project'); 'vragen' = @('project')
    'reken' = @('bedrag', 'aandeel', 'aantal', 'project'); 'tel' = @('bestand'); 'nooitaangerekend' = @('vingerafdruk', 'datum')
    'lezing' = @('vingerafdruk'); 'documenten' = @('project'); 'projectgegevens' = @('code'); 'projectcode' = @('adres'); 'gelijkend' = @('project')
    'taken' = @('project'); 'vandaag' = @('project'); 'vragen-schrijven' = @('project')
}
# GRD-17 (TASK-119, 1 Jan, Q23 a): our own scripts are on the list of steps that need no question, so the store
# script's other verbs (they store, change or copy, and the script checks each step itself) go on too, in the same lone
# form with fixed text. Five verbs keep asking: hoofdmap adds a folder Claude Code may read without a question (a
# permission, ARC-02), leegmaken deletes files, herstel replaces the database, and (fix round 1, GRD-03: deletes ask)
# opruimen deletes the unpack folder and start deletes older list files.
$storeAsks = @('hoofdmap', 'leegmaken', 'herstel', 'opruimen', 'start')
$storeSwitches = @('teltnietop', 'geenbedragen', 'geen', 'alle')
# The parameters of assistent.ps1 (its param block, without Verb), in full; test-guard.ps1 compares them.
$storeParams = @('werkmap', 'naam', 'klant', 'code', 'adres', 'project', 'vingerafdruk', 'origineel', 'kopie', 'datum',
    'bestand', 'nummer', 'fase', 'aandeel', 'aantal', 'telt', 'teltnietop', 'geenbedragen', 'tabel', 'rij', 'veld',
    'waarde', 'reden', 'fout', 'post', 'door', 'vraag', 'antwoord', 'keuze', 'pagina', 'waterstaat', 'juist', 'bedrag',
    'waarom', 'afhandeling', 'nieuw', 'soort', 'id', 'firma', 'rol', 'vordering', 'btw', 'teltmee', 'nieuwnummer', 'lijst',
    'map', 'tekst', 'zekerheid', 'geen', 'alle')
# TASK-28: a helper gets only the package calls its role needs. Claude Code puts agent_type in the input of every hook
# that fires inside a subagent (hooks docs, common input fields); plugin helpers report it as <plugin>:<name>. Inside
# a helper (GRD-15) every result that would be "ask" is "deny", with a reason: a helper cannot ask the user. A lone
# store call with a verb of the helper's own role (opslaan, kopieer, ...) is allowed since GRD-17, or asks when the
# store checks fail; the Archivaris's search of Outlook mail keeps asking (its text asks the user first, Q12). A helper's Write and Edit tools reach only
# the folder its text names (the Lezer: lezingen in the work folder); the Reviewer and Archivaris have none. The roles
# follow the helper texts (lezer.md, archivaris.md, reviewer.md); the tests read the texts and compare. Outside a
# helper, and for other subagent types, nothing changes.
$helperRoles = @{
    reviewer = @('waarden', 'totalen', 'fouten', 'vragen', 'controle', 'projectgegevens', 'reken')
    lezer = @('opslaan')
    archivaris = @('projectgegevens', 'zoek', 'zoeklijst', 'hoofdmap', 'zoekronde', 'opruimen', 'kopieer', 'documentfirma',
        'klant', 'project', 'firma', 'categorie', 'rol', 'alias')
}
$helperFolders = @{ lezer = 'lezingen' }
$denyNoStore = 'Bewaking: het archiefscript van de expertise-plugin is niet gevonden voor deze map. Zonder dat script mag deze helper ({0}) het niet aanroepen. Meld dit aan de gebruiker.'
$denyHelper = 'Bewaking: deze helper ({0}) mag dit niet doen. Het hoort niet bij zijn taak, dus het is geweigerd.'
# TASK-75 (GRD-15, EXP-04): a helper's Write over an existing file in its own folder is still refused, but the text names the cause.
$denyExists = 'Bewaking: dit bestand bestaat al ({1}). Deze helper ({0}) overschrijft nooit een bestand: schrijf een nieuw bestand met het volgende vrije nummer.'

# The helper's own name ("assistent-expertise:lezer" -> "lezer"), or $null when the call is not inside a helper.
$script:helperName = $null
$script:keepAsk = $false
function Get-HelperName($in) {
    $type = $in.agent_type
    if (-not ($type -is [string]) -or -not $type) { return $null }
    return $type.Substring($type.LastIndexOf(':') + 1).ToLowerInvariant()
}

# What a PowerShell call inside this helper does with the package scripts: 'outside' when it reaches one its role does
# not allow (a form it cannot match with a call of its own role counts as outside), 'own' when it is one lone store
# call with a verb of the role, else 'none'.
function Get-RoleUse([string]$command, [string]$helper) {
    $verbs = $helperRoles[$helper]
    if (-not $verbs) { return 'none' }
    if ($command -match '(?i)schrijf\.ps1') { return 'outside' }
    if ($command -notmatch '(?i)assistent\.ps1') { return 'none' }
    $tokens = $null; $errors = $null
    $ast = [Parser]::ParseInput($command, [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) { return 'outside' }
    $commands = @($ast.FindAll({ param($x) $x -is [CommandAst] }, $true))
    # TASK-70: the own call is one powershell command, alone in the input, whose only words before -File are the
    # harmless flags of Get-ShellPrefixEnd, with no redirection. After the verb only fixed text may follow (checked
    # below). So no helper-written code runs first, after, or inside an argument: -Command, -EncodedCommand, an
    # abbreviation, a colon form, dot-sourcing, & calls, a chain, a pipe, a newline, a second script, $( ) and method
    # calls all end here as 'outside'. The file name inside a fixed argument is data for the script.
    $call = $null
    foreach ($c in $commands) {
        if ($shells -notcontains (Get-PlainName $c)) { continue }
        $elements = @($c.CommandElements | Select-Object -Skip 1)
        $i = Get-ShellPrefixEnd $elements
        if (($i + 1) -ge $elements.Count -or $elements[$i].Extent.Text -notmatch '^(?i)-(f|file)$' -or
            -not ($elements[$i + 1] -is [StringConstantExpressionAst]) -or
            -not ($elements[$i + 1].Value -match '(?i)(^|[\\/])assistent\.ps1$')) { continue }
        if ($call) { return 'outside' }
        $call = @{ c = $c; elements = $elements; i = $i }
    }
    if (-not $call -or $commands.Count -ne 1 -or -not (Test-LoneCommand $call.c)) { return 'outside' }
    if ($call.c.Redirections.Count -ne 0) { return 'outside' }
    $target = $call.elements[$call.i + 1]
    $verb = if (($call.i + 2) -lt $call.elements.Count) { $call.elements[$call.i + 2] } else { $null }
    if (-not ($verb -is [StringConstantExpressionAst])) { return 'outside' }
    if (-not ($verbs | Where-Object { [string]::Equals($_, $verb.Value, [StringComparison]::OrdinalIgnoreCase) })) { return 'outside' }
    # Every word after the verb is fixed text: a $( ), a method call or a variable there would run helper-written code
    # when the user answers the routine question.
    if (-not (Test-FixedArguments @($call.elements | Select-Object -Skip ($call.i + 3)))) { return 'outside' }
    # TASK-62: the own call is the installed store script itself, written as its full real path (same checks as
    # Test-StoreScript: location, links, hard links). A lookalike, such as lezingen\assistent.ps1 that the Lezer wrote,
    # counts as outside. With no store script installed at all, a full path outside the work folder gets a text that
    # says so (the verb and the arguments were checked first).
    if (-not (Test-StoreScript $target)) {
        if (-not (Get-StoreScript) -and (Test-FullPath $target.Value) -and
            -not ($workRoot -and $target.Value.StartsWith($workRoot + '\', [StringComparison]::OrdinalIgnoreCase))) { return 'nostore' }
        return 'outside'
    }
    return 'own'
}

# PowerShell reads a hyphen, an en dash, an em dash or a horizontal bar in front of a word as a parameter name.
$dashStart = '^[-' + [char]0x2013 + [char]0x2014 + [char]0x2015 + ']'

# True when a part of the full path $path is a link, or the path does not exist.
function Test-LinkOnPath([string]$path) {
    $walk = $path.Substring(0, 2)
    foreach ($part in $path.Substring(3).Split('\')) {
        $walk = $walk + '\' + $part
        if (Test-Link $walk) { return $true }
    }
    return $false
}

# What Windows itself says about a file or folder, without opening its content: the final path (after junctions,
# links and subst drives) and the number of names (hard links) of a file. Loaded for a call of the store script and for an existing file named in the work folder (Test-HardLink).
$fileFacts = @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;
public static class GuardFileFacts {
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFileW(string name, uint access, uint share, IntPtr security, uint mode, uint flags, IntPtr template);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern uint GetFinalPathNameByHandleW(SafeFileHandle handle, StringBuilder path, uint length, uint flags);
    [StructLayout(LayoutKind.Sequential)]
    struct Info { public uint Attributes, C1, C2, A1, A2, W1, W2, Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow; }
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetFileInformationByHandle(SafeFileHandle handle, out Info info);
    // No read or write rights, every share mode, folders too (backup semantics), and a link itself is followed.
    static SafeFileHandle Open(string path) {
        SafeFileHandle h = CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero);
        if (h.IsInvalid) { throw new Win32Exception(); }
        return h;
    }
    public static string FinalPath(string path) {
        using (SafeFileHandle h = Open(path)) {
            StringBuilder b = new StringBuilder(2048);
            uint n = GetFinalPathNameByHandleW(h, b, 2048, 0);
            if (n == 0 || n >= 2048) { throw new Win32Exception(); }
            return b.ToString();
        }
    }
    public static uint Links(string path) {
        using (SafeFileHandle h = Open(path)) {
            Info i;
            if (!GetFileInformationByHandle(h, out i)) { throw new Win32Exception(); }
            return i.Links;
        }
    }
}
'@

# The store script of the expertise plugin installed for this work folder, or $null. Claude Code lists each install
# with its folder in plugins\installed_plugins.json of its config folder; install.ps1, start.ps1 and
# reservebewaking.ps1 read it too. The listed folder counts when it is a full local path whose final folder is the work
# folder's (another case, a trailing \ or a junction to it count; no probe file is written, as start.ps1 does).
# The script needs a full path with no link on the way, one name only (no hard link), and a final path outside the
# work folder (there Claude could change it without a question).
function Get-StoreScript {
    # TASK-70: one look-up for each hook run (the hook judges one call), not one for each place that asks.
    if (-not $script:storeLooked) { $script:storeScript = Find-StoreScript; $script:storeLooked = $true }
    return $script:storeScript
}
$script:storeLooked = $false
$script:storeScript = $null
function Find-StoreScript {
    if (-not $workRoot) { return $null }
    $config = $env:CLAUDE_CONFIG_DIR
    if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
    $list = Join-Path $config 'plugins\installed_plugins.json'
    if (-not [IO.File]::Exists($list)) { return $null }
    $installed = [IO.File]::ReadAllText($list) | ConvertFrom-Json
    if (-not ('GuardFileFacts' -as [type])) { Add-Type -TypeDefinition $fileFacts }
    $work = [GuardFileFacts]::FinalPath($workRoot)
    foreach ($p in @($installed.plugins.PSObject.Properties | Where-Object { $_.Name -ceq 'assistent-expertise@renovatie-assistent' } | ForEach-Object { @($_.Value) })) {
        # Project installs only (install.ps1 installs no other): an entry must name this work folder. A user-scope entry
        # has no projectPath and is never used (TASK-70, architect decision: nothing new passes without a question).
        if (-not ($p.projectPath -is [string] -and $p.installPath -is [string])) { continue }
        try {
            $listed = [IO.Path]::GetFullPath($p.projectPath).TrimEnd('\')
            if (-not (Test-FullPath $listed) -or -not [string]::Equals([GuardFileFacts]::FinalPath($listed), $work, [StringComparison]::OrdinalIgnoreCase)) { continue }
        } catch { continue }
        $script = $p.installPath + '\scripts\assistent.ps1'
        if (-not (Test-FullPath $script) -or (Test-LinkOnPath $script)) { continue }
        if ([GuardFileFacts]::FinalPath($script).StartsWith($work + '\', [StringComparison]::OrdinalIgnoreCase)) { continue }
        if (Test-HardLink $script) { continue }
        return $script
    }
    return $null
}

# The path of a powershell -File call is the installed store script, written as its full real path.
function Test-StoreScript($e) {
    if (-not ($e -is [StringConstantExpressionAst]) -or -not (Test-CleanText $e) -or -not (Test-FullPath $e.Value)) { return $false }
    $script = Get-StoreScript
    return $script -and [string]::Equals($e.Value, $script, [StringComparison]::OrdinalIgnoreCase)
}

# The call is the only command of the input, with no redirection, and its arguments are one reading verb, then only
# that verb's parameters, each once, each with fixed text: -Werkmap equal to the project folder, -Bestand a file in it.
function Test-LoneCommand($c) {
    $pipe = $c.Parent
    if (-not ($pipe -is [PipelineAst]) -or $pipe.PipelineElements.Count -ne 1) { return $false }
    $named = $pipe.Parent
    if (-not ($named -is [NamedBlockAst]) -or $named.Statements.Count -ne 1 -or $named.Traps) { return $false }
    $top = $named.Parent
    return -not ($top.Parent -or $top.ParamBlock -or $top.BeginBlock -or $top.ProcessBlock -or $top.DynamicParamBlock -or
        @($top.UsingStatements).Count -ne 0)
}

function Test-StoreCall($c, $list) {
    if (-not (Test-LoneCommand $c) -or $c.Redirections.Count -ne 0) { return $false }
    if ($c.Extent.Text.Contains('--%') -or $list.Count -lt 1) { return $false }
    $verb = $list[0]
    if (-not ($verb -is [StringConstantExpressionAst]) -or $verb.Value -cnotmatch '^[a-z][a-z-]{0,39}\z' -or
        $storeAsks -ccontains $verb.Value) { return $false }
    # A reading verb takes only its own parameters (GRD-14); another verb only the script's own parameter names,
    # written out in full (fix round 1: PowerShell binds an abbreviation such as -Bes to -Bestand, past the checks
    # below). -Verb is never named: it could replace the verb.
    $reading = @($storeReads.Keys) -ccontains $verb.Value
    $allowed = if ($reading) { @('werkmap') + $storeReads[$verb.Value] } else { $storeParams }
    $seen = @{}
    $i = 1
    while ($i -lt $list.Count) {
        $p = $list[$i]
        if (-not ($p -is [CommandParameterAst]) -or $p.Argument -or $p.Extent.Text -cne ('-' + $p.ParameterName)) { return $false }
        $name = $p.ParameterName.ToLowerInvariant()
        if ($seen.ContainsKey($name) -or $name -cnotmatch '^[a-z]{1,40}\z' -or ($allowed -and $allowed -cnotcontains $name)) { return $false }
        $seen[$name] = $true
        # The switches of the store script: no value follows.
        if (-not $reading -and $storeSwitches -ccontains $name) { $i++; continue }
        if (($i + 1) -ge $list.Count) { return $false }
        $i += 2
        # Fixed text, or a plain number written in digits (it reaches the script as written). A value that starts with
        # a dash would reach the script as a parameter name; one that ends in \ would eat the closing quote that
        # Windows PowerShell 5.1 puts around it (the arguments would shift).
        $v = $list[$i - 1]
        $number = $v -is [ConstantExpressionAst] -and $v.Extent.Text -cmatch '^[0-9]{1,15}(\.[0-9]{1,3})?\z'
        # TASK-119: a negative amount (or a list of them, '-103284;-497660') reaches the script as a value: a parameter
        # name never starts with a digit (tried in Windows PowerShell 5.1 with -File).
        $negative = ([string]$v.Value) -cmatch '^-[0-9][0-9;.,-]*\z'
        if (-not ($v -is [StringConstantExpressionAst] -or $number) -or -not (Test-CleanText $v) -or
            (([string]$v.Value) -match $dashStart -and -not $negative) -or ([string]$v.Value).EndsWith('\')) { return $false }
        if ($name -eq 'werkmap' -and -not [string]::Equals($v.Value, $workRoot, [StringComparison]::OrdinalIgnoreCase)) { return $false }
        if ($name -eq 'bestand' -and -not (Test-WorkPath $v.Value)) { return $false }
        if ($verb.Value -ceq 'kopieer' -and $name -eq 'lijst' -and -not (Test-CopySources ([string]$v.Value))) { return $false }
    }
    return $seen.ContainsKey('werkmap')
}

# Fix round 1: kopieer puts a copy of each source in the work folder, where it is read freely. So it goes on only when
# every source ('<path>|...' or '<zip>><name in the zip>|...', one per line) is a file that may be read without a
# question: in the Hoofdmap or the unpack folder of a search run (both extra folders of ARC-02), with no link on the
# way. Any other source asks, also a file the user put in the chat.
function Test-CopySources([string]$lijst) {
    $lines = @($lijst -split "`r?`n" | Where-Object { $_.Trim() })
    if (-not $lines) { return $false }
    foreach ($line in $lines) {
        $bron = $line.Split('|')[0].Trim()
        if ($bron.Contains('>')) { $bron = $bron.Substring(0, $bron.IndexOf('>')).Trim() }
        if (-not (Test-FullPath $bron) -or -not (Test-ReadPath $bron) -or
            $bron.StartsWith($workRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { return $false }
    }
    return $true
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

# True when the file has more than one name (a hard link), or when Windows cannot say (then it counts as one).
function Test-HardLink([string]$path) {
    try {
        if (-not ('GuardFileFacts' -as [type])) { Add-Type -TypeDefinition $fileFacts }
        return [GuardFileFacts]::Links($path) -ne 1
    } catch { return $true }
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
    # TASK-63: an existing file with a second name (a hard link) is no file of this folder: the same check as for the store script.
    if (Test-Path -LiteralPath $walk -PathType Leaf) { if (Test-HardLink $walk) { return $false } }
    return $true
}

# GRD-17 (TASK-119, 1 Jan, Q23 a): pure reading goes on without a question only inside the Werkmap and the
# Hoofdmap, and in the folder where Claude Code keeps this session's long tool results (it points Claude there).
# The Hoofdmap is the extra folder our store script wrote in the Werkmap's local settings (ARC-02; that file steers
# Claude, so Claude cannot change it without a question, GRD-04). Reading anywhere else asks.
$script:readRoots = $null
$script:sessionId = $null
# The folder the call runs in (the hook input's cwd, else the project folder), and whether the command changes it.
$script:cwd = $null
$script:navigates = $false
function Get-ReadRoots {
    if ($null -ne $script:readRoots) { return $script:readRoots }
    $roots = @()
    if ($workRoot -and -not (Test-Link $workRoot)) {
        $roots += $workRoot
        try {
            $local = [IO.File]::ReadAllText((Join-Path $workRoot '.claude\settings.local.json')) | ConvertFrom-Json
            foreach ($d in @($local.permissions.additionalDirectories)) {
                if (-not ($d -is [string])) { continue }
                $d = $d.TrimEnd('\')
                if ((Test-FullPath $d) -and -not (Test-LinkOnPath $d)) { $roots += $d }
            }
        } catch { }
    }
    $script:readRoots = $roots
    return $roots
}

# True for a full path inside one of the read roots (wildcards only in the last parts), with no link on the way below
# the root, or this session's tool-result files of Claude Code.
function Test-ReadPath([string]$path) {
    $p = $path.Replace('/', '\')
    if ($p.Length -gt 3) { $p = $p.TrimEnd('\') }
    if ($p -cnotmatch '^[A-Za-z]:\\' -or $p -match '[\x00-\x1f"<>|\[\]~`]') { return $false }
    $parts = @($p.Substring(3).Split('\'))
    for ($k = 0; $k -lt $parts.Count; $k++) {
        $part = $parts[$k]
        if (-not $part -or $part -eq '.' -or $part -eq '..' -or $part -match '[.\s]$' -or $part.Contains(':')) { return $false }
        # Fix round 1: a wildcard only in the last part; in a folder part it could match a link the walk below skips.
        if ($k -lt $parts.Count - 1 -and ($part.Contains('*') -or $part.Contains('?'))) { return $false }
    }
    if ($script:sessionId) {
        $config = $env:CLAUDE_CONFIG_DIR
        if (-not $config) { $config = Join-Path $env:USERPROFILE '.claude' }
        $config = $config.TrimEnd('\')
        $results = '^' + [regex]::Escape($config + '\projects\') + '[^\\*?]+\\' + [regex]::Escape($script:sessionId + '\tool-results\') + '[^\\*?]+\z'
        if ((Test-FullPath $config) -and $p -match $results -and -not (Test-LinkOnPath $p)) { return $true }
    }
    foreach ($root in @(Get-ReadRoots)) {
        if (-not ([string]::Equals($p, $root, [StringComparison]::OrdinalIgnoreCase) -or
            $p.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase))) { continue }
        $walk = $root
        if ($p.Length -gt $root.Length) {
            foreach ($part in $p.Substring($root.Length + 1).Split('\')) {
                if ($part.Contains('*') -or $part.Contains('?')) { break }
                $walk = $walk + '\' + $part
                if (-not (Test-Path -LiteralPath $walk)) { break }
                if (Test-Link $walk) { return $false }
            }
        }
        return $true
    }
    return $false
}

# One value a read command gets: a name with no folder in it reads in the current folder, which stays inside the
# read roots (Set-Location is held to them too); a value with a folder in it must be a read path. Only fixed text.
function Test-ReadValue($e) {
    if ($e -is [ArrayLiteralAst]) {
        foreach ($x in $e.Elements) { if (-not (Test-ReadValue $x)) { return $false } }
        return $true
    }
    if (-not ($e -is [ConstantExpressionAst])) { return $false }
    $v = [string]$e.Value
    if ($v -match '^[^\\/:~]' -and $v -notmatch ':') {
        # Fix round 1: a relative path or name reads below the current folder of the call, so it is checked as that
        # full path, with the same link walk. After a change of folder in the same command that folder is unknown.
        if ($script:navigates -or -not $script:cwd) { return $false }
        $full = if ($v -eq '.') { $script:cwd } else { $script:cwd + '\' + $v }
        $script:readTargets += $full
        return Test-ReadPath $full
    }
    $script:readTargets += $v
    return Test-ReadPath $v
}
$script:readTargets = @()

# Fix round 1: a listing with -Recurse goes into every folder below, also through a link (Windows PowerShell 5.1
# follows a junction). True when no folder below $path (the folder of a wildcard name) is a link. A folder Windows
# refuses, or more than 20000 folders, count as a link.
function Test-NoLinkBelow([string]$path) {
    $p = $path.Replace('/', '\')
    if ($p.Contains('*') -or $p.Contains('?')) { $p = $p.Substring(0, $p.LastIndexOf('\')) }
    if (-not [IO.Directory]::Exists($p)) { return $true }
    $queue = New-Object Collections.Queue
    $queue.Enqueue((New-Object IO.DirectoryInfo $p))
    $count = 0
    try {
        while ($queue.Count) {
            foreach ($d in $queue.Dequeue().GetDirectories()) {
                if ($d.Attributes -band [IO.FileAttributes]::ReparsePoint) { return $false }
                if (++$count -gt 20000) { return $false }
                $queue.Enqueue($d)
            }
        }
    } catch { return $false }
    return $true
}

# Parameters of the read commands whose value is never a path that is read: patterns, encodings, counts.
$readValueParams = @('filter', 'include', 'exclude', 'encoding', 'delimiter', 'algorithm', 'totalcount', 'tail',
    'readcount', 'depth', 'pattern', 'context', 'header', 'culture', 'stream', 'attributes', 'count', 'first', 'skip',
    'blad', 'rijen', 'kolommen', 'pagina', 'paginas')
# Path commands that only build a path text and read nothing.
$psPathBuilders = @('join-path', 'split-path')
$askRead = 'Bewaking: Claude wil iets lezen buiten de werkmap en de hoofdmap. Mag dat?'

# True when every value a read command gets is a read value (Test-ReadValue). The value of a parameter in
# $readValueParams is skipped, and so is the first value of Select-String without -Pattern (that is its pattern).
function Test-ReadArguments([string]$name, $elements) {
    $elements = @($elements | Where-Object { $null -ne $_ })
    # Fix round 1: the pattern of Select-String is its first positional value, never the value of a parameter. That
    # is sure only when every parameter name is written out in full: an abbreviated switch could take the pattern as
    # its value, so the path would look like the first positional one. Then no value is skipped.
    $sls = @('select-string', 'sls') -contains $name
    $skipFirst = $sls
    if ($sls) {
        foreach ($e in $elements) {
            if (-not ($e -is [CommandParameterAst])) { continue }
            $p = $e.ParameterName.ToLowerInvariant()
            if ($p -eq 'pattern') { $skipFirst = $false }
            if ($slsSwitches -notcontains $p -and $slsValues -notcontains $p) { $skipFirst = $false }
        }
    }
    $valueNext = $false; $skipNext = $false; $nameOnly = $false; $recurse = $false
    $script:readTargets = @()
    foreach ($e in $elements) {
        if ($e -is [CommandParameterAst]) {
            $p = $e.ParameterName.ToLowerInvariant()
            # Fix round 2: -s is the alias of -Recurse.
            if ($p -and ('recurse'.StartsWith($p) -or 'depth'.StartsWith($p) -or $p -eq 's')) { $recurse = $true }
            $skip = $readValueParams -contains $p
            # A name pattern holds no folder: 'C:\elders\*' as -Filter would read elsewhere.
            $only = $skip -and @('filter', 'include', 'exclude') -contains $p
            if ($e.Argument) {
                if ($only -and -not (Test-NamePattern $e.Argument)) { return $false }
                if (-not $skip -and -not (Test-ReadValue $e.Argument)) { return $false }
            } else {
                # The next value belongs to this parameter, unless it is a switch of Select-String.
                $valueNext = -not ($sls -and $slsSwitches -contains $p)
                $skipNext = $skip -and $valueNext
                $nameOnly = $only -and $valueNext
            }
            continue
        }
        if ($valueNext) {
            $valueNext = $false
            if ($nameOnly) { $nameOnly = $false; if (-not (Test-NamePattern $e)) { return $false } }
            if ($skipNext) { $skipNext = $false; continue }
            if (-not (Test-ReadValue $e)) { return $false }
            continue
        }
        if ($skipFirst) { $skipFirst = $false; continue }
        if (-not (Test-ReadValue $e)) { return $false }
    }
    if ($recurse) {
        $targets = @($script:readTargets)
        if (-not $targets.Count) {
            if ($script:navigates -or -not $script:cwd) { return $false }
            $targets = @($script:cwd)
        }
        foreach ($t in $targets) { if (-not (Test-NoLinkBelow $t)) { return $false } }
    }
    return $true
}

# A name pattern (-Filter, -Include, -Exclude): fixed text or a list of it, with no folder or drive in it.
function Test-NamePattern($e) {
    if ($e -is [ArrayLiteralAst]) {
        foreach ($x in $e.Elements) { if (-not (Test-NamePattern $x)) { return $false } }
        return $true
    }
    return ($e -is [ConstantExpressionAst]) -and ([string]$e.Value) -notmatch '[\\/:]|\.\.'
}
$slsSwitches = @('simplematch', 'casesensitive', 'quiet', 'list', 'notmatch', 'allmatches', 'noemphasis', 'raw')
$slsValues = @('pattern', 'path', 'literalpath', 'inputobject', 'include', 'exclude', 'encoding', 'context', 'culture')

# TASK-70: where the words of a powershell call that are no flags we know begin: the index of the first element after
# -NoProfile, -NonInteractive, -NoLogo and -ExecutionPolicy <word> (the only words allowed in front of -File). Anything
# else ends the scan: -Command, -EncodedCommand, an abbreviation, a colon form, a built value.
function Get-ShellPrefixEnd($elements) {
    $i = 0
    while ($i -lt $elements.Count) {
        $text = $elements[$i].Extent.Text
        if ($text -match '^(?i)-(noprofile|nop|noninteractive|nologo)$') { $i++; continue }
        if ($text -match '^(?i)-(executionpolicy|ep|ex)$') {
            # Only a plain policy word: a list or a built value could hand powershell a -Command (fifth review).
            if (($i + 1) -ge $elements.Count) { break }
            $policy = $elements[$i + 1]
            if (-not ($policy -is [StringConstantExpressionAst]) -or
                -not ($policies | Where-Object { [string]::Equals($_, $policy.Value, [StringComparison]::OrdinalIgnoreCase) })) { break }
            $i += 2; continue
        }
        break
    }
    return $i
}

function Get-CommandRisk($c) {
    if ($c.InvocationOperator -ne 'Unknown') { return $askOther }
    $name = Get-PlainName $c
    if (-not $name) { return $askOther }
    $elements = @($c.CommandElements | Select-Object -Skip 1)
    if ($shells -contains $name) {
        # Only "powershell [-NoProfile] [-ExecutionPolicy x] -File <script> <fixed text>" passes, for our reader, our
        # write script, and a reading call of the installed store script (GRD-14).
        $i = Get-ShellPrefixEnd $elements
        if ($i -lt $elements.Count -and $elements[$i].Extent.Text -match '^(?i)-(f|file)$' -and ($i + 1) -lt $elements.Count) {
            $rest = @($elements | Select-Object -Skip ($i + 2))
            if ((Test-PackageScript $elements[$i + 1] 'lees.ps1') -and (Test-FixedArguments $rest)) {
                # The reader reads the file it is given: only in the Werkmap or the Hoofdmap (GRD-17).
                if (-not (Test-ReadArguments 'lees' $rest)) { return $askRead }
                return $null
            }
            if ((Test-PackageScript $elements[$i + 1] 'schrijf.ps1') -and (Test-WriteArguments $rest)) { return $null }
            if ((Test-StoreCall $c $rest) -and (Test-StoreScript $elements[$i + 1])) { return $null }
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
        if ($psPathBuilders -notcontains $name -and -not (Test-ReadArguments $name $elements)) { return $askRead }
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
        # A relative path reads from the current folder, so that stays inside the Werkmap and the Hoofdmap too.
        if (-not (Test-ReadArguments $name $elements)) { return $askRead }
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
            if ($fileTypes -contains $type) {
                foreach ($a in $n.Arguments) { if (-not (Test-PathArgument $a)) { return $askOther } }
                # Fix round 1: .NET reads a relative path from the process folder, not from PowerShell's location, so
                # the first value must be a full read path; the others (a search pattern) hold no folder.
                $dotnet = @($n.Arguments | Where-Object { $null -ne $_ })
                if ($dotnet.Count) {
                    if (-not ($dotnet[0] -is [ConstantExpressionAst]) -or -not (Test-ReadPath ([string]$dotnet[0].Value))) { return $askRead }
                    foreach ($a in @($dotnet | Select-Object -Skip 1)) {
                        if ($a -is [ConstantExpressionAst] -and ([string]$a.Value) -match '[\\/:]|\.\.') { return $askRead }
                        # Fix round 2: AllDirectories, as text or as a number, lists every folder below, also behind a
                        # link; so it goes on only where no link lies below.
                        if ($a -is [ConstantExpressionAst] -and (([string]$a.Value) -ieq 'AllDirectories' -or -not ($a.Value -is [string])) -and
                            -not (Test-NoLinkBelow ([string]$dotnet[0].Value))) { return $askRead }
                    }
                }
            }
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
    $script:navigates = [bool]@($nodes | Where-Object { $_ -is [CommandAst] -and $psNavigate -contains (Get-PlainName $_) }).Count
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
    # Fix round 1: Claude Code sends one object; a list (PowerShell reads its members through) is unreadable input.
    if (-not ($in -is [Management.Automation.PSCustomObject])) { Write-Ask $askUnreadable }
    $tool = $in.tool_name
    if ($in.session_id -is [string] -and $in.session_id -cmatch '^[A-Za-z0-9_-]{1,128}\z') { $script:sessionId = $in.session_id }
    $script:cwd = $workRoot
    if ($in.cwd -is [string]) {
        $given = $in.cwd.Replace('/', '\')
        if ($given.Length -gt 3) { $given = $given.TrimEnd('\') }
        $script:cwd = if (Test-FullPath $given) { $given } else { $null }
    }
    $helper = Get-HelperName $in
    if ($helper -and $helperRoles.ContainsKey($helper)) { $script:helperName = $helper }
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
            if ($isMail) { if ($script:helperName -eq 'archivaris') { $script:keepAsk = $true }; Write-Ask $askMail }
            exit 0
        }
        Write-Ask "Bewaking: '$tool' is geen lees-actie in Outlook. Mag dat?"
    }
    # Every file read is free, so a hidden order in a document could send data out through the web (GRD-12).
    if ($tool -eq 'WebFetch' -or $tool -eq 'WebSearch') { Write-Ask $askWeb }
    # Monitor runs a shell command in the background, like Bash (GRD-12).
    if ($tool -eq 'Monitor') { Write-Ask $askBash }
    # GRD-16 (TASK-76, EXP-04): SendMessage resumes a helper in the background, so the chat's turn ends mid-check (runs t24 to t67: every
    # SendMessage ended a turn). A refusal, not a question: the user cannot judge it, and a new helper in the foreground does the same job.
    if ($tool -eq 'SendMessage') { Write-Deny $denySendMessage }
    if ($fileTools -contains $tool) {
        $path = $in.tool_input.file_path
        if ($tool -eq 'NotebookEdit') { $path = $in.tool_input.notebook_path }
        if (-not ($path -is [string])) { Write-Ask $askUnreadable }
        $path = $path.Replace('/', '\')
        # GRD-15: a helper writes only in the folder its text names, never elsewhere in the work folder.
        if ($script:helperName) {
            $folder = $helperFolders[$script:helperName]
            if (-not $folder -or -not $workRoot -or -not (Test-WorkPath $path) -or
                -not $path.StartsWith($workRoot + '\' + $folder + '\', [StringComparison]::OrdinalIgnoreCase)) {
                Write-Deny ($denyHelper -f $script:helperName)
            }
        }
        # The work folder's own CLAUDE.md steers every later session: the user confirms each Afspraak (Q4 review).
        if ($workRoot -and [string]::Equals($path, $workRoot + '\CLAUDE.md', [StringComparison]::OrdinalIgnoreCase)) { Write-Ask $askMemory }
        if (-not (Test-WorkPath $path)) { Write-Ask ($askFile -f $path) }
        # Write replaces a whole file; like the write script, it never overwrites without a question.
        if ($tool -eq 'Write' -and (Test-Path -LiteralPath $path)) {
            if ($script:helperName) { Write-Deny ($denyExists -f $script:helperName, $path) }
            Write-Ask ($askOverwrite -f $path)
        }
        Write-Allow
    }
    if ($tool -eq 'Bash' -or $tool -eq 'PowerShell') {
        $command = $in.tool_input.command
        if (-not ($command -is [string])) { Write-Ask $askUnreadable }
        if ($tool -eq 'PowerShell' -and $script:helperName) {
            $use = Get-RoleUse $command $script:helperName
            if ($use -eq 'outside') { Write-Deny ($denyHelper -f $script:helperName) }
            if ($use -eq 'nostore') { Write-Deny ($denyNoStore -f $script:helperName) }
            if ($use -eq 'own') { $script:keepAsk = $true }
        }
        if ($tool -eq 'PowerShell') { $risk = Get-PowerShellRisk $command } else { $risk = Get-BashRisk $command }
        if ($risk) { Write-Ask $risk }
        if ($tool -eq 'PowerShell') { Write-Allow }
    }
    exit 0
} catch {
    Write-Ask $askUnreadable
}
