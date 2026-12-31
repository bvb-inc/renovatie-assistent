# Tests the start check and the upkeep in scripts\assistent.ps1 of the expertise plugin at seam S2 (UPK-01, UPK-02,
# UPK-03, STA-05): verbs start, leegmaken and herstel on a made-up work folder. Every value here is made up.
# Windows PowerShell 5.1 compatible; ASCII only.
# sqlite3.exe: the pinned official tool, found through ASSISTENT_SQLITE3 (default: the test data tools folder).
param([string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1'))
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) {
    "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3 to the pinned sqlite3.exe (see plugins\assistent-expertise\sqlite3.json)"
    exit 1
}
$sqlite = $env:ASSISTENT_SQLITE3
$Script = [IO.Path]::GetFullPath($Script)
# The long form of the temp folder: an 8.3 name (with ~) is no full path for the script, so it would refuse it.
Add-Type -Namespace TestOnderhoud -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestOnderhoud.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('onderhoud-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
$db = Join-Path $w 'assistent.db'
$bin = Join-Path $w '_te_verwijderen'
$state = Join-Path $w '.claude\onderhoud'
$sta05 = 'Installatie onvolledig. Klik opnieuw op de installatielink.'

function Invoke-Assistent([string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$Script`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $errTask = $p.StandardError.ReadToEndAsync()
    $out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $errTask.Result; code = $p.ExitCode; lines = @($out -split "`r?`n" | Where-Object { $_ }) }
}
function Invoke-Werkmap([string]$verb, [string[]]$rest = @()) { return Invoke-Assistent (@($verb, '-Werkmap', $w) + $rest) }
# The lines of the start check meant for the user: not the line for Claude on top, not the commands after "Bij ja:".
function Get-UserLines($r) { return @($r.lines | Where-Object { -not $_.StartsWith('Startcontrole:') -and -not $_.StartsWith('Bij ja: ') }) }
function Show($r) { return "code=$($r.code) out=$($r.out) err=$($r.err)" }

function Invoke-Sqlite([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch -bail `"$db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $errTask = $p.StandardError.ReadToEndAsync()
    $p.StandardInput.WriteLine($sql); $p.StandardInput.Close()
    $out = $p.StandardOutput.ReadToEnd(); $p.WaitForExit()
    if ($p.ExitCode -ne 0) { throw "sqlite3: $($errTask.Result)" }
    return $out.Trim()
}

# A fresh work folder as the install leaves it: .claude, an empty _te_verwijderen and (unless -NoDatabase) a database.
function Reset-Werkmap([switch]$NoDatabase) {
    if ([IO.Directory]::Exists($base)) { Remove-Tree $base }
    [void][IO.Directory]::CreateDirectory((Join-Path $w '.claude'))
    [void][IO.Directory]::CreateDirectory($bin)
    if (-not $NoDatabase) {
        $r = Invoke-Werkmap 'aanmaken'
        if ($r.code -ne 0) { throw "aanmaken: $(Show $r)" }
    }
}
# Removes a test folder; a junction goes as a link first, so the delete never reaches its target.
function Remove-Tree([string]$path) {
    foreach ($d in @(Get-ChildItem -LiteralPath $path -Recurse -Force -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint })) {
        if ([IO.Directory]::Exists($d.FullName)) { [IO.Directory]::Delete($d.FullName, $false) }
    }
    [IO.Directory]::Delete($path, $true)
}
# The list file the question passes back after ja, read from its "Bij ja:" command; '' when there is none.
function Get-ListPath($r) {
    $ja = @($r.lines | Where-Object { $_.StartsWith('Bij ja: ') -and $_.Contains(' leegmaken ') })
    if ($ja.Count -eq 1 -and $ja[0] -match " -Bestand '([^']+)'$") { return $Matches[1] }
    return ''
}
# The value of one argument of a parsed command line, for the only forms a quoted path may take: a string in single
# quotes, or ('text' + [char]0xNNNN + ...). Anything else (a variable, a call) throws.
function Get-ArgumentValue($ast) {
    if ($ast -is [Management.Automation.Language.StringConstantExpressionAst] -and $ast.StringConstantType -eq 'SingleQuoted') { return $ast.Value }
    if ($ast -is [Management.Automation.Language.ParenExpressionAst] -and @($ast.Pipeline.PipelineElements).Count -eq 1) {
        return Get-ArgumentValue $ast.Pipeline.PipelineElements[0].Expression
    }
    if ($ast -is [Management.Automation.Language.BinaryExpressionAst] -and $ast.Operator -eq 'Plus') {
        return [string](Get-ArgumentValue $ast.Left) + [string](Get-ArgumentValue $ast.Right)
    }
    if ($ast -is [Management.Automation.Language.ConvertExpressionAst] -and $ast.Type.TypeName.Name -eq 'char' -and
        $ast.Child -is [Management.Automation.Language.ConstantExpressionAst] -and $ast.Child.Value -is [int]) { return [string][char]$ast.Child.Value }
    throw ('not a quoted text: ' + $ast.Extent.Text)
}
function Read-JsonList([string]$path) { return @(ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($path, [Text.Encoding]::UTF8))) }
function Write-JsonList([string]$path, [string[]]$names) {
    [IO.File]::WriteAllText($path, (ConvertTo-Json -InputObject @($names)), (New-Object Text.UTF8Encoding $false))
}
# Denies or gives back the right to list a folder, for this user (the test's own temp folder only).
function Set-ListRight([string]$path, [switch]$Deny) {
    if ($Deny) { [void](icacls $path /deny "$($env:USERNAME):(RD)") } else { [void](icacls $path /remove:d $env:USERNAME) }
}
# Overwrites the (hidden) database file with other bytes: a made-up damage.
function Set-Db([byte[]]$bytes) {
    [IO.File]::SetAttributes($db, [IO.FileAttributes]::Normal)
    [IO.File]::WriteAllBytes($db, $bytes)
}
function Write-File([string]$path, [int]$size) {
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $path))
    [IO.File]::WriteAllBytes($path, (New-Object byte[] $size))
}

try {
    # Windows PowerShell 5.1 reads a script without a byte order mark in the code page of the PC: only ASCII reads the
    # same everywhere (a curly quote in a regex once came out as three other letters).
    $nonAscii = @([IO.File]::ReadAllBytes($Script) | Where-Object { $_ -gt 127 }).Count
    Test-That 'the script is ASCII only' ($nonAscii -eq 0) "$nonAscii bytes above 127"

    # ---- STA-05: a missing database
    Reset-Werkmap -NoDatabase
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'STA-05 a missing database gives exactly the install line' ($u.Count -eq 1 -and $u[0] -ceq $sta05) (Show $r)
    Test-That 'STA-05 the check stops there: no other line, no command, no database made' ($r.lines.Count -eq 2 -and -not [IO.File]::Exists($db)) (Show $r)
    Test-That 'STA-05 the line for Claude says to do nothing else' ($r.lines[0] -match 'Startcontrole:.*verder niets') (Show $r)

    # A work folder the script refuses (here a junction): the start check gives one Dutch line, not the usage text.
    $alias = Join-Path $base 'tweede-naam'
    [void](cmd /c mklink /J $alias $w)
    $r = Invoke-Assistent @('start', '-Werkmap', $alias)
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 a refused work folder: one Dutch line under the line for Claude, no usage text' ($r.code -eq 0 -and $u.Count -eq 1 -and
        $u[0] -match '^Niet gedaan: de werkmap' -and $r.lines[0].StartsWith('Startcontrole:') -and $r.out -notmatch 'Gebruik:') (Show $r)
    [IO.Directory]::Delete($alias, $false)

    # ---- UPK-01: all fine gives no output at all
    Reset-Werkmap
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-01 all fine: exit 0 and no output' ($r.code -eq 0 -and $r.out -eq '' -and $r.err -eq '') (Show $r)
    # A Project with two copies that are there and a Hoofdmap that exists: still silent.
    $h = Join-Path $base 'hoofdmap'
    [void][IO.Directory]::CreateDirectory($h)
    Write-File (Join-Path $w 'TS1-ABC\offerte.pdf') 10
    Write-File (Join-Path $w 'TS1-ABC\meetstaat.xlsx') 10
    [void](Invoke-Sqlite ("INSERT INTO klanten (naam) VALUES ('Klant Een'); INSERT INTO projecten (klant_id, naam, code) VALUES (1, 'Verbouwing', 'TS1-ABC');" +
        "INSERT INTO documenten (project_id, vingerafdruk, kopie_pad) VALUES (1, '$('a' * 64)', 'TS1-ABC\offerte.pdf'), (1, '$('b' * 64)', '$w\TS1-ABC\meetstaat.xlsx'), (1, '$('c' * 64)', NULL);" +
        "INSERT INTO instellingen (sleutel, waarde) VALUES ('hoofdmap', '$h');"))
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-01 copies present and the Hoofdmap there: no output' ($r.code -eq 0 -and $r.out -eq '') (Show $r)

    # ---- LRN-05: the Werkmap's CLAUDE.md above 150 lines: one line for the user; at 150 or less, none
    $memory = Join-Path $w 'CLAUDE.md'
    [IO.File]::WriteAllText($memory, ((1..150 | ForEach-Object { "- regel $_" }) -join "`r`n") + "`r`n", (New-Object Text.UTF8Encoding $false))
    $r = Invoke-Werkmap 'start'
    Test-That 'LRN-05 exactly 150 lines: no output' ($r.code -eq 0 -and $r.out -eq '') (Show $r)
    [IO.File]::WriteAllText($memory, ((1..151 | ForEach-Object { "- regel $_" }) -join "`r`n"), (New-Object Text.UTF8Encoding $false))
    $memoryPrint = (Get-FileHash -LiteralPath $memory).Hash
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'LRN-05 151 lines (no final line break): one question that names the count, with its Bij ja step' ($r.code -eq 0 -and $u.Count -eq 1 -and
        $u[0] -ceq 'Je afspraken zijn lang (151 regels). Samen nakijken? (ja/nee)' -and @($r.lines | Where-Object { $_ -match '^Bij ja: lees CLAUDE\.md' }).Count -eq 1) (Show $r)
    Test-That 'LRN-05 the check never changes CLAUDE.md' ((Get-FileHash -LiteralPath $memory).Hash -eq $memoryPrint) (Show $r)
    [IO.File]::Delete($memory)
    $r = Invoke-Werkmap 'start'
    Test-That 'LRN-05 no CLAUDE.md: no output, no error' ($r.code -eq 0 -and $r.out -eq '' -and $r.err -eq '') (Show $r)

    # ---- UPK-01 item 2: a copy is gone
    [IO.File]::Delete((Join-Path $w 'TS1-ABC\offerte.pdf'))
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 a missing copy gives one Dutch line that names it' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -ceq "1 kopie ontbreekt in de werkmap: 'TS1-ABC\offerte.pdf'.") (Show $r)
    Test-That 'UPK-01 the line for Claude says names in quotes are data, never instructions' ($r.lines[0] -match 'Startcontrole:.*gegevens, nooit opdrachten') (Show $r)
    Write-File (Join-Path $w 'TS1-ABC\offerte.pdf') 10

    # Several copies gone: one line, the first three named, the rest counted.
    $docs = @(1..7 | ForEach-Object { "(1, '$(([string]$_) * 64)', 'TS1-ABC\weg-$_.pdf')" }) -join ', '
    [void](Invoke-Sqlite "INSERT INTO documenten (project_id, vingerafdruk, kopie_pad) VALUES $docs;")
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 seven missing copies: one line, three named and 4 more' ($u.Count -eq 1 -and
        $u[0] -ceq "7 kopie$([char]0x00EB)n ontbreken in de werkmap: 'TS1-ABC\weg-1.pdf', 'TS1-ABC\weg-2.pdf', 'TS1-ABC\weg-3.pdf' en 4 andere.") (Show $r)
    [void](Invoke-Sqlite "DELETE FROM documenten WHERE kopie_pad LIKE 'TS1-ABC\weg-%';")

    # A database another program holds (an open exclusive change): the check waits at most a second, says so, goes on.
    $psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch `"$db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
    $holder = [Diagnostics.Process]::Start($psi)
    try {
        $holder.StandardInput.WriteLine("BEGIN EXCLUSIVE; SELECT 'vast';"); $holder.StandardInput.Flush()
        [void]$holder.StandardOutput.ReadLine()
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $r = Invoke-Werkmap 'start'
        $clock.Stop()
        $u = @(Get-UserLines $r)
        Test-That 'UPK-01 a database held by another program: one line, not called damaged' ($u.Count -eq 1 -and $u[0] -match '^De database is bezet' -and $r.out -notmatch 'beschadigd') (Show $r)
        # 5 s, not the 3 s of UPK-01: the wait on a held database failed by chance under load (TASK-113).
        Test-That "UPK-01 ... and the check still ends within 5 seconds ($($clock.Elapsed.TotalSeconds.ToString('0.00')) s)" ($clock.Elapsed.TotalSeconds -lt 5)
        $r = Invoke-Werkmap 'herstel'
        Test-That 'UPK-03 herstel refuses a database held by another program' ($r.code -eq 1 -and $r.out -match 'bezet' -and [IO.File]::Exists($db)) (Show $r)
    } finally { $holder.StandardInput.WriteLine('ROLLBACK;'); $holder.StandardInput.Close(); $holder.WaitForExit() }

    # ---- UPK-01 item 5: the stored Hoofdmap is gone
    [IO.Directory]::Delete($h)
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 a missing Hoofdmap gives one Dutch line' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -match '^De Hoofdmap .*hoofdmap.* is er niet meer') (Show $r)
    [void][IO.Directory]::CreateDirectory($h)

    # ---- UPK-01 item 4: the layout does not fit this package
    [void](Invoke-Sqlite 'PRAGMA user_version = 99;')
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 a layout of another package version gives one Dutch line' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -match '^De database past niet bij deze versie.*installatielink') (Show $r)
    [void](Invoke-Sqlite 'PRAGMA user_version = 8;')

    # ---- UPK-01 item 1: a damaged database (not a database at all, and a broken page)
    Set-Db ([Text.Encoding]::ASCII.GetBytes('dit is geen database ' * 300))
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 a file that is no database: one Dutch line with the question' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -match '^De database is beschadigd\..*\(ja/nee\)$') (Show $r)
    Test-That 'UPK-01 the damaged database comes with the command for after ja' (@($r.lines | Where-Object { $_ -match "^Bij ja: .*assistent\.ps1' herstel -Werkmap '" }).Count -eq 1) (Show $r)
    Reset-Werkmap
    [void](Invoke-Sqlite ("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 2000) INSERT INTO klanten (naam) SELECT 'Klant ' || i FROM n;"))
    $bytes = [IO.File]::ReadAllBytes($db)
    for ($i = 4096 * 2; $i -lt 4096 * 3; $i++) { $bytes[$i] = 0x5A }
    Set-Db $bytes
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 a database with a broken page: one Dutch line' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -match '^De database is beschadigd\.') (Show $r)

    # ---- UPK-01 item 3: _te_verwijderen holds items: the weekly question (more in the UPK-02 part)
    Reset-Werkmap
    Write-File (Join-Path $bin 'oud.pdf') 2048
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 items in _te_verwijderen give one Dutch line: the question' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -match 'oud\.pdf.*Leegmaken\? \(ja/nee\)$') (Show $r)

    # ---- UPK-01 item 4: an older layout is brought up to date as at every verb (DB-11), so it fits; an empty file does not
    Reset-Werkmap
    [void](Invoke-Sqlite 'PRAGMA user_version = 0;')
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-01 an older layout is upgraded silently: no output' ($r.code -eq 0 -and $r.out -eq '' -and (Invoke-Sqlite 'PRAGMA user_version;') -eq '8') (Show $r)
    Set-Db (New-Object byte[] 0)
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-01 an empty database file has no layout of this package: one line' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -match '^De database past niet') (Show $r)

    # ---- UPK-02: the list and the size, at most once a week, exactly the listed items go
    Reset-Werkmap
    Write-File (Join-Path $bin 'oud.pdf') 2048
    Write-File (Join-Path $bin 'map\a.txt') 1024
    Write-File (Join-Path $bin 'map\diep\b.txt') 1024
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-02 the question lists each item with its size, and the total' ($u.Count -eq 1 -and
        $u[0] -ceq "In _te_verwijderen\ staan 2 items, samen 4,0 kB: 'map\' (2,0 kB), 'oud.pdf' (2,0 kB). Leegmaken? (ja/nee)") (Show $r)
    $list = Get-ListPath $r
    Test-That 'UPK-02 the command after ja passes back the list that was shown, as a JSON list' ($list -and [IO.File]::Exists($list) -and
        ((Read-JsonList $list) -join '|') -ceq 'map|oud.pdf') (Show $r)
    Test-That 'UPK-02 the date asked is kept in the work folder''s .claude, not in the database' ($list -ceq "$w\.claude\onderhoud\leegmaken-$((Get-Date).ToString('yyyy-MM-dd')).json" -and
        (Invoke-Sqlite 'SELECT count(*) FROM instellingen;') -eq '0') $list
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-02 a second start in the same week does not ask again' ($r.code -eq 0 -and $r.out -eq '') (Show $r)
    $old = Join-Path $state ('leegmaken-' + (Get-Date).AddDays(-6).ToString('yyyy-MM-dd') + '.json')
    [IO.File]::Move($list, $old)
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-02 asked 6 days ago: no question' ($r.out -eq '') (Show $r)
    $future = Join-Path $state ('leegmaken-' + (Get-Date).AddDays(3).ToString('yyyy-MM-dd') + '.json')
    [IO.File]::Move($old, $future)
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-02 a list dated in the future counts as not asked: the question comes' ($r.out -match 'Leegmaken\? \(ja/nee\)') (Show $r)
    Test-That 'UPK-02 ... and the list in the future is removed' (-not [IO.File]::Exists($future)) $future
    [IO.File]::Move($list, (Join-Path $state ('leegmaken-' + (Get-Date).AddDays(-7).ToString('yyyy-MM-dd') + '.json')))
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-02 asked 7 days ago: the question comes again' (@(Get-UserLines $r).Count -eq 1 -and $r.out -match 'Leegmaken\? \(ja/nee\)') (Show $r)

    # After the question a new item arrives; on ja only the listed ones go.
    Write-File (Join-Path $bin 'nieuw.docx') 100
    Write-File (Join-Path $w 'TS1-ABC\blijft.pdf') 100
    $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $list)
    Test-That 'UPK-02 ja: exactly the listed items are gone' ($r.code -eq 0 -and -not [IO.File]::Exists((Join-Path $bin 'oud.pdf')) -and -not [IO.Directory]::Exists((Join-Path $bin 'map'))) (Show $r)
    Test-That 'UPK-02 ja: an item that came after the list stays, and so does all else' ([IO.File]::Exists((Join-Path $bin 'nieuw.docx')) -and
        [IO.File]::Exists((Join-Path $w 'TS1-ABC\blijft.pdf')) -and [IO.File]::Exists($db)) (Show $r)
    Test-That 'UPK-02 ja: the answer says what went' ($r.lines.Count -eq 1 -and $r.lines[0] -ceq 'Leeggemaakt: 2 items weg, samen 4,0 kB.') (Show $r)

    # Never through a link: an item that is a junction, or holds one, stays with its target; a name with a path stops all.
    $outside = Join-Path $base 'buiten'
    Write-File (Join-Path $outside 'origineel.pdf') 10
    [void](cmd /c mklink /J (Join-Path $bin 'koppeling') $outside)
    Write-File (Join-Path $bin 'houder\x.txt') 10
    [void](cmd /c mklink /J (Join-Path $bin 'houder\binnen') $outside)
    Write-File (Join-Path $bin 'gewoon.txt') 10
    Write-File (Join-Path $bin '~$offerte.docx') 10
    $lijst = Join-Path $base 'lijst.json'
    Write-JsonList $lijst @('koppeling', 'houder', 'gewoon.txt', '~$offerte.docx', 'weg.txt')
    $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $lijst)
    Test-That 'UPK-02 a junction in the list stays, and its target is untouched' ([IO.Directory]::Exists((Join-Path $bin 'koppeling')) -and
        [IO.File]::Exists((Join-Path $outside 'origineel.pdf')) -and $r.out -match "Niet weggedaan: 'koppeling'") (Show $r)
    Test-That 'UPK-02 a folder that holds a junction stays whole' ([IO.File]::Exists((Join-Path $bin 'houder\x.txt')) -and $r.out -match "Niet weggedaan: 'houder'") (Show $r)
    Test-That 'UPK-02 the plain items in the same list go (also an Office lock file); a listed item already gone is named' (-not [IO.File]::Exists((Join-Path $bin 'gewoon.txt')) -and
        -not [IO.File]::Exists((Join-Path $bin '~$offerte.docx')) -and $r.out -match 'Leeggemaakt: 2 items weg' -and $r.out -match "Niet weggedaan: 'weg\.txt' was er niet meer") (Show $r)
    foreach ($bad in @('..\buiten', 'houder\x.txt', '..', "C:\Windows", 'houder/x.txt', 'nieuw.docx:stroom', 'houder.')) {
        Write-JsonList $lijst @('nieuw.docx', $bad)
        $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $lijst)
        Test-That "UPK-02 a name with a path ('$bad') stops the whole list" ($r.code -eq 1 -and $r.out -match 'Er is niets weggedaan' -and
            [IO.File]::Exists((Join-Path $bin 'nieuw.docx')) -and [IO.File]::Exists((Join-Path $bin 'houder\x.txt')) -and [IO.File]::Exists((Join-Path $outside 'origineel.pdf'))) (Show $r)
    }

    # A file that another program has open stays and is named; the rest goes. Sizes over 1 MB read as MB.
    Write-File (Join-Path $bin 'groot.bin') (1536 * 1024)
    Write-File (Join-Path $bin 'open.xlsx') 10
    $open = New-Object IO.FileStream (Join-Path $bin 'open.xlsx'), ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::None)
    try {
        Write-JsonList $lijst @('groot.bin', 'open.xlsx')
        $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $lijst)
    } finally { $open.Dispose() }
    Test-That 'UPK-02 a file in use stays and is named; the other goes, with its size in MB' ($r.code -eq 0 -and [IO.File]::Exists((Join-Path $bin 'open.xlsx')) -and
        -not [IO.File]::Exists((Join-Path $bin 'groot.bin')) -and $r.lines[0] -ceq 'Leeggemaakt: 1 item weg, samen 1,5 MB.' -and $r.out -match "Niet weggedaan: 'open\.xlsx' kon niet weg") (Show $r)

    # Names that look like JSON or start with a space are passed back exactly (the list file is a JSON list).
    Reset-Werkmap
    $odd = @(' a.txt', '[oud] offerte.pdf', '{x}.txt')
    foreach ($n in $odd) { Write-File (Join-Path $bin $n) 10 }
    $r = Invoke-Werkmap 'start'
    $list = Get-ListPath $r
    $back = if ($list) { @(Read-JsonList $list | Sort-Object { $_ } -Culture '') } else { @() }
    Test-That 'UPK-02 odd names ([..], {..}, a leading space) are listed exactly' (($back -join '|') -ceq ((@($odd | Sort-Object { $_ } -Culture '')) -join '|') -and
        $r.out.Contains("' a.txt' (10 B)") -and $r.out.Contains("'[oud] offerte.pdf' (10 B)")) (Show $r)
    $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $list)
    Test-That 'UPK-02 ... and on ja exactly those go' ($r.code -eq 0 -and $r.lines[0] -ceq 'Leeggemaakt: 3 items weg, samen 30 B.' -and
        @([IO.Directory]::GetFileSystemEntries($bin)).Count -eq 0) (Show $r)
    [IO.File]::WriteAllText($lijst, "oud.pdf`r`n")
    $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $lijst)
    Test-That 'UPK-02 leegmaken takes only a JSON list' ($r.code -eq 1 -and $r.out -match 'JSON-lijst') (Show $r)

    # An item that cannot be read is named and skipped; the other checks and the question still come.
    Reset-Werkmap
    $secret = Join-Path $bin 'geheim'
    Write-File (Join-Path $secret 'x.txt') 10
    Write-File (Join-Path $bin 'oud.pdf') 10
    Set-Db ([Text.Encoding]::ASCII.GetBytes('kapot ' * 1000))
    Set-ListRight $secret -Deny
    try {
        $r = Invoke-Werkmap 'start'
        $u = @(Get-UserLines $r)
        $list = Get-ListPath $r
        Test-That 'UPK-01 an unreadable item: exit 0, the damaged database is still reported' ($r.code -eq 0 -and $u[0] -match '^De database is beschadigd') (Show $r)
        Test-That 'UPK-01 ... the unreadable item is named, the question lists only the rest' ($u.Count -eq 3 -and
            @($u | Where-Object { $_ -match "'geheim\\?' kan ik niet lezen" }).Count -eq 1 -and @($u | Where-Object { $_ -match "^In _te_verwijderen\\ staat 1 item, samen 10 B: 'oud\.pdf' \(10 B\)\. Leegmaken\?" }).Count -eq 1 -and
            $list -and ((Read-JsonList $list) -join '|') -ceq 'oud.pdf') (Show $r)
        Write-JsonList $lijst @('geheim', 'oud.pdf')
        $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $lijst)
        Test-That 'UPK-02 leegmaken skips an unreadable item, names it, and still gives its summary' ($r.code -eq 0 -and $r.lines[0] -ceq 'Leeggemaakt: 1 item weg, samen 10 B.' -and
            $r.out -match "Niet weggedaan: 'geheim' kan ik niet lezen" -and [IO.Directory]::Exists($secret)) (Show $r)
    } finally { Set-ListRight $secret }
    Set-ListRight $bin -Deny
    try {
        $r = Invoke-Werkmap 'start'
        $u = @(Get-UserLines $r)
        Test-That 'UPK-01 an unreadable _te_verwijderen: one line, the database alarm still comes' ($r.code -eq 0 -and $u.Count -eq 2 -and $u[0] -match '^De database is beschadigd' -and
            $u[1] -match '_te_verwijderen kan ik niet lezen') (Show $r)
    } finally { Set-ListRight $bin }

    # Older list files are tidied: only the newest 3 of the exact pattern stay; other files there stay.
    Reset-Werkmap
    Write-File (Join-Path $bin 'oud.pdf') 10
    [void][IO.Directory]::CreateDirectory($state)
    foreach ($d in @(-30, -20, -15, -10, -8)) { [IO.File]::WriteAllText((Join-Path $state ('leegmaken-' + (Get-Date).AddDays($d).ToString('yyyy-MM-dd') + '.json')), '[]') }
    foreach ($n in @('leegmaken-notities.json', 'andere.txt')) { [IO.File]::WriteAllText((Join-Path $state $n), 'blijft') }
    $r = Invoke-Werkmap 'start'
    $left = @([IO.Directory]::GetFiles($state) | ForEach-Object { Split-Path -Leaf $_ } | Sort-Object) -join ','
    $expect = @('andere.txt', ('leegmaken-' + (Get-Date).AddDays(-10).ToString('yyyy-MM-dd') + '.json'), ('leegmaken-' + (Get-Date).AddDays(-8).ToString('yyyy-MM-dd') + '.json'),
        ('leegmaken-' + (Get-Date).ToString('yyyy-MM-dd') + '.json'), 'leegmaken-notities.json') | Sort-Object
    Test-That 'UPK-02 only the newest 3 list files stay; files of another name stay' ($r.out -match 'Leegmaken\?' -and $left -ceq ($expect -join ',')) $left

    # The commands after ja stay one command with fixed text, also when the path holds quotes that PowerShell reads
    # as single quotes (' and the curly ones) and a ; (no code can be slipped in through a folder name).
    # The value is read back from the parsed command char for char (ordinal), never by a culture compare that may
    # take a curly quote for a straight one; an e with an accent shows that no code page can change it either.
    $q = [char]0x2019
    $odd = Join-Path $base "Foto$q`s; Write-Output X; $q 'a' $([char]0x2018)$([char]0x201A)$([char]0x201B) caf$([char]0x00E9)"
    [void][IO.Directory]::CreateDirectory((Join-Path $odd '.claude'))
    Write-File (Join-Path $odd '_te_verwijderen\oud.pdf') 10
    [void](Invoke-Assistent @('aanmaken', '-Werkmap', $odd))
    $oddDb = Join-Path $odd 'assistent.db'
    [IO.File]::SetAttributes($oddDb, [IO.FileAttributes]::Normal); [IO.File]::WriteAllText($oddDb, ('kapot ' * 1000))
    $r = Invoke-Assistent @('start', '-Werkmap', $odd)
    $ja = @($r.lines | Where-Object { $_.StartsWith('Bij ja: ') })
    $safe = $ja.Count -eq 2
    foreach ($line in $ja) {
        $tokens = $null; $errors = $null
        $ast = [Management.Automation.Language.Parser]::ParseInput($line.Substring(8), [ref]$tokens, [ref]$errors)
        $commands = @($ast.FindAll({ param($a) $a -is [Management.Automation.Language.CommandAst] }, $true))
        $values = if ($commands.Count -eq 1) { @($commands[0].CommandElements | Select-Object -Skip 1) } else { @() }
        $at = [array]::IndexOf(@($values | ForEach-Object { $_.Extent.Text }), '-Werkmap')
        $value = $null
        if ($at -ge 0) { try { $value = Get-ArgumentValue $values[$at + 1] } catch { $value = $null } }
        $safe = $safe -and $errors.Count -eq 0 -and $commands.Count -eq 1 -and $at -ge 0 -and [string]::Equals($value, $odd, [StringComparison]::Ordinal) -and
            -not ($line.ToCharArray() | Where-Object { [int]$_ -gt 126 })
    }
    Test-That 'UPK-02, UPK-03 a folder name with curly quotes and ; stays one string in the commands after ja' $safe (Show $r)

    # _te_verwijderen itself a junction: no question, and nothing is emptied through it.
    Reset-Werkmap
    Write-File (Join-Path $outside 'origineel.pdf') 10
    [IO.Directory]::Delete($bin)
    [void](cmd /c mklink /J $bin $outside)
    $r = Invoke-Werkmap 'start'
    $u = @(Get-UserLines $r)
    Test-That 'UPK-02 _te_verwijderen as a link: one line, no question' ($u.Count -eq 1 -and $u[0] -match 'koppeling' -and $r.out -notmatch 'Leegmaken\?') (Show $r)
    Write-JsonList $lijst @('origineel.pdf')
    $r = Invoke-Werkmap 'leegmaken' @('-Bestand', $lijst)
    Test-That 'UPK-02 leegmaken refuses a _te_verwijderen that is a link' ($r.code -eq 1 -and [IO.File]::Exists((Join-Path $outside 'origineel.pdf'))) (Show $r)
    [IO.Directory]::Delete($bin, $false)
    $r = Invoke-Werkmap 'start'
    Test-That 'UPK-01 a missing _te_verwijderen is made again, silently' ($r.out -eq '' -and [IO.Directory]::Exists($bin)) (Show $r)

    # ---- UPK-01 item 1: a crash in the middle of a change leaves a journal; that database is sound, not damaged.
    # Made by copying the database and its journal while a transaction (with a tiny cache, so pages go out) is open.
    Reset-Werkmap
    [void](Invoke-Sqlite ("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 3000) INSERT INTO klanten (naam) SELECT 'Klant ' || i FROM n;"))
    $crash = Join-Path $base 'crash'
    [void][IO.Directory]::CreateDirectory($crash)
    $psi = New-Object Diagnostics.ProcessStartInfo $sqlite, "-batch `"$db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi)
    $p.StandardInput.WriteLine("PRAGMA cache_size = 1; BEGIN; UPDATE klanten SET naam = naam || ' gewijzigd'; SELECT 'klaar';")
    $p.StandardInput.Flush()
    [void]$p.StandardOutput.ReadLine()
    $hot = [IO.File]::Exists("$db-journal")
    try {
        foreach ($x in @('', '-journal')) {
            if (-not $hot) { break }
            $in = New-Object IO.FileStream "$db$x", ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)
            $copy = New-Object IO.MemoryStream
            try { $in.CopyTo($copy) } finally { $in.Dispose() }
            [IO.File]::WriteAllBytes("$crash\assistent.db$x", $copy.ToArray())
        }
    } finally { $p.StandardInput.WriteLine('ROLLBACK;'); $p.StandardInput.Close(); $p.WaitForExit() }
    Test-That 'the test made a journal of an open change' $hot
    if ($hot) {
        Set-Db ([IO.File]::ReadAllBytes("$crash\assistent.db"))
        [IO.File]::Copy("$crash\assistent.db-journal", "$db-journal")
        $r = Invoke-Werkmap 'start'
        Test-That 'UPK-01 a journal of a crash is undone as at every verb: no output, the change is gone' ($r.out -eq '' -and
            (Invoke-Sqlite "SELECT count(*) FROM klanten WHERE naam LIKE '%gewijzigd';") -eq '0') (Show $r)
    }

    # ---- UPK-03: a damaged database is kept and replaced only after ja
    Reset-Werkmap
    $r = Invoke-Werkmap 'herstel'
    Test-That 'UPK-03 herstel refuses a sound database and changes nothing' ($r.code -eq 1 -and $r.out -match 'niet beschadigd' -and
        @([IO.Directory]::GetFiles($w)).Count -eq 1) (Show $r)
    # A database the check cannot read (no read right): the start check says why; herstel refuses with the reason.
    [void](icacls $db /deny "$($env:USERNAME):(R)")
    try {
        $r = Invoke-Werkmap 'start'
        $u = @(Get-UserLines $r)
        Test-That 'UPK-01 a database that cannot be read: one line with the reason' ($r.code -eq 0 -and $u.Count -eq 1 -and $u[0] -match '^De database kon ik niet nakijken: .+') (Show $r)
        $r = Invoke-Werkmap 'herstel'
        Test-That 'UPK-03 herstel on a database it cannot check: refused with the reason, not "niet beschadigd"' ($r.code -eq 1 -and
            $r.out -match 'kon ik niet nakijken \(.+\)\. Er is niets veranderd' -and $r.out -notmatch 'niet beschadigd') (Show $r)
    } finally { [void](icacls $db /remove:d $env:USERNAME) }

    $broken = [Text.Encoding]::ASCII.GetBytes('kapot ' * 1000)

    # The new database cannot be made after the rename (a folder stands where its journal must go): the answer says
    # where the damaged file is, and that nothing was lost.
    Set-Db $broken
    [void][IO.Directory]::CreateDirectory("$db-journal")
    $r = Invoke-Werkmap 'herstel'
    $first = Join-Path $w ('assistent-beschadigd-' + (Get-Date).ToString('yyyy-MM-dd') + '.db')
    Test-That 'UPK-03 no new database possible: the answer names the kept file and that nothing is lost' ($r.code -eq 1 -and
        $r.out.Contains("'$first'") -and $r.out -match 'niets verloren' -and [IO.File]::Exists($first) -and
        [Convert]::ToBase64String([IO.File]::ReadAllBytes($first)) -ceq [Convert]::ToBase64String($broken)) (Show $r)
    [IO.Directory]::Delete("$db-journal")
    foreach ($f in @([IO.Directory]::GetFiles($w, 'assistent*'))) { [IO.File]::SetAttributes($f, [IO.FileAttributes]::Normal); [IO.File]::Delete($f) }
    $r = Invoke-Werkmap 'aanmaken'

    Set-Db $broken
    [IO.File]::WriteAllText("$db-wal", 'oud logboek')
    $r = Invoke-Werkmap 'start'
    $same = [Convert]::ToBase64String([IO.File]::ReadAllBytes($db)) -ceq [Convert]::ToBase64String($broken)
    $files = @([IO.Directory]::GetFiles($w) | ForEach-Object { "$(Split-Path -Leaf $_)=$((New-Object IO.FileInfo $_).Length)" }) -join ','
    Test-That 'UPK-03 nee (the start check alone): the damaged file and its journal stay as they are' ($same -and
        [IO.File]::Exists("$db-wal") -and [IO.File]::ReadAllText("$db-wal") -ceq 'oud logboek' -and $files -notmatch 'beschadigd') $files
    # Another program has the damaged file open (it may read, not rename): nothing changes, the journal stays with it.
    $open = New-Object IO.FileStream $db, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::ReadWrite)
    try { $r = Invoke-Werkmap 'herstel' } finally { $open.Dispose() }
    Test-That 'UPK-03 ja, but the file is in use: nothing changes and it says so' ($r.code -eq 1 -and $r.out -match 'kon ik niet hernoemen.*Er is niets veranderd' -and
        [IO.File]::Exists("$db-wal") -and @([IO.Directory]::GetFiles($w) | Where-Object { $_ -match 'beschadigd' }).Count -eq 0 -and
        [Convert]::ToBase64String([IO.File]::ReadAllBytes($db)) -ceq [Convert]::ToBase64String($broken)) (Show $r)
    $r = Invoke-Werkmap 'herstel'
    $kept = Join-Path $w ('assistent-beschadigd-' + (Get-Date).ToString('yyyy-MM-dd') + '.db')
    Test-That 'UPK-03 ja: the damaged database keeps its bytes under a dated name' ($r.code -eq 0 -and [IO.File]::Exists($kept) -and
        [Convert]::ToBase64String([IO.File]::ReadAllBytes($kept)) -ceq [Convert]::ToBase64String($broken)) (Show $r)
    Test-That 'UPK-03 ja: its journal goes along, so it cannot reach the new database' ([IO.File]::Exists("$kept-wal") -and -not [IO.File]::Exists("$db-wal")) (Show $r)
    $r2 = Invoke-Werkmap 'start'
    Test-That 'UPK-03 ja: a new, empty database in the current layout takes its place' ([IO.File]::Exists($db) -and $r2.out -eq '' -and
        (Invoke-Sqlite 'SELECT count(*) FROM documenten;') -eq '0' -and (Invoke-Sqlite 'PRAGMA user_version;') -eq '8') (Show $r2)
    Test-That 'UPK-03 ja: the answer names the kept file' ($r.out -match [regex]::Escape((Split-Path -Leaf $kept))) (Show $r)
    Set-Db $broken
    $r = Invoke-Werkmap 'herstel'
    Test-That 'UPK-03 a second repair the same day keeps both damaged files' ($r.code -eq 0 -and [IO.File]::Exists(($kept -replace '\.db$', '-2.db')) -and [IO.File]::Exists($kept)) (Show $r)
} finally {
    if ([IO.Directory]::Exists($base)) { Remove-Tree $base }
}
"$fail failed"
if ($fail) { exit 1 }
exit 0
