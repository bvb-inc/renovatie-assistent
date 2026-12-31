# Copies, moves, renames and makes folders in the work folder for Claude (GRD-08). Every step is checked at the
# moment it runs, so a bundle of steps can never overwrite a file, write through a link, or write a file that
# steers Claude: a check before the whole command cannot see what its earlier steps change (fourth review, 17 Dec).
# The Windows calls themselves refuse an existing target, so nothing is ever overwritten. Stops at the first refusal.
# Use: schrijf.ps1 -Werkmap <werkmap> kopieer <bestand> <nieuw bestand> | verplaats <van> <naar> |
#      hernoem <pad> <nieuwe naam> | map <map> ...
# Windows PowerShell 5.1 compatible; ASCII only.
param(
    [string]$Werkmap,
    [Parameter(ValueFromRemainingArguments = $true)][string[]]$Stappen
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false
# Names of files and folders that steer Claude: settings, tools, instructions (GRD-04).
$steering = @('.claude', '.git', '.mcp.json', 'claude.md', 'claude.local.md', 'agents.md', 'assistent.db',
    # TASK-63: the side files SQLite keeps next to the database
    'assistent.db-journal', 'assistent.db-wal', 'assistent.db-shm')
# Files that make Windows contact a server by itself through an icon or link path (GRD-11).
$contactFiles = '(?i)\.(url|lnk|scf|library-ms|searchconnector-ms|website)$|^desktop\.ini$'
$usage = "Gebruik: schrijf.ps1 -Werkmap '<werkmap>' en dan stappen: kopieer '<bestand>' '<nieuw bestand>', " +
    "verplaats '<van>' '<naar>', hernoem '<pad>' '<nieuwe naam>', map '<map>'. Elk pad voluit."
$script:done = 0

function Stop-Schrijf([string]$message) {
    [Console]::Out.WriteLine($message)
    if ($script:done) { [Console]::Out.WriteLine("Wel gedaan: $($script:done) stap(pen) hierboven. De stappen hierna zijn niet uitgevoerd.") }
    exit 1
}

# A full local path: a drive letter, and nothing that Windows reads in another way (no network path, no .., no stream).
function Test-FullPath([string]$path) {
    if ($path -cnotmatch '^[A-Za-z]:\\[^\\]' -or $path -match '[\x00-\x1f"<>|*?~/`]') { return $false }
    foreach ($part in $path.Substring(3).Split('\')) {
        if (-not $part -or $part -match '[.\s]$' -or $part.Contains(':')) { return $false }
    }
    return $true
}

function Test-Exists([string]$path) { return [IO.File]::Exists($path) -or [IO.Directory]::Exists($path) }

function Test-Link([string]$path) {
    try { return [bool]([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReparsePoint) } catch { return $true }
}

# $null when the path may be written: inside the work folder, no file that steers Claude, no link on the way.
function Get-WorkProblem([string]$path) {
    if (-not (Test-FullPath $path)) { return 'dit is geen volledig pad zonder vreemde tekens' }
    if (-not $path.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { return 'dit ligt buiten de werkmap' }
    $parts = $path.Substring($root.Length + 1).Split('\')
    foreach ($part in $parts) {
        if ($steering -contains $part.ToLowerInvariant()) { return 'dit is een bestand of map die Claude stuurt' }
        if ($part -match $contactFiles) { return 'zo een bestand laat Windows zelf contact zoeken met een server' }
    }
    $walk = $root
    foreach ($part in $parts) {
        $walk = $walk + '\' + $part
        if (-not (Test-Exists $walk)) { break }
        if (Test-Link $walk) { return 'dit loopt via een koppeling naar een andere map' }
    }
    return $null
}

# Checks a target: allowed, its folder exists, and nothing is there yet.
function Test-Target([string]$step, [string]$target) {
    $problem = Get-WorkProblem $target
    if ($problem) { Stop-Schrijf "Niet gedaan: $step naar '$target': $problem." }
    $parent = [IO.Path]::GetDirectoryName($target)
    if (-not [IO.Directory]::Exists($parent)) { Stop-Schrijf "Niet gedaan: $step naar '$target': de map '$parent' bestaat niet. Maak ze eerst met: map '$parent'." }
    if (Test-Exists $target) { Stop-Schrijf "Niet gedaan: $step naar '$target': daar staat al iets. Ik overschrijf nooit." }
}

function Move-Entry([string]$step, [string]$source, [string]$target) {
    $problem = Get-WorkProblem $source
    if ($problem) { Stop-Schrijf "Niet gedaan: $step '$source': $problem." }
    if (-not (Test-Exists $source)) { Stop-Schrijf "Niet gedaan: $step '$source': dat bestaat niet." }
    Test-Target $step $target
    if ([IO.Directory]::Exists($source)) { [IO.Directory]::Move($source, $target) } else { [IO.File]::Move($source, $target) }
}

if (-not $Werkmap -or -not (Test-FullPath $Werkmap) -or -not [IO.Directory]::Exists($Werkmap) -or (Test-Link $Werkmap)) {
    Stop-Schrijf "Niet gedaan: de werkmap '$Werkmap' is geen bestaande, gewone map. $usage"
}
$root = $Werkmap
if (-not $Stappen -or $Stappen.Count -eq 0) { Stop-Schrijf $usage }

try {
    $i = 0
    while ($i -lt $Stappen.Count) {
        $step = $Stappen[$i].ToLowerInvariant()
        $need = @{ 'kopieer' = 2; 'verplaats' = 2; 'hernoem' = 2; 'map' = 1 }[$step]
        if (-not $need) { Stop-Schrijf "Niet gedaan: '$($Stappen[$i])' is geen stap. $usage" }
        if ($i + $need -gt $Stappen.Count - 1) { Stop-Schrijf "Niet gedaan: bij '$step' ontbreekt een pad. $usage" }
        $a = $Stappen[$i + 1]
        $b = if ($need -eq 2) { $Stappen[$i + 2] } else { $null }
        switch ($step) {
            'kopieer' {
                if (-not (Test-FullPath $a) -or -not [IO.File]::Exists($a)) { Stop-Schrijf "Niet gedaan: kopieer '$a': dat is geen bestaand bestand met een volledig pad." }
                Test-Target 'kopieer' $b
                [IO.File]::Copy($a, $b, $false)
                [Console]::Out.WriteLine("Gekopieerd: '$a' naar '$b'.")
            }
            'verplaats' {
                Move-Entry 'verplaats' $a $b
                [Console]::Out.WriteLine("Verplaatst: '$a' naar '$b'.")
            }
            'hernoem' {
                if ($b -match '[\\/:]' -or -not $b -or $b -match '[.\s]$') { Stop-Schrijf "Niet gedaan: hernoem '$a': '$b' is geen gewone naam." }
                $target = [IO.Path]::GetDirectoryName($a) + '\' + $b
                Move-Entry 'hernoem' $a $target
                [Console]::Out.WriteLine("Hernoemd: '$a' naar '$b'.")
            }
            'map' {
                $problem = Get-WorkProblem $a
                if ($problem) { Stop-Schrijf "Niet gedaan: map '$a': $problem." }
                if ([IO.Directory]::Exists($a)) { [Console]::Out.WriteLine("Map bestond al: '$a'.") }
                else { [void][IO.Directory]::CreateDirectory($a); [Console]::Out.WriteLine("Map gemaakt: '$a'.") }
            }
        }
        $script:done++
        $i += $need + 1
    }
} catch {
    Stop-Schrijf ("Niet gedaan: Windows weigerde de stap: " + $_.Exception.Message)
}
[Console]::Out.WriteLine("Klaar: $($script:done) stap(pen).")
exit 0
