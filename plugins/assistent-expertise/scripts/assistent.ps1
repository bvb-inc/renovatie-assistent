# The one entry script of the expertise plugin (seam S2): the database assistent.db in the work folder.
# Every fact lives in a Document first; the database links each row to its Document (ADR 0002). Amounts are whole
# cents; no column holds a total, a sum per Post or an amount incl. VAT: scripts compute those (DB-01).
# Shares and rates are whole hundredths of a percent (_bp): 9000 = 90%, 600 = 6%.
# sqlite3.exe: the official tool, pinned in ..\sqlite3.json; any other file is refused (INS-06).
# Every text value goes to SQLite as hex bytes, so no text can change a statement.
# Use: assistent.ps1 <verb> -Werkmap <werkmap> [options]
# Windows PowerShell 5.1 compatible; ASCII only.
param(
    [Parameter(Position = 0)][string]$Verb,
    [string]$Werkmap,
    [string]$Naam,
    [string]$Klant,
    [string]$Code,
    [string]$Adres,
    [string]$Project,
    [string]$Vingerafdruk,
    [string]$Origineel,
    [string]$Kopie,
    [string]$Datum,
    [string]$Bestand,
    [string]$Nummer,
    [string]$Fase,
    [string]$Aandeel,
    [string]$Telt,
    [switch]$TeltNietOp
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false
# The input of sqlite3 takes the console's input encoding; on a UTF-8 console (code page 65001) .NET would write a
# byte order mark first, and sqlite3 refuses that line. The same code page without the mark changes nothing else.
try { if ([Console]::InputEncoding.GetPreamble().Length -gt 0) { [Console]::InputEncoding = New-Object Text.UTF8Encoding $false } } catch { }
$usage = "Gebruik: assistent.ps1 <opdracht> -Werkmap '<werkmap>' ...; opdrachten: aanmaken; " +
    "klant -Naam; project -Klant <nummer> -Naam -Code [-Adres] [-Aandeel <honderdsten %> -Telt <wat telt mee>]; " +
    "projectgegevens -Code; coordinatiefee -Code -Aandeel <honderdsten %> -Telt <wat telt mee>; " +
    "document -Project <code> -Vingerafdruk [-Origineel] [-Kopie] [-Datum jjjj-mm-dd]; " +
    "opslaan -Bestand <lezing.json>; lezing -Vingerafdruk; " +
    "fase -Project <code> -Nummer <vordering> -Fase verstuurd|goedgekeurd|gefactureerd; controle."

function Stop-Assistent([string]$message) {
    [Console]::Out.WriteLine($message)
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

function Test-Link([string]$path) {
    try { return [bool]([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReparsePoint) } catch { return $true }
}

# The pinned sqlite3.exe, or a refusal: a file with another fingerprint never runs. The file stays open (others may
# only read it) from the check until the script ends, so nobody can change, rename or delete it in between; a link
# is refused, because the link itself could be swapped.
function Get-Sqlite {
    try { $pin = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\sqlite3.json')) | ConvertFrom-Json }
    catch { Stop-Assistent 'Niet gedaan: sqlite3.json ontbreekt of is stuk. Herstel de installatie.' }
    $exe = $env:ASSISTENT_SQLITE3
    if (-not $exe) { $exe = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\bin\$($pin.exe)")) }
    if (-not (Test-FullPath $exe) -or -not [IO.File]::Exists($exe)) {
        Stop-Assistent "Niet gedaan: sqlite3.exe ontbreekt ('$exe'). Herstel de installatie."
    }
    if (Test-Link $exe) { Stop-Assistent "Niet gedaan: '$exe' is een koppeling, geen gewoon bestand." }
    try {
        $sha = [Security.Cryptography.SHA256]::Create()
        $script:sqliteLock = New-Object IO.FileStream $exe, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::Read)
        $hash = -join ($sha.ComputeHash($script:sqliteLock) | ForEach-Object { $_.ToString('x2') })
    } catch { Stop-Assistent "Niet gedaan: '$exe' kan ik niet lezen." }
    if ($hash -ne $pin.exe_sha256) {
        Stop-Assistent "Niet gedaan: '$exe' is niet de vastgelegde sqlite3.exe $($pin.version) (vingerafdruk klopt niet)."
    }
    return $exe
}

# Text as a SQL value that no text can break out of: its UTF-8 bytes in hex.
function ConvertTo-SqlText($value) {
    if ($null -eq $value) { return 'NULL' }
    $bytes = (New-Object Text.UTF8Encoding $false).GetBytes([string]$value)
    if ($bytes.Length -eq 0) { return "''" }
    return "CAST(X'" + (-join ($bytes | ForEach-Object { $_.ToString('X2') })) + "' AS TEXT)"
}

# Runs SQL in one sqlite3 process; stops at the first error, so an open transaction is rolled back and nothing
# changes. The SQL is ASCII only (texts are hex), so no code page can change it on the way.
function Invoke-Sql([string]$sql) {
    $psi = New-Object Diagnostics.ProcessStartInfo $script:sqlite, "-batch -bail `"$script:db`""
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $psi.StandardErrorEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    # Read both outputs while writing, so a long output can never block a long input.
    $outTask = $p.StandardOutput.ReadToEndAsync(); $errTask = $p.StandardError.ReadToEndAsync()
    $text = ".timeout 10000`nPRAGMA foreign_keys = ON;`n" + $sql + "`n"
    $bytes = [Text.Encoding]::ASCII.GetBytes($text)
    $written = $true
    try { $p.StandardInput.BaseStream.Write($bytes, 0, $bytes.Length); $p.StandardInput.Close() } catch { $written = $false }
    $p.WaitForExit()
    $code = $p.ExitCode
    # A half-written input ends without COMMIT, so SQLite rolls it back; it never counts as done.
    if (-not $written -and $code -eq 0) { $code = 1 }
    return @{ out = $outTask.Result; err = $errTask.Result.Trim(); code = $code }
}

# Runs SQL that must work; a refusal of the database becomes one Dutch line and exit 1, nothing changed.
function Invoke-Change([string]$sql) {
    $r = Invoke-Sql $sql
    if ($r.code -eq 0) { return $r.out }
    $known = [ordered]@{
        'projecten\.code' = "de Projectcode '$Code' bestaat al"
        'projecten\.klant_id, projecten\.naam' = "deze Klant heeft al een Project '$Naam'"
        'documenten\.vingerafdruk' = 'er is al een Document met deze vingerafdruk'
        'vorderingen\.project_id, vorderingen\.nummer' = 'dit Project heeft al een Vordering met dit nummer'
        'vordering_met_fase' = 'deze lezing heeft geen Vordering, maar de Vordering van dit Document heeft al een Fase; die blijft. Lees het Document opnieuw met zijn Vordering'
        'vordering_met_factuur' = 'deze lezing heeft geen Vordering, maar er hangt een Factuur aan de Vordering van dit Document; die blijft. Lees het Document opnieuw met zijn Vordering'
        'FOREIGN KEY' = 'een gekoppelde rij bestaat niet'
    }
    foreach ($k in $known.Keys) { if ($r.err -match $k) { Stop-Assistent "Niet gedaan: $($known[$k]). Er is niets veranderd." } }
    Stop-Assistent "Niet gedaan: de database weigerde: $($r.err). Er is niets veranderd."
}

# A whole number from a text option, or a refusal.
function ConvertTo-Whole([string]$value, [string]$what) {
    if ($value -notmatch '^-?[0-9]{1,15}\z') { Stop-Assistent "Niet gedaan: $what '$value' is geen geheel getal." }
    return [long]$value
}

# The coordination fee from -Aandeel and -Telt as two SQL values: share, what counts; both or a refusal (EXP-15).
function Get-Fee {
    if (-not $Aandeel -or -not $Telt -or -not $Telt.Trim()) { Stop-Assistent "Niet gedaan: geef de coordinatiefee met -Aandeel en -Telt samen. $usage" }
    $share = ConvertTo-Whole $Aandeel 'Aandeel (in honderdsten van een procent, 350 = 3,5%)'
    if ($share -lt 0 -or $share -gt 10000) { Stop-Assistent "Niet gedaan: Aandeel $share ligt niet tussen 0 en 10000 (0% en 100%)." }
    return @([string]$share, (ConvertTo-SqlText $Telt))
}

function Test-Date([string]$value) {
    if ($value -and $value -notmatch '^[0-9]{4}-[0-9]{2}-[0-9]{2}\z') { Stop-Assistent "Niet gedaan: datum '$value' is niet jjjj-mm-dd." }
}

# The id of a Project by its Projectcode, or a refusal.
function Get-ProjectId([string]$projectCode) {
    $id = (Invoke-Change ("SELECT id FROM projecten WHERE code = " + (ConvertTo-SqlText $projectCode) + ";")).Trim()
    if (-not $id) { Stop-Assistent "Niet gedaan: er is geen Project met Projectcode '$projectCode'." }
    return [long]$id
}

# The fields of one object of a lezing file as SQL values. Kinds: text, int, bool, date; a "!" makes it required.
# An unknown field is refused, so a misspelt amount is never stored as empty. Amounts must be JSON whole numbers.
function Get-Fields($object, [string]$where, [Collections.IDictionary]$spec) {
    if ($object -isnot [Management.Automation.PSCustomObject]) { Stop-Assistent "Niet gedaan: $where is geen object." }
    $values = @{}
    foreach ($p in $object.PSObject.Properties) {
        if (-not $spec.Contains($p.Name)) { Stop-Assistent "Niet gedaan: $where heeft een onbekend veld '$($p.Name)'." }
    }
    foreach ($name in $spec.Keys) {
        $kind = $spec[$name].TrimEnd('!')
        $property = $object.PSObject.Properties[$name]
        $v = $null
        if ($property) { $v = $property.Value }
        if ($null -eq $v) {
            if ($spec[$name].EndsWith('!')) { Stop-Assistent "Niet gedaan: $where mist het veld '$name'." }
            $values[$name] = 'NULL'
            continue
        }
        switch ($kind) {
            'text' {
                if ($v -isnot [string] -or ($spec[$name].EndsWith('!') -and -not $v.Trim())) { Stop-Assistent "Niet gedaan: $where '$name' is geen tekst." }
                $values[$name] = ConvertTo-SqlText $v
            }
            'date' {
                if ($v -isnot [string] -or $v -notmatch '^[0-9]{4}-[0-9]{2}-[0-9]{2}\z') { Stop-Assistent "Niet gedaan: $where '$name' is niet jjjj-mm-dd." }
                $values[$name] = ConvertTo-SqlText $v
            }
            'int' {
                if (-not ($v -is [int] -or $v -is [long])) { Stop-Assistent "Niet gedaan: $where '$name' = '$v' is geen geheel getal (bedragen in hele cent)." }
                $values[$name] = [string]$v
            }
            'bool' {
                if ($v -isnot [bool]) { Stop-Assistent "Niet gedaan: $where '$name' is geen true of false." }
                $values[$name] = if ($v) { '1' } else { '0' }
            }
            'list' { if ($v -isnot [array]) { Stop-Assistent "Niet gedaan: $where '$name' is geen lijst." } }
            'object' { if ($v -isnot [Management.Automation.PSCustomObject]) { Stop-Assistent "Niet gedaan: $where '$name' is geen object." } }
        }
    }
    return $values
}

# A list field that Get-Fields checked already; missing gives an empty list.
function Get-List($object, [string]$name) {
    $property = $object.PSObject.Properties[$name]
    if (-not $property -or $null -eq $property.Value) { return @() }
    return @($property.Value)
}

function Get-Rounded([decimal]$value) { return [long][Math]::Round($value, 0, [MidpointRounding]::AwayFromZero) }

# The sums a printed total can stand for, over a set of lines (LZR-03, XLS-05): the amount excl. VAT, the VAT
# (rounded per line, or per rate), and the amount incl. VAT; each with and without the Korting taken off. A minwerk
# line lowers the sum. The script checks; it never decides which kind a total is, so any of these may match.
function Get-Sums($lines) {
    $sums = @()
    foreach ($netto in @($false, $true)) {
        $excl = [long]0; $perLine = [long]0; $perRate = @{}
        foreach ($l in $lines) {
            $amount = [long]$l.bedrag
            if ($netto -and $l.korting_bp) { $amount -= Get-Rounded ($amount * [decimal]$l.korting_bp / 10000) }
            $excl += $amount
            $rate = [long]$l.btw_bp
            $perLine += Get-Rounded ($amount * [decimal]$rate / 10000)
            if (-not $perRate.ContainsKey($rate)) { $perRate[$rate] = [long]0 }
            $perRate[$rate] += $amount
        }
        $vatRate = [long]0
        foreach ($rate in $perRate.Keys) { $vatRate += Get-Rounded ($perRate[$rate] * [decimal]$rate / 10000) }
        $sums += @($excl, $perLine, $vatRate, ($excl + $perLine), ($excl + $vatRate))
    }
    return $sums
}

# The printed totals that no sum of the counted lines explains (LZR-03, XLS-05). A total on page p may cover the
# lines of page p, of pages 1 to p, or of the whole Document. Lines: pagina, bedrag, btw_bp, korting_bp.
# Each gap: pagina, label, printed, the nearest sum, and the difference (printed minus that sum).
function Get-Gaps($lines, $totals) {
    $gaps = @()
    if (@($lines).Count -eq 0) { return $gaps }
    foreach ($t in $totals) {
        $sets = @(, @($lines))
        if ($null -ne $t.pagina) {
            $sets += , @($lines | Where-Object { $_.pagina -eq $t.pagina })
            $sets += , @($lines | Where-Object { $null -ne $_.pagina -and $_.pagina -le $t.pagina })
        }
        $match = $false
        foreach ($set in $sets) { if ((Get-Sums $set) -contains [long]$t.gedrukt) { $match = $true } }
        if (-not $match) {
            # The gap is shown against the plain sum of the lines of its page (or of the Document without a page).
            $plain = (Get-Sums $sets[-1])[0]
            if ($null -ne $t.pagina) { $plain = (Get-Sums $sets[1])[0] }
            $gaps += [pscustomobject]@{ pagina = $t.pagina; label = $t.label; gedrukt = [long]$t.gedrukt; regels = $plain; verschil = [long]$t.gedrukt - $plain }
        }
    }
    return $gaps
}

# One counted line for Get-Gaps; an empty amount counts as 0.
function New-Line($pagina, $bedrag, $btw, $korting, [bool]$minwerk) {
    $amount = if ($null -eq $bedrag) { [long]0 } else { [long]$bedrag }
    if ($minwerk) { $amount = -[Math]::Abs($amount) }
    return [pscustomobject]@{ pagina = $pagina; bedrag = $amount; btw_bp = $btw; korting_bp = $korting }
}

# One Dutch line per gap.
function Format-Gap($g) {
    $page = if ($null -ne $g.pagina) { "pagina $($g.pagina)" } else { 'zonder pagina' }
    return "$page, '$($g.label)': gedrukt $($g.gedrukt), regels $($g.regels), verschil $($g.verschil)"
}

# Stores one Document's read data in one transaction: its earlier lines and printed totals go, the new ones are
# stored, or nothing changes (DB-07, DB-08). Decisions are other tables and are never touched here.
function Save-Lezing([string]$path) {
    if (-not $path -or -not (Test-FullPath $path) -or -not [IO.File]::Exists($path)) { Stop-Assistent "Niet gedaan: geef met -Bestand het volledige pad van een bestaand lezingbestand. $usage" }
    try { $l = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { Stop-Assistent "Niet gedaan: '$path' is geen geldige JSON." }
    [void](Get-Fields $l 'de lezing' ([ordered]@{ vingerafdruk = 'text!'; posten = 'list'; totalen = 'list'; vordering = 'object' }))
    $fp = [string]$l.vingerafdruk
    if ($fp -notmatch '^[0-9A-Fa-f]{64}\z') { Stop-Assistent "Niet gedaan: de vingerafdruk van de lezing is geen SHA-256." }
    $d = (Invoke-Change ("SELECT id FROM documenten WHERE vingerafdruk = " + (ConvertTo-SqlText $fp.ToLowerInvariant()) + ";")).Trim()
    if (-not $d) { Stop-Assistent "Niet gedaan: er is geen Document met vingerafdruk $fp. De Archivaris registreert het eerst." }
    $sql = New-Object Text.StringBuilder
    $lines = @(); $totals = @()
    [void]$sql.AppendLine('BEGIN IMMEDIATE;')
    [void]$sql.AppendLine("DELETE FROM posten WHERE document_id = $d;")
    [void]$sql.AppendLine("DELETE FROM totalen WHERE document_id = $d;")
    [void]$sql.AppendLine("DELETE FROM vorderingsregels WHERE vordering_id IN (SELECT id FROM vorderingen WHERE document_id = $d);")
    $i = 0
    foreach ($post in (Get-List $l 'posten')) {
        $i++
        $f = Get-Fields $post "post $i" ([ordered]@{ pagina = 'int'; nummer = 'text'; tekst = 'text!'; prijs_cent = 'int'; btw_bp = 'int'
                korting_bp = 'int'; voorwaarden = 'text'; soort = 'text'; meegeteld = 'bool'; waarom_niet = 'text' })
        if ($f.soort -eq 'NULL') { $f.soort = "'offerte'" }
        if ($f.meegeteld -eq 'NULL') { $f.meegeteld = '1' }
        if ($f.meegeteld -eq '1') { $lines += New-Line $post.pagina $post.prijs_cent $post.btw_bp $post.korting_bp ($post.soort -eq 'minwerk') }
        [void]$sql.AppendLine("INSERT INTO posten (document_id, pagina, nummer, tekst, prijs_cent, btw_bp, korting_bp, voorwaarden, soort, meegeteld, waarom_niet) VALUES ($d, $($f.pagina), $($f.nummer), $($f.tekst), $($f.prijs_cent), $($f.btw_bp), $($f.korting_bp), $($f.voorwaarden), $($f.soort), $($f.meegeteld), $($f.waarom_niet));")
    }
    $i = 0
    foreach ($totaal in (Get-List $l 'totalen')) {
        $i++
        $f = Get-Fields $totaal "totaal $i" ([ordered]@{ pagina = 'int'; label = 'text!'; gedrukt_cent = 'int!' })
        [void]$sql.AppendLine("INSERT INTO totalen (document_id, pagina, label, gedrukt_cent) VALUES ($d, $($f.pagina), $($f.label), $($f.gedrukt_cent));")
        $totals += [pscustomobject]@{ pagina = $totaal.pagina; label = $totaal.label; gedrukt = $totaal.gedrukt_cent }
    }
    if ($null -ne $l.vordering) {
        $v = Get-Fields $l.vordering 'de vordering' ([ordered]@{ project = 'text!'; nummer = 'int!'; datum = 'date'; regels = 'list' })
        $p = Get-ProjectId ([string]$l.vordering.project)
        [void]$sql.AppendLine("UPDATE vorderingen SET project_id = $p, nummer = $($v.nummer), datum = $($v.datum) WHERE document_id = $d;")
        [void]$sql.AppendLine("INSERT INTO vorderingen (project_id, document_id, nummer, datum) SELECT $p, $d, $($v.nummer), $($v.datum) WHERE NOT EXISTS (SELECT 1 FROM vorderingen WHERE document_id = $d);")
        $i = 0
        foreach ($regel in (Get-List $l.vordering 'regels')) {
            $i++
            $f = Get-Fields $regel "vorderingsregel $i" ([ordered]@{ pagina = 'int'; tekst = 'text!'; aandeel_bp = 'int'; bedrag_cent = 'int'; btw_bp = 'int' })
            [void]$sql.AppendLine("INSERT INTO vorderingsregels (vordering_id, pagina, tekst, aandeel_bp, bedrag_cent, btw_bp) VALUES ((SELECT id FROM vorderingen WHERE document_id = $d), $($f.pagina), $($f.tekst), $($f.aandeel_bp), $($f.bedrag_cent), $($f.btw_bp));")
            $lines += New-Line $regel.pagina $regel.bedrag_cent $regel.btw_bp $null $false
        }
    } else {
        [void]$sql.AppendLine("DELETE FROM vorderingen WHERE document_id = $d;")
    }
    # LZR-03: a gap is refused once; the second try (-TeltNietOp) stores the read data with that mark.
    $gaps = @(Get-Gaps $lines $totals)
    $state = 'gelezen'
    if ($gaps.Count -gt 0) {
        if (-not $TeltNietOp) {
            Stop-Assistent ("Niet opgeslagen: telt niet op. " + (($gaps | ForEach-Object { Format-Gap $_ }) -join '; ') +
                ". Lees die pagina's opnieuw en geef de lezing nog een keer, met -TeltNietOp.")
        }
        $state = 'telt niet op'
    }
    [void]$sql.AppendLine("UPDATE documenten SET leesstaat = '$state' WHERE id = $d;")
    [void]$sql.AppendLine('COMMIT;')
    [void](Invoke-Change $sql.ToString())
    if ($state -eq 'gelezen') { [Console]::Out.WriteLine("Opgeslagen: de lezing van Document $d (vingerafdruk $($fp.Substring(0, 12))...); telt op.") }
    else { [Console]::Out.WriteLine("Opgeslagen met het merk telt niet op: de lezing van Document $d (vingerafdruk $($fp.Substring(0, 12))...). " + (($gaps | ForEach-Object { Format-Gap $_ }) -join '; ') + '.') }
}

$schema = @'
CREATE TABLE IF NOT EXISTS instellingen (
  sleutel TEXT PRIMARY KEY,
  waarde TEXT NOT NULL
) STRICT;
CREATE TABLE IF NOT EXISTS klanten (
  id INTEGER PRIMARY KEY,
  naam TEXT NOT NULL
) STRICT;
CREATE INDEX IF NOT EXISTS klanten_naam ON klanten (naam);
CREATE TABLE IF NOT EXISTS categorieen (
  id INTEGER PRIMARY KEY,
  naam TEXT NOT NULL UNIQUE
) STRICT;
CREATE TABLE IF NOT EXISTS firmas (
  id INTEGER PRIMARY KEY,
  naam TEXT NOT NULL UNIQUE
) STRICT;
CREATE TABLE IF NOT EXISTS projecten (
  id INTEGER PRIMARY KEY,
  klant_id INTEGER NOT NULL REFERENCES klanten (id),
  naam TEXT NOT NULL,
  code TEXT NOT NULL UNIQUE,
  adres TEXT,
  laatste_zoektocht TEXT,
  coordinatiefee_bp INTEGER CHECK (coordinatiefee_bp BETWEEN 0 AND 10000),
  coordinatiefee_telt TEXT,
  UNIQUE (klant_id, naam)
) STRICT;
CREATE TABLE IF NOT EXISTS namen (
  id INTEGER PRIMARY KEY,
  soort TEXT NOT NULL CHECK (soort IN ('klant', 'project', 'firma', 'categorie')),
  zoeksleutel TEXT NOT NULL,
  ding_id INTEGER NOT NULL,
  UNIQUE (soort, zoeksleutel, ding_id)
) STRICT;
CREATE TABLE IF NOT EXISTS rollen (
  id INTEGER PRIMARY KEY,
  project_id INTEGER NOT NULL REFERENCES projecten (id),
  firma_id INTEGER NOT NULL REFERENCES firmas (id),
  rol TEXT NOT NULL CHECK (rol IN ('Eigen bedrijf', 'Onderaannemer', 'Derde')),
  UNIQUE (project_id, firma_id)
) STRICT;
CREATE TABLE IF NOT EXISTS documenten (
  id INTEGER PRIMARY KEY,
  project_id INTEGER NOT NULL REFERENCES projecten (id),
  categorie_id INTEGER REFERENCES categorieen (id),
  firma_id INTEGER REFERENCES firmas (id),
  vingerafdruk TEXT NOT NULL UNIQUE,
  origineel_pad TEXT,
  kopie_pad TEXT,
  datum TEXT,
  staat TEXT NOT NULL DEFAULT 'actief' CHECK (staat IN ('actief', 'vervangen')),
  vervangen_door_id INTEGER REFERENCES documenten (id),
  vervangen_op TEXT,
  uit_foto INTEGER NOT NULL DEFAULT 0 CHECK (uit_foto IN (0, 1)),
  leesstaat TEXT NOT NULL DEFAULT 'niet gelezen' CHECK (leesstaat IN ('niet gelezen', 'gelezen', 'telt niet op'))
) STRICT;
CREATE INDEX IF NOT EXISTS documenten_origineel ON documenten (origineel_pad);
CREATE INDEX IF NOT EXISTS documenten_project ON documenten (project_id);
CREATE TABLE IF NOT EXISTS posten (
  id INTEGER PRIMARY KEY,
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  post_id INTEGER REFERENCES posten (id) ON DELETE SET NULL,
  nummer TEXT,
  tekst TEXT NOT NULL,
  prijs_cent INTEGER,
  btw_bp INTEGER,
  korting_bp INTEGER,
  voorwaarden TEXT,
  soort TEXT NOT NULL DEFAULT 'offerte' CHECK (soort IN ('offerte', 'meerwerk', 'minwerk')),
  meegeteld INTEGER NOT NULL DEFAULT 1 CHECK (meegeteld IN (0, 1)),
  waarom_niet TEXT,
  pagina INTEGER
) STRICT;
CREATE INDEX IF NOT EXISTS posten_document ON posten (document_id);
CREATE TABLE IF NOT EXISTS vorderingen (
  id INTEGER PRIMARY KEY,
  project_id INTEGER NOT NULL REFERENCES projecten (id),
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  nummer INTEGER NOT NULL,
  datum TEXT,
  fase TEXT CHECK (fase IN ('verstuurd', 'goedgekeurd', 'gefactureerd')),
  fase_sinds TEXT,
  UNIQUE (project_id, nummer)
) STRICT;
-- A Fase and a Factuur are decisions and facts outside the read data: a re-read never removes their Vordering.
CREATE TRIGGER IF NOT EXISTS vordering_met_fase BEFORE DELETE ON vorderingen
  WHEN OLD.fase IS NOT NULL BEGIN SELECT RAISE(ABORT, 'vordering_met_fase'); END;
CREATE TRIGGER IF NOT EXISTS vordering_met_factuur BEFORE DELETE ON vorderingen
  WHEN EXISTS (SELECT 1 FROM facturen WHERE vordering_id = OLD.id) BEGIN SELECT RAISE(ABORT, 'vordering_met_factuur'); END;
CREATE TABLE IF NOT EXISTS vorderingsregels (
  id INTEGER PRIMARY KEY,
  vordering_id INTEGER NOT NULL REFERENCES vorderingen (id) ON DELETE CASCADE,
  post_id INTEGER REFERENCES posten (id) ON DELETE SET NULL,
  tekst TEXT NOT NULL,
  aandeel_bp INTEGER,
  bedrag_cent INTEGER,
  btw_bp INTEGER,
  pagina INTEGER,
  gekoppeld_door TEXT CHECK (gekoppeld_door IN ('Claude', 'gebruiker'))
) STRICT;
CREATE INDEX IF NOT EXISTS vorderingsregels_vordering ON vorderingsregels (vordering_id);
CREATE INDEX IF NOT EXISTS vorderingsregels_post ON vorderingsregels (post_id);
CREATE TABLE IF NOT EXISTS totalen (
  id INTEGER PRIMARY KEY,
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  pagina INTEGER,
  label TEXT NOT NULL,
  gedrukt_cent INTEGER NOT NULL
) STRICT;
CREATE INDEX IF NOT EXISTS totalen_document ON totalen (document_id);
CREATE TABLE IF NOT EXISTS facturen (
  id INTEGER PRIMARY KEY,
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  vordering_id INTEGER REFERENCES vorderingen (id),
  nummer TEXT,
  excl_btw_cent INTEGER,
  btw_cent INTEGER,
  telt_mee INTEGER NOT NULL DEFAULT 1 CHECK (telt_mee IN (0, 1))
) STRICT;
CREATE INDEX IF NOT EXISTS facturen_document ON facturen (document_id);
CREATE INDEX IF NOT EXISTS facturen_vordering ON facturen (vordering_id);
CREATE TABLE IF NOT EXISTS fouten (
  id INTEGER PRIMARY KEY,
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  pagina INTEGER,
  wat_er_staat TEXT,
  juiste_waarde TEXT,
  bedrag_cent INTEGER,
  waarom TEXT,
  afhandeling TEXT
) STRICT;
CREATE INDEX IF NOT EXISTS fouten_document ON fouten (document_id);
CREATE TABLE IF NOT EXISTS correcties (
  id INTEGER PRIMARY KEY,
  tabel TEXT NOT NULL,
  rij_id INTEGER NOT NULL,
  veld TEXT NOT NULL,
  documentwaarde TEXT,
  eigen_waarde TEXT NOT NULL,
  datum TEXT NOT NULL,
  reden TEXT,
  fout_id INTEGER REFERENCES fouten (id),
  gesloten_door_id INTEGER REFERENCES documenten (id)
) STRICT;
CREATE INDEX IF NOT EXISTS correcties_rij ON correcties (tabel, rij_id);
CREATE INDEX IF NOT EXISTS correcties_open ON correcties (tabel, rij_id) WHERE gesloten_door_id IS NULL;
'@

# ---- the work folder and the database
if (-not $Werkmap -or -not (Test-FullPath $Werkmap) -or -not [IO.Directory]::Exists($Werkmap) -or (Test-Link $Werkmap)) {
    Stop-Assistent "Niet gedaan: de werkmap '$Werkmap' is geen bestaande, gewone map. $usage"
}
$script:db = Join-Path $Werkmap 'assistent.db'
if ([IO.File]::Exists($script:db) -and (Test-Link $script:db)) { Stop-Assistent "Niet gedaan: '$script:db' is een koppeling, geen gewoon bestand." }
$script:sqlite = Get-Sqlite
if ($Verb -ne 'aanmaken' -and -not [IO.File]::Exists($script:db)) {
    Stop-Assistent "Niet gedaan: er is nog geen database in '$Werkmap'. Maak ze eerst met: assistent.ps1 aanmaken -Werkmap '$Werkmap'."
}

switch ($Verb) {
    'klant' {
        if (-not $Naam) { Stop-Assistent "Niet gedaan: geef de naam van de Klant met -Naam. $usage" }
        $id = (Invoke-Change ("INSERT INTO klanten (naam) VALUES (" + (ConvertTo-SqlText $Naam) + "); SELECT last_insert_rowid();")).Trim()
        [Console]::Out.WriteLine("Klant $id gemaakt: '$Naam'.")
    }
    'project' {
        if (-not $Naam -or -not $Code) { Stop-Assistent "Niet gedaan: geef -Naam en -Code van het Project. $usage" }
        $klantId = ConvertTo-Whole $Klant 'Klant'
        $fee = 'NULL, NULL'
        if ($Aandeel -or $Telt) { $fee = (Get-Fee) -join ', ' }
        $id = (Invoke-Change ("INSERT INTO projecten (klant_id, naam, code, adres, coordinatiefee_bp, coordinatiefee_telt) VALUES ($klantId, " +
            (ConvertTo-SqlText $Naam) + ', ' + (ConvertTo-SqlText $Code) + ', ' + (ConvertTo-SqlText $(if ($Adres) { $Adres })) +
            ", $fee); SELECT last_insert_rowid();")).Trim()
        [Console]::Out.WriteLine("Project $id gemaakt: '$Naam', Projectcode '$Code'.")
    }
    'coordinatiefee' {
        # EXP-15: the fee differs per Project; its share and what counts live on the Project's row.
        $fee = Get-Fee
        $projectId = Get-ProjectId $Code
        [void](Invoke-Change "UPDATE projecten SET coordinatiefee_bp = $($fee[0]), coordinatiefee_telt = $($fee[1]) WHERE id = $projectId;")
        [Console]::Out.WriteLine("Coordinatiefee van Project '$Code' opgeslagen: $($fee[0]) honderdsten van een procent; telt mee: $Telt.")
    }
    'projectgegevens' {
        $projectId = Get-ProjectId $Code
        $json = (Invoke-Change @"
SELECT json_object('code', p.code, 'naam', p.naam, 'klant', k.naam, 'klant_id', k.id, 'adres', p.adres,
  'laatste_zoektocht', p.laatste_zoektocht, 'coordinatiefee_bp', p.coordinatiefee_bp, 'coordinatiefee_telt', p.coordinatiefee_telt)
FROM projecten p JOIN klanten k ON k.id = p.klant_id WHERE p.id = $projectId;
"@).Trim()
        [Console]::Out.WriteLine($json)
    }
    'fase' {
        # EXP-11: in v1 no Vordering is ever set to betaald; the database refuses it too.
        $allowed = @('verstuurd', 'goedgekeurd', 'gefactureerd')
        if ($allowed -cnotcontains $Fase) { Stop-Assistent "Niet gedaan: Fase '$Fase' kan niet; kies verstuurd, goedgekeurd of gefactureerd." }
        $projectId = Get-ProjectId $Project
        $number = ConvertTo-Whole $Nummer 'Vordering'
        $today = (Get-Date).ToString('yyyy-MM-dd')
        $changed = (Invoke-Change ("UPDATE vorderingen SET fase = " + (ConvertTo-SqlText $Fase) + ", fase_sinds = '$today' WHERE project_id = $projectId AND nummer = $number; SELECT changes();")).Trim()
        if ($changed -ne '1') { Stop-Assistent "Niet gedaan: Project '$Project' heeft geen Vordering $number." }
        [Console]::Out.WriteLine("Vordering $number van Project '$Project': Fase $Fase sinds $today.")
    }
    'document' {
        if ($Vingerafdruk -notmatch '^[0-9A-Fa-f]{64}\z') { Stop-Assistent "Niet gedaan: de vingerafdruk is geen SHA-256 (64 tekens 0-9 en a-f). $usage" }
        Test-Date $Datum
        $projectId = Get-ProjectId $Project
        $values = @($projectId, (ConvertTo-SqlText $Vingerafdruk.ToLowerInvariant()),
            (ConvertTo-SqlText $(if ($Origineel) { $Origineel })), (ConvertTo-SqlText $(if ($Kopie) { $Kopie })),
            (ConvertTo-SqlText $(if ($Datum) { $Datum }))) -join ', '
        $id = (Invoke-Change ("INSERT INTO documenten (project_id, vingerafdruk, origineel_pad, kopie_pad, datum) VALUES ($values); SELECT last_insert_rowid();")).Trim()
        [Console]::Out.WriteLine("Document $id geregistreerd bij Project '$Project'.")
    }
    'opslaan' { Save-Lezing $Bestand }
    'controle' {
        # DB-03: a Vordering's Project equals its Document's Project.
        $found = @((Invoke-Change @"
SELECT 'Vordering ' || v.nummer || ' van Project ' || pv.code || ': haar Document (' ||
  coalesce(d.kopie_pad, substr(d.vingerafdruk, 1, 12)) || ') hoort bij Project ' || pd.code || '.'
FROM vorderingen v
JOIN documenten d ON d.id = v.document_id
JOIN projecten pv ON pv.id = v.project_id
JOIN projecten pd ON pd.id = d.project_id
WHERE v.project_id <> d.project_id
ORDER BY pv.code, v.nummer;
"@) -split "`r?`n" | Where-Object { $_ })
        if ($found.Count -eq 0) { [Console]::Out.WriteLine('Geen problemen gevonden.') }
        else {
            [Console]::Out.WriteLine("$($found.Count) probleem/problemen:")
            foreach ($line in $found) { [Console]::Out.WriteLine($line) }
        }
    }
    'lezing' {
        if ($Vingerafdruk -notmatch '^[0-9A-Fa-f]{64}\z') { Stop-Assistent "Niet gedaan: de vingerafdruk is geen SHA-256. $usage" }
        $fp = ConvertTo-SqlText $Vingerafdruk.ToLowerInvariant()
        $json = (Invoke-Change @"
SELECT json_object(
  'vingerafdruk', d.vingerafdruk, 'leesstaat', d.leesstaat,
  'posten', json((SELECT json_group_array(json_object('pagina', pagina, 'nummer', nummer, 'tekst', tekst,
      'prijs_cent', prijs_cent, 'btw_bp', btw_bp, 'korting_bp', korting_bp, 'voorwaarden', voorwaarden, 'soort', soort,
      'meegeteld', json(CASE meegeteld WHEN 1 THEN 'true' ELSE 'false' END), 'waarom_niet', waarom_niet) ORDER BY id)
    FROM posten WHERE document_id = d.id)),
  'totalen', json((SELECT json_group_array(json_object('pagina', pagina, 'label', label, 'gedrukt_cent', gedrukt_cent) ORDER BY id)
    FROM totalen WHERE document_id = d.id)),
  'vordering', json((SELECT json_object('project', p.code, 'nummer', v.nummer, 'datum', v.datum, 'fase', v.fase,
      'regels', json((SELECT json_group_array(json_object('pagina', r.pagina, 'tekst', r.tekst, 'aandeel_bp', r.aandeel_bp,
        'bedrag_cent', r.bedrag_cent, 'btw_bp', r.btw_bp) ORDER BY r.id) FROM vorderingsregels r WHERE r.vordering_id = v.id)))
    FROM vorderingen v JOIN projecten p ON p.id = v.project_id WHERE v.document_id = d.id)))
FROM documenten d WHERE d.vingerafdruk = $fp;
"@).Trim()
        if (-not $json) { Stop-Assistent "Niet gedaan: er is geen Document met vingerafdruk $Vingerafdruk." }
        [Console]::Out.WriteLine($json)
    }
    'aanmaken' {
        $r = Invoke-Sql ("BEGIN IMMEDIATE;`n" + $schema + "`nCOMMIT;")
        if ($r.code -ne 0) { Stop-Assistent "Niet gedaan: de database weigerde: $($r.err)" }
        $attributes = [IO.File]::GetAttributes($script:db)
        [IO.File]::SetAttributes($script:db, $attributes -bor [IO.FileAttributes]::Hidden)
        [Console]::Out.WriteLine("Database klaar: '$script:db'.")
    }
    default { Stop-Assistent "Niet gedaan: '$Verb' is geen opdracht. $usage" }
}
exit 0
