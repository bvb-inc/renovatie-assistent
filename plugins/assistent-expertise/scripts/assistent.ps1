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
    [switch]$TeltNietOp,
    [string]$Tabel,
    [string]$Rij,
    [string]$Veld,
    [string]$Waarde,
    [string]$Reden,
    [string]$Fout,
    [string]$Post,
    [string]$Door,
    [string]$Vraag,
    [string]$Antwoord,
    [string]$Keuze,
    [string]$Pagina,
    [string]$WatErStaat,
    [string]$Juist,
    [string]$Bedrag,
    [string]$Waarom,
    [string]$Afhandeling,
    [string]$Nieuw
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
    "opslaan -Bestand <lezing.json> [-TeltNietOp]; lezing -Vingerafdruk; waarden -Project; " +
    "fase -Project <code> -Nummer <vordering> -Fase verstuurd|goedgekeurd|gefactureerd; " +
    "correctie -Tabel posten|vorderingsregels -Rij -Veld -Waarde -Reden [-Fout]; koppel -Tabel -Rij -Post -Door Claude|gebruiker; " +
    "vervangen -Vingerafdruk <oud> -Nieuw <nieuw>; fout -Vingerafdruk [-Pagina] -WatErStaat [-Juist] [-Bedrag] -Waarom; " +
    "afhandeling -Fout -Afhandeling; fouten -Project; vragen [-Project]; beantwoord -Vraag -Antwoord [-Rij | -Keuze eigen|document]; " +
    "gelijkend -Project; verschillend -Tabel -Rij -Post -Door; controle [-Project]."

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
        'correcties\.tabel, correcties\.rij_id, correcties\.veld' = 'die regel heeft al een Correctie op dit veld'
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
# line lowers the sum. Per Korting choice 5 sums: 0 excl., 1-2 VAT, 3-4 incl.; the second 5 have the Korting off.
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
# A label that says incl., excl. or btw is compared only with that kind of sum; another label with any kind.
# Without counted lines every sum is 0, so a printed total other than 0 is a gap.
# Each gap: pagina, label, printed, the sum of its page, and the difference (printed minus that sum).
function Get-Gaps($lines, $totals) {
    $gaps = @()
    foreach ($t in $totals) {
        $label = [string]$t.label
        $kinds = @(0, 1, 2, 3, 4)
        if ($label -match '(?i)\bincl|\btvac\b|\bttc\b') { $kinds = @(3, 4) }
        elseif ($label -match '(?i)\bexcl|\bzonder btw\b|\bhtva\b|\bhtv\b') { $kinds = @(0) }
        elseif ($label -match '(?i)\bbtw\b|\btva\b|\bvat\b') { $kinds = @(1, 2) }
        $sets = @(, @($lines))
        if ($null -ne $t.pagina) {
            $sets += , @($lines | Where-Object { $_.pagina -eq $t.pagina })
            $sets += , @($lines | Where-Object { $null -ne $_.pagina -and $_.pagina -le $t.pagina })
        }
        $match = $false
        foreach ($set in $sets) {
            $sums = @(Get-Sums $set)
            foreach ($i in $kinds) { if ($sums[$i] -eq [long]$t.gedrukt -or $sums[$i + 5] -eq [long]$t.gedrukt) { $match = $true } }
        }
        if (-not $match) {
            # The gap is shown against the sum of the label's kind (excl. when any) over its page (or the Document).
            $plain = (Get-Sums $sets[-1])[$kinds[0]]
            if ($null -ne $t.pagina) { $plain = (Get-Sums $sets[1])[$kinds[0]] }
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

# The fields the user can correct (DB-04): the amounts, shares and rates that enter a calculation.
$correctable = @{
    posten = @('prijs_cent', 'btw_bp', 'korting_bp')
    vorderingsregels = @('aandeel_bp', 'bedrag_cent', 'btw_bp')
}

# A field's value with the user's Correctie applied: his value wins (DB-04). $alias is the row's table alias.
function Get-Effective([string]$table, [string]$alias, [string]$field) {
    return "coalesce((SELECT CAST(c.eigen_waarde AS INTEGER) FROM correcties c WHERE c.tabel = '$table' AND c.rij_id = $alias.id " +
        "AND c.veld = '$field' AND c.staat <> 'ingetrokken'), $alias.$field)"
}

# The Project id of one row of posten or vorderingsregels (SQL subquery); empty when the row does not exist.
function Get-RowProjectSql([string]$table, [string]$row) {
    if ($table -eq 'posten') { return "(SELECT d.project_id FROM posten s JOIN documenten d ON d.id = s.document_id WHERE s.id = $row)" }
    return "(SELECT d.project_id FROM vorderingsregels s JOIN vorderingen v ON v.id = s.vordering_id JOIN documenten d ON d.id = v.document_id WHERE s.id = $row)"
}

# The Document id of one row of posten or vorderingsregels (SQL subquery).
function Get-RowDocumentSql([string]$table, [string]$row) {
    if ($table -eq 'posten') { return "(SELECT document_id FROM posten WHERE id = $row)" }
    return "(SELECT v.document_id FROM vorderingsregels s JOIN vorderingen v ON v.id = s.vordering_id WHERE s.id = $row)"
}

# The Correcties of one row as a JSON array (SQL).
function Get-CorrectiesJson([string]$table, [string]$alias) {
    return "json((SELECT json_group_array(json_object('id', c.id, 'veld', c.veld, 'documentwaarde', CAST(c.documentwaarde AS INTEGER), " +
        "'eigen_waarde', CAST(c.eigen_waarde AS INTEGER), 'datum', c.datum, 'reden', c.reden, 'staat', c.staat, 'bron', 'gebruiker', " +
        "'fout_id', c.fout_id, 'bevestigd_door', (SELECT vingerafdruk FROM documenten WHERE id = c.gesloten_door_id)) ORDER BY c.id) " +
        "FROM correcties c WHERE c.tabel = '$table' AND c.rij_id = $alias.id))"
}

# A line of posten or vorderingsregels as a JSON object (SQL), so a question can name it after the row is gone.
function Get-LineJson([string]$table, [string]$alias) {
    if ($table -eq 'posten') {
        return "json_object('tabel', 'posten', 'id', $alias.id, 'document', (SELECT vingerafdruk FROM documenten WHERE id = $alias.document_id), " +
            "'pagina', $alias.pagina, 'nummer', $alias.nummer, 'tekst', $alias.tekst, 'bedrag_cent', $alias.prijs_cent)"
    }
    return "json_object('tabel', 'vorderingsregels', 'id', $alias.id, 'document', (SELECT d.vingerafdruk FROM vorderingen v JOIN documenten d " +
        "ON d.id = v.document_id WHERE v.id = $alias.vordering_id), 'pagina', $alias.pagina, 'nummer', $alias.nummer, 'tekst', $alias.tekst, 'bedrag_cent', $alias.bedrag_cent)"
}

# DB-09, SQL inside the store transaction: pairs the earlier lines of a Document ($old: id, nummer, tekst, bedrag,
# volgorde and the $extra columns) with the new ones (temp.nieuw_<table>) by number + text + amount. First pass:
# lines that also agree on page and the other read fields ($extra), so equal lines never swap rows; second pass: the
# rest by number + text + amount alone, in their order. A paired line keeps its row, so every decision on it stays.
# temp.weg_<table> holds the rows that the new lezing no longer has.
function Get-PairSql([string]$table, [string]$old, [string[]]$extra) {
    $cols = ($extra -join ', ')
    $on = (@($extra | ForEach-Object { "o.$_ IS n.$_" }) -join ' AND ')
    return @"
CREATE TEMP TABLE paar_$table AS
  WITH o AS (SELECT id, nummer, tekst, bedrag, row_number() OVER (PARTITION BY nummer, tekst, bedrag, $cols ORDER BY volgorde, id) AS k, $cols FROM ($old)),
       n AS (SELECT volg, nummer, tekst, bedrag, row_number() OVER (PARTITION BY nummer, tekst, bedrag, $cols ORDER BY volg) AS k, $cols FROM temp.nieuw_$table)
  SELECT o.id AS id, n.volg AS volg FROM o JOIN n ON o.nummer IS n.nummer AND o.tekst = n.tekst AND o.bedrag IS n.bedrag AND $on AND o.k = n.k;
INSERT INTO temp.paar_$table (id, volg)
  WITH o AS (SELECT id, nummer, tekst, bedrag, row_number() OVER (PARTITION BY nummer, tekst, bedrag ORDER BY volgorde, id) AS k FROM ($old)
             WHERE id NOT IN (SELECT id FROM temp.paar_$table)),
       n AS (SELECT volg, nummer, tekst, bedrag, row_number() OVER (PARTITION BY nummer, tekst, bedrag ORDER BY volg) AS k FROM temp.nieuw_$table
             WHERE volg NOT IN (SELECT volg FROM temp.paar_$table))
  SELECT o.id, n.volg FROM o JOIN n ON o.nummer IS n.nummer AND o.tekst = n.tekst AND o.bedrag IS n.bedrag AND o.k = n.k;
CREATE TEMP TABLE weg_$table AS SELECT id FROM ($old) WHERE id NOT IN (SELECT id FROM temp.paar_$table);
"@
}

# DB-09, SQL inside the store transaction, after the paired rows took the new read values: a Correctie whose field
# the new lezing reads otherwise gets that value as its Document value, and one question (the user value still wins).
function Get-ReReadSql([string]$table, [long]$docId, [string]$today) {
    $sql = New-Object Text.StringBuilder
    foreach ($field in $correctable[$table]) {
        [void]$sql.AppendLine(@"
UPDATE vragen SET antwoord = 'vervallen: de regel is opnieuw gelezen', beantwoord_op = '$today'
  WHERE soort = 'andere waarde' AND antwoord IS NULL AND correctie_id IN (SELECT c.id FROM correcties c JOIN $table x ON x.id = c.rij_id
    WHERE c.tabel = '$table' AND c.veld = '$field' AND c.staat <> 'ingetrokken' AND c.rij_id IN (SELECT id FROM temp.paar_$table)
      AND CAST(x.$field AS TEXT) IS NOT c.documentwaarde);
INSERT INTO vragen (soort, document_id, correctie_id, gegevens, gesteld_op)
  SELECT 'andere waarde', $docId, c.id, json_object('grond', 'herlezing', 'tabel', '$table', 'veld', c.veld, 'eigen_waarde', CAST(c.eigen_waarde AS INTEGER),
    'datum', c.datum, 'reden', c.reden, 'documentwaarde', CAST(c.documentwaarde AS INTEGER), 'nieuwe_waarde', x.$field, 'nieuwe_rij', x.id), '$today'
  FROM correcties c JOIN $table x ON x.id = c.rij_id
  WHERE c.tabel = '$table' AND c.veld = '$field' AND c.staat <> 'ingetrokken' AND c.rij_id IN (SELECT id FROM temp.paar_$table)
    AND CAST(x.$field AS TEXT) IS NOT c.documentwaarde ORDER BY c.id;
UPDATE correcties SET documentwaarde = (SELECT CAST(x.$field AS TEXT) FROM $table x WHERE x.id = correcties.rij_id), staat = 'open', gesloten_door_id = NULL
  WHERE tabel = '$table' AND veld = '$field' AND staat <> 'ingetrokken' AND rij_id IN (SELECT id FROM temp.paar_$table)
    AND (SELECT CAST(x.$field AS TEXT) FROM $table x WHERE x.id = correcties.rij_id) IS NOT documentwaarde;
"@)
    }
    return $sql.ToString()
}

# DB-09, SQL inside the store transaction: every decision on a row that goes becomes one question, and keeps its own
# row: a Correctie waits without a row; a link to a Post is named in the question. Nothing is removed silently.
function Get-QuestionSql([string]$table, [string]$today, [long]$docId) {
    $line = Get-LineJson $table 'x'
    return @"
INSERT INTO vragen (soort, document_id, correctie_id, gegevens, gesteld_op)
  SELECT 'correctie', $docId, c.id, json_object('regel', json($line), 'veld', c.veld, 'documentwaarde', CAST(c.documentwaarde AS INTEGER),
    'eigen_waarde', CAST(c.eigen_waarde AS INTEGER), 'datum', c.datum, 'reden', c.reden), '$today'
  FROM correcties c JOIN $table x ON x.id = c.rij_id
  WHERE c.tabel = '$table' AND c.staat <> 'ingetrokken' AND c.rij_id IN (SELECT id FROM temp.weg_$table) ORDER BY c.id;
UPDATE correcties SET rij_id = NULL WHERE tabel = '$table' AND rij_id IN (SELECT id FROM temp.weg_$table);
INSERT INTO vragen (soort, document_id, gegevens, gesteld_op)
  SELECT 'koppeling', $docId, json_object('regel', json($line), 'post', json($(Get-LineJson 'posten' 'p')), 'gekoppeld_door', x.gekoppeld_door), '$today'
  FROM $table x JOIN posten p ON p.id = x.post_id WHERE x.id IN (SELECT id FROM temp.weg_$table) ORDER BY x.id;
"@
}

# DB-05, SQL inside a transaction: Document $newDoc replaces one or more Documenten. Each open Correctie on a line
# of a replaced Document is compared with the one line of $newDoc with the same number and text: the same value
# closes it as bevestigd by $newDoc; another value gives one question with both values. No such line: it stays open.
function Get-ConfirmSql([long]$newDoc, [string]$today) {
    $sql = New-Object Text.StringBuilder
    [void]$sql.AppendLine('CREATE TEMP TABLE IF NOT EXISTS tegen (correctie_id INTEGER, tabel TEXT, nieuwe_rij INTEGER, nieuwe_waarde INTEGER);')
    [void]$sql.AppendLine('DELETE FROM temp.tegen;')
    foreach ($t in @('posten', 'vorderingsregels')) {
        $value = 'CASE c.veld ' + (($correctable[$t] | ForEach-Object { "WHEN '$_' THEN x.$_" }) -join ' ') + ' END'
        if ($t -eq 'posten') {
            $oldDoc = 'o.document_id'
            $newRows = "SELECT y.* FROM posten y WHERE y.document_id = $newDoc"
        } else {
            $oldDoc = '(SELECT document_id FROM vorderingen WHERE id = o.vordering_id)'
            $newRows = "SELECT y.* FROM vorderingsregels y JOIN vorderingen w ON w.id = y.vordering_id WHERE w.document_id = $newDoc"
        }
        [void]$sql.AppendLine(@"
INSERT INTO temp.tegen SELECT c.id, '$t', x.id, $value
  FROM correcties c JOIN $t o ON o.id = c.rij_id JOIN ($newRows) x ON x.nummer IS o.nummer AND x.tekst = o.tekst
  WHERE c.tabel = '$t' AND c.staat = 'open' AND $oldDoc IN (SELECT id FROM documenten WHERE vervangen_door_id = $newDoc)
    AND (SELECT count(*) FROM ($newRows) z WHERE z.nummer IS o.nummer AND z.tekst = o.tekst) = 1;
"@)
    }
    [void]$sql.AppendLine(@"
UPDATE correcties SET staat = 'bevestigd', gesloten_door_id = $newDoc
  WHERE id IN (SELECT t.correctie_id FROM temp.tegen t JOIN correcties k ON k.id = t.correctie_id WHERE CAST(t.nieuwe_waarde AS TEXT) IS k.eigen_waarde);
UPDATE vragen SET antwoord = 'vervallen: opnieuw vergeleken', beantwoord_op = '$today'
  WHERE soort = 'andere waarde' AND antwoord IS NULL AND document_id = $newDoc AND gegevens ->> '$.grond' = 'vervangen'
    AND NOT EXISTS (SELECT 1 FROM temp.tegen t JOIN correcties c ON c.id = t.correctie_id WHERE t.correctie_id = vragen.correctie_id
      AND t.nieuwe_rij = vragen.gegevens ->> '$.nieuwe_rij' AND t.nieuwe_waarde IS vragen.gegevens ->> '$.nieuwe_waarde' AND c.staat = 'open');
INSERT INTO vragen (soort, document_id, correctie_id, gegevens, gesteld_op)
  SELECT 'andere waarde', $newDoc, c.id, json_object('grond', 'vervangen', 'tabel', t.tabel, 'veld', c.veld, 'eigen_waarde', CAST(c.eigen_waarde AS INTEGER), 'datum', c.datum,
    'reden', c.reden, 'documentwaarde', CAST(c.documentwaarde AS INTEGER), 'oud_document', (SELECT vingerafdruk FROM documenten WHERE vervangen_door_id = $newDoc
    AND id = CASE t.tabel WHEN 'posten' THEN (SELECT document_id FROM posten WHERE id = c.rij_id)
      ELSE (SELECT v.document_id FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id WHERE r.id = c.rij_id) END),
    'nieuwe_waarde', t.nieuwe_waarde, 'nieuwe_rij', t.nieuwe_rij), '$today'
  FROM temp.tegen t JOIN correcties c ON c.id = t.correctie_id
  WHERE c.staat = 'open' AND NOT EXISTS (SELECT 1 FROM vragen q WHERE q.soort = 'andere waarde' AND q.correctie_id = c.id AND q.document_id = $newDoc AND q.antwoord IS NULL)
  ORDER BY c.id;
"@)
    return $sql.ToString()
}

# DB-10: pairs of look-alike lines in Project $projectId that do not count as one Post and are not marked
# verschillend (SQL rows: a_tabel, a_id, b_id; b is a line of posten). Two lines of posten: both counted, from two
# Documenten, neither linked on to a Post; the same text (case and outer spaces aside), or the same amount with the
# same number or one text inside the other. A Vorderingsregel without a Post and a line of posten of another
# Document: the same text, or the same number with one text inside the other (a share amount is no price).
function Get-LookAlikeSql([long]$projectId) {
    $inside = "(instr(lower(trim({0}.tekst)), lower(trim(b.tekst))) > 0 OR instr(lower(trim(b.tekst)), lower(trim({0}.tekst))) > 0)"
    return @"
SELECT 'posten' AS a_tabel, a.id AS a_id, b.id AS b_id FROM posten a JOIN posten b ON b.id > a.id AND b.document_id <> a.document_id
  JOIN documenten da ON da.id = a.document_id JOIN documenten db ON db.id = b.document_id
  WHERE da.project_id = $projectId AND db.project_id = $projectId AND a.meegeteld = 1 AND b.meegeteld = 1
    AND a.post_id IS NULL AND b.post_id IS NULL
    AND (lower(trim(a.tekst)) = lower(trim(b.tekst))
      OR (a.prijs_cent = b.prijs_cent AND a.prijs_cent <> 0 AND (a.nummer = b.nummer OR $($inside -f 'a'))))
    AND NOT EXISTS (SELECT 1 FROM verschillend m WHERE m.a_tabel = 'posten' AND ((m.a_id = a.id AND m.post_id = b.id) OR (m.a_id = b.id AND m.post_id = a.id)))
UNION ALL
SELECT 'vorderingsregels', r.id, b.id FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id
  JOIN documenten dr ON dr.id = v.document_id JOIN posten b ON b.document_id <> v.document_id JOIN documenten db ON db.id = b.document_id
  WHERE dr.project_id = $projectId AND db.project_id = $projectId AND r.post_id IS NULL AND b.post_id IS NULL AND b.meegeteld = 1
    AND (lower(trim(r.tekst)) = lower(trim(b.tekst)) OR (r.nummer = b.nummer AND $($inside -f 'r')))
    AND NOT EXISTS (SELECT 1 FROM verschillend m WHERE m.a_tabel = 'vorderingsregels' AND m.a_id = r.id AND m.post_id = b.id)
"@
}

# DB-10: the look-alike pairs of a Project as a JSON list: { regels: [line a, Post b] }.
function Get-LookAlikeJson([long]$projectId) {
    return (Invoke-Change @"
SELECT coalesce(json_group_array(json(x)), '[]') FROM (SELECT json_object('regels', json_array(
    json(CASE l.a_tabel WHEN 'posten' THEN (SELECT $(Get-LineJson 'posten' 'a') FROM posten a WHERE a.id = l.a_id)
      ELSE (SELECT $(Get-LineJson 'vorderingsregels' 'a') FROM vorderingsregels a WHERE a.id = l.a_id) END),
    json((SELECT $(Get-LineJson 'posten' 'b') FROM posten b WHERE b.id = l.b_id)))) AS x
  FROM ($(Get-LookAlikeSql $projectId)) l ORDER BY l.a_tabel DESC, l.a_id, l.b_id);
"@).Trim()
}

# DB-10, SQL inside the store transaction: a mark verschillend on a line that goes becomes one question; the mark
# stays, without that line.
function Get-MarkQuestionSql([long]$docId, [string]$today) {
    $sql = New-Object Text.StringBuilder
    foreach ($t in @('posten', 'vorderingsregels')) {
        [void]$sql.AppendLine(@"
INSERT INTO vragen (soort, document_id, gegevens, gesteld_op)
  SELECT 'verschillend', $docId, json_object('regel', json($(Get-LineJson $t 'x')), 'post', CASE WHEN p.id IS NULL THEN NULL ELSE json($(Get-LineJson 'posten' 'p')) END,
    'door', m.door, 'datum', m.datum), '$today'
  FROM verschillend m JOIN $t x ON x.id = m.a_id LEFT JOIN posten p ON p.id = m.post_id
  WHERE m.a_tabel = '$t' AND (m.a_id IN (SELECT id FROM temp.weg_$t) OR m.post_id IN (SELECT id FROM temp.weg_posten)) ORDER BY m.id;
UPDATE verschillend SET a_id = NULL WHERE a_tabel = '$t' AND a_id IN (SELECT id FROM temp.weg_$t);
"@)
    }
    [void]$sql.AppendLine('UPDATE verschillend SET post_id = NULL WHERE post_id IN (SELECT id FROM temp.weg_posten);')
    return $sql.ToString()
}

# XLS-05: what fails the check before an Excel file, as Dutch lines: a read Document whose stored lines do not add
# up to its printed totals, and a Post that counts twice (two lines of one Document, or two Vorderingsregels of one
# Vordering, that count as the same Post; or a line that counts as a Post of its own Document). The add-up uses the
# read data: it checks the reading against the Document's own totals, so the user's Correcties do not enter it.
function Get-CheckFailures([long]$projectId) {
    $failures = @()
    $docs = (Invoke-Change @"
SELECT coalesce(json_group_array(json(x)), '[]') FROM (SELECT json_object('id', d.id, 'naam', coalesce(d.kopie_pad, substr(d.vingerafdruk, 1, 12)),
  'regels', json((SELECT json_group_array(json_object('pagina', pagina, 'bedrag', prijs_cent, 'btw_bp', btw_bp, 'korting_bp', korting_bp, 'soort', soort))
    FROM posten WHERE document_id = d.id AND meegeteld = 1)),
  'vorderingsregels', json((SELECT json_group_array(json_object('pagina', r.pagina, 'bedrag', r.bedrag_cent, 'btw_bp', r.btw_bp))
    FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id WHERE v.document_id = d.id)),
  'totalen', json((SELECT json_group_array(json_object('pagina', pagina, 'label', label, 'gedrukt', gedrukt_cent)) FROM totalen WHERE document_id = d.id))) AS x
  FROM documenten d WHERE d.project_id = $projectId AND d.leesstaat <> 'niet gelezen' ORDER BY d.id);
"@).Trim() | ConvertFrom-Json
    foreach ($doc in @($docs | ForEach-Object { $_ })) {
        $lines = @($doc.regels | ForEach-Object { New-Line $_.pagina $_.bedrag $_.btw_bp $_.korting_bp ($_.soort -eq 'minwerk') })
        $lines += @($doc.vorderingsregels | ForEach-Object { New-Line $_.pagina $_.bedrag $_.btw_bp $null $false })
        foreach ($g in (Get-Gaps $lines @($doc.totalen | ForEach-Object { $_ }))) {
            $failures += "Document $($doc.id) ($($doc.naam)) telt niet op: $(Format-Gap $g)."
        }
    }
    $failures += @((Invoke-Change @"
SELECT 'Post ' || p.id || ' (' || trim(coalesce(p.nummer, '') || ' ' || p.tekst) || ') telt twee keer in Document ' || x.document_id || '.'
  FROM posten x JOIN posten p ON p.id = x.post_id JOIN documenten d ON d.id = x.document_id
  WHERE d.project_id = $projectId AND x.meegeteld = 1
  GROUP BY x.document_id, x.post_id HAVING count(*) + max(p.document_id = x.document_id) > 1
UNION ALL
SELECT 'Post ' || p.id || ' (' || trim(coalesce(p.nummer, '') || ' ' || p.tekst) || ') telt twee keer in Vordering ' || v.nummer || '.'
  FROM vorderingsregels r JOIN posten p ON p.id = r.post_id JOIN vorderingen v ON v.id = r.vordering_id
  WHERE v.project_id = $projectId GROUP BY r.vordering_id, r.post_id HAVING count(*) > 1;
"@) -split "`r?`n" | Where-Object { $_ })
    # DB-10: look-alike lines that neither count as one Post nor are marked verschillend.
    foreach ($pair in @((Get-LookAlikeJson $projectId) | ConvertFrom-Json | ForEach-Object { $_ })) {
        $names = @($pair.regels | ForEach-Object { "$($_.tabel) rij $($_.id) ($((("$($_.nummer) $($_.tekst)").Trim())), Document $($_.document.Substring(0, 12))...)" })
        $failures += "Twee regels lijken op elkaar en tellen niet als een Post: $($names -join ' en '). Koppel ze (koppel) of markeer ze als verschillend (verschillend)."
    }
    return $failures
}

# Stores one Document's read data in one transaction, or nothing changes (DB-07, DB-08). A line that the new lezing
# has again keeps its row; the other earlier lines and the printed totals go, the new ones are stored. Decisions are
# never removed: what hung on a line that went becomes a question (DB-09).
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
    $today = (Get-Date).ToString('yyyy-MM-dd')
    [void]$sql.AppendLine('BEGIN IMMEDIATE;')
    [void]$sql.AppendLine('CREATE TEMP TABLE begin_vragen AS SELECT coalesce(max(id), 0) AS m FROM vragen;')
    [void]$sql.AppendLine('CREATE TEMP TABLE nieuw_posten (volg INTEGER PRIMARY KEY, pagina INTEGER, nummer TEXT, tekst TEXT NOT NULL, bedrag INTEGER, btw_bp INTEGER, korting_bp INTEGER, voorwaarden TEXT, soort TEXT NOT NULL, meegeteld INTEGER NOT NULL, waarom_niet TEXT);')
    [void]$sql.AppendLine('CREATE TEMP TABLE nieuw_vorderingsregels (volg INTEGER PRIMARY KEY, pagina INTEGER, nummer TEXT, tekst TEXT NOT NULL, aandeel_bp INTEGER, bedrag INTEGER, btw_bp INTEGER);')
    $i = 0
    foreach ($post in (Get-List $l 'posten')) {
        $i++
        $f = Get-Fields $post "post $i" ([ordered]@{ pagina = 'int'; nummer = 'text'; tekst = 'text!'; prijs_cent = 'int'; btw_bp = 'int'
                korting_bp = 'int'; voorwaarden = 'text'; soort = 'text'; meegeteld = 'bool'; waarom_niet = 'text' })
        if ($f.soort -eq 'NULL') { $f.soort = "'offerte'" }
        if ($f.meegeteld -eq 'NULL') { $f.meegeteld = '1' }
        if ($f.meegeteld -eq '1') { $lines += New-Line $post.pagina $post.prijs_cent $post.btw_bp $post.korting_bp ($post.soort -eq 'minwerk') }
        [void]$sql.AppendLine("INSERT INTO temp.nieuw_posten VALUES ($i, $($f.pagina), $($f.nummer), $($f.tekst), $($f.prijs_cent), $($f.btw_bp), $($f.korting_bp), $($f.voorwaarden), $($f.soort), $($f.meegeteld), $($f.waarom_niet));")
    }
    $i = 0
    foreach ($totaal in (Get-List $l 'totalen')) {
        $i++
        $f = Get-Fields $totaal "totaal $i" ([ordered]@{ pagina = 'int'; label = 'text!'; gedrukt_cent = 'int!' })
        $totals += [pscustomobject]@{ pagina = $totaal.pagina; label = $totaal.label; gedrukt = $totaal.gedrukt_cent; sql = $f }
    }
    if ($null -ne $l.vordering) {
        $v = Get-Fields $l.vordering 'de vordering' ([ordered]@{ project = 'text!'; nummer = 'int!'; datum = 'date'; regels = 'list' })
        $p = Get-ProjectId ([string]$l.vordering.project)
        [void]$sql.AppendLine("UPDATE vorderingen SET project_id = $p, nummer = $($v.nummer), datum = $($v.datum) WHERE document_id = $d;")
        [void]$sql.AppendLine("INSERT INTO vorderingen (project_id, document_id, nummer, datum) SELECT $p, $d, $($v.nummer), $($v.datum) WHERE NOT EXISTS (SELECT 1 FROM vorderingen WHERE document_id = $d);")
        $i = 0
        foreach ($regel in (Get-List $l.vordering 'regels')) {
            $i++
            $f = Get-Fields $regel "vorderingsregel $i" ([ordered]@{ pagina = 'int'; nummer = 'text'; tekst = 'text!'; aandeel_bp = 'int'; bedrag_cent = 'int'; btw_bp = 'int' })
            [void]$sql.AppendLine("INSERT INTO temp.nieuw_vorderingsregels VALUES ($i, $($f.pagina), $($f.nummer), $($f.tekst), $($f.aandeel_bp), $($f.bedrag_cent), $($f.btw_bp));")
            $lines += New-Line $regel.pagina $regel.bedrag_cent $regel.btw_bp $null $false
        }
    }
    [void]$sql.AppendLine((Get-PairSql 'posten' "SELECT id, nummer, tekst, prijs_cent AS bedrag, volgorde, pagina, btw_bp, korting_bp FROM posten WHERE document_id = $d" @('pagina', 'btw_bp', 'korting_bp')))
    [void]$sql.AppendLine((Get-PairSql 'vorderingsregels' ("SELECT r.id, r.nummer, r.tekst, r.bedrag_cent AS bedrag, r.volgorde, r.pagina, r.aandeel_bp, r.btw_bp FROM vorderingsregels r " +
        "JOIN vorderingen v ON v.id = r.vordering_id WHERE v.document_id = $d") @('pagina', 'aandeel_bp', 'btw_bp')))
    [void]$sql.AppendLine((Get-QuestionSql 'posten' $today $d))
    [void]$sql.AppendLine((Get-QuestionSql 'vorderingsregels' $today $d))
    [void]$sql.AppendLine((Get-MarkQuestionSql $d $today))
    # Lines elsewhere that were linked to a Post that goes: one question each, then the link is cleared.
    $postJson = Get-LineJson 'posten' 'p'
    foreach ($t in @('posten', 'vorderingsregels')) {
        [void]$sql.AppendLine(@"
INSERT INTO vragen (soort, document_id, gegevens, gesteld_op)
  SELECT 'koppeling', $d, json_object('regel', json($(Get-LineJson $t 'x')), 'post', json($postJson), 'gekoppeld_door', x.gekoppeld_door), '$today'
  FROM $t x JOIN posten p ON p.id = x.post_id
  WHERE x.post_id IN (SELECT id FROM temp.weg_posten) AND x.id NOT IN (SELECT id FROM temp.weg_$t) ORDER BY x.id;
UPDATE $t SET post_id = NULL, gekoppeld_door = NULL WHERE post_id IN (SELECT id FROM temp.weg_posten);
"@)
    }
    [void]$sql.AppendLine(@"
UPDATE posten SET pagina = n.pagina, btw_bp = n.btw_bp, korting_bp = n.korting_bp, voorwaarden = n.voorwaarden, soort = n.soort,
  meegeteld = n.meegeteld, waarom_niet = n.waarom_niet, volgorde = n.volg
  FROM (SELECT pp.id AS rij, np.* FROM temp.paar_posten pp JOIN temp.nieuw_posten np ON np.volg = pp.volg) AS n WHERE posten.id = n.rij;
DELETE FROM posten WHERE id IN (SELECT id FROM temp.weg_posten);
INSERT INTO posten (document_id, volgorde, pagina, nummer, tekst, prijs_cent, btw_bp, korting_bp, voorwaarden, soort, meegeteld, waarom_niet)
  SELECT $d, volg, pagina, nummer, tekst, bedrag, btw_bp, korting_bp, voorwaarden, soort, meegeteld, waarom_niet FROM temp.nieuw_posten
  WHERE volg NOT IN (SELECT volg FROM temp.paar_posten) ORDER BY volg;
UPDATE vorderingsregels SET pagina = n.pagina, aandeel_bp = n.aandeel_bp, btw_bp = n.btw_bp, volgorde = n.volg
  FROM (SELECT pr.id AS rij, nr.* FROM temp.paar_vorderingsregels pr JOIN temp.nieuw_vorderingsregels nr ON nr.volg = pr.volg) AS n WHERE vorderingsregels.id = n.rij;
DELETE FROM vorderingsregels WHERE id IN (SELECT id FROM temp.weg_vorderingsregels);
INSERT INTO vorderingsregels (vordering_id, volgorde, pagina, nummer, tekst, aandeel_bp, bedrag_cent, btw_bp)
  SELECT (SELECT id FROM vorderingen WHERE document_id = $d), volg, pagina, nummer, tekst, aandeel_bp, bedrag, btw_bp FROM temp.nieuw_vorderingsregels
  WHERE volg NOT IN (SELECT volg FROM temp.paar_vorderingsregels) ORDER BY volg;
DELETE FROM totalen WHERE document_id = $d;
"@)
    foreach ($t in $totals) {
        [void]$sql.AppendLine("INSERT INTO totalen (document_id, pagina, label, gedrukt_cent) VALUES ($d, $($t.sql.pagina), $($t.sql.label), $($t.sql.gedrukt_cent));")
    }
    if ($null -eq $l.vordering) { [void]$sql.AppendLine("DELETE FROM vorderingen WHERE document_id = $d;") }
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
    [void]$sql.AppendLine((Get-ReReadSql 'posten' $d $today))
    [void]$sql.AppendLine((Get-ReReadSql 'vorderingsregels' $d $today))
    # An open question about a line that is gone is out of date: it closes; the comparison below asks again if needed.
    [void]$sql.AppendLine(@"
UPDATE vragen SET antwoord = 'vervallen: de regel is opnieuw gelezen', beantwoord_op = '$today'
  WHERE soort = 'andere waarde' AND antwoord IS NULL AND NOT EXISTS (
    SELECT 1 FROM posten WHERE vragen.gegevens ->> '$.tabel' = 'posten' AND id = vragen.gegevens ->> '$.nieuwe_rij'
    UNION ALL SELECT 1 FROM vorderingsregels WHERE vragen.gegevens ->> '$.tabel' = 'vorderingsregels' AND id = vragen.gegevens ->> '$.nieuwe_rij');
"@)
    [void]$sql.AppendLine((Get-ConfirmSql $d $today))
    [void]$sql.AppendLine('SELECT count(*) FROM vragen WHERE id > (SELECT m FROM temp.begin_vragen);')
    [void]$sql.AppendLine('COMMIT;')
    $asked = [long](Invoke-Change $sql.ToString()).Trim()
    $what = "de lezing van Document $d (vingerafdruk $($fp.Substring(0, 12))...)"
    $message = if ($state -eq 'gelezen') { "Opgeslagen: $what; telt op." }
        else { "Opgeslagen met het merk telt niet op: $what. " + (($gaps | ForEach-Object { Format-Gap $_ }) -join '; ') + '.' }
    if ($asked -gt 0) { $message += " $asked vraag/vragen voor de gebruiker (zie: vragen)." }
    [Console]::Out.WriteLine($message)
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
-- Lines keep their row over a re-read when number, text and amount stay (DB-09); AUTOINCREMENT: a row id is never
-- given twice, so no decision can land on another line. post_id: the one Post this line counts as (DB-10).
CREATE TABLE IF NOT EXISTS posten (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  post_id INTEGER REFERENCES posten (id) ON DELETE SET NULL,
  gekoppeld_door TEXT CHECK (gekoppeld_door IN ('Claude', 'gebruiker')),
  volgorde INTEGER,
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
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  vordering_id INTEGER NOT NULL REFERENCES vorderingen (id) ON DELETE CASCADE,
  post_id INTEGER REFERENCES posten (id) ON DELETE SET NULL,
  volgorde INTEGER,
  nummer TEXT,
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
-- A Correctie is the user's value for one field of one row (DB-04). rij_id is empty only while a re-read left it
-- without a row; then a question asks where it belongs (DB-09). staat: open; bevestigd by a replacing Document
-- (gesloten_door_id, DB-05); ingetrokken when the user takes the Document's value after all. Only an ingetrokken
-- Correctie stops counting.
CREATE TABLE IF NOT EXISTS correcties (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  tabel TEXT NOT NULL CHECK (tabel IN ('posten', 'vorderingsregels')),
  rij_id INTEGER,
  veld TEXT NOT NULL,
  documentwaarde TEXT,
  eigen_waarde TEXT NOT NULL,
  datum TEXT NOT NULL,
  reden TEXT,
  fout_id INTEGER REFERENCES fouten (id),
  staat TEXT NOT NULL DEFAULT 'open' CHECK (staat IN ('open', 'bevestigd', 'ingetrokken')),
  gesloten_door_id INTEGER REFERENCES documenten (id)
) STRICT;
CREATE INDEX IF NOT EXISTS correcties_rij ON correcties (tabel, rij_id);
CREATE INDEX IF NOT EXISTS correcties_open ON correcties (tabel, rij_id) WHERE gesloten_door_id IS NULL;
CREATE UNIQUE INDEX IF NOT EXISTS correcties_een_per_veld ON correcties (tabel, rij_id, veld) WHERE staat <> 'ingetrokken';
-- Questions for the user that a script raised (DB-05, DB-09): a decision without its line, or a replacing Document
-- with another value. gegevens: JSON with both sides. Open while antwoord is empty.
CREATE TABLE IF NOT EXISTS vragen (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  soort TEXT NOT NULL CHECK (soort IN ('correctie', 'koppeling', 'andere waarde', 'verschillend')),
  document_id INTEGER NOT NULL REFERENCES documenten (id),
  correctie_id INTEGER REFERENCES correcties (id),
  gegevens TEXT NOT NULL,
  gesteld_op TEXT NOT NULL,
  antwoord TEXT,
  beantwoord_op TEXT
) STRICT;
CREATE INDEX IF NOT EXISTS vragen_open ON vragen (id) WHERE antwoord IS NULL;
-- DB-10: two look-alike lines that are two different things (a decision of the user or Claude): line a (posten or
-- vorderingsregels) and Post post_id. A side is empty only after a re-read removed that line (then a question).
CREATE TABLE IF NOT EXISTS verschillend (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  a_tabel TEXT NOT NULL CHECK (a_tabel IN ('posten', 'vorderingsregels')),
  a_id INTEGER,
  post_id INTEGER REFERENCES posten (id) ON DELETE SET NULL,
  door TEXT NOT NULL CHECK (door IN ('Claude', 'gebruiker')),
  datum TEXT NOT NULL
) STRICT;
CREATE INDEX IF NOT EXISTS verschillend_a ON verschillend (a_tabel, a_id);
CREATE INDEX IF NOT EXISTS verschillend_post ON verschillend (post_id);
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
    'waarden' {
        # DB-04: the one read of a Project's lines for every calculation and the Excel file: each value with the
        # user's Correctie applied, his Correcties beside it, and the row ids that the decision verbs take.
        $projectId = Get-ProjectId $Project
        $postFields = ($correctable.posten | ForEach-Object { "'$_', " + (Get-Effective 'posten' 'p' $_) }) -join ', '
        $regelFields = ($correctable.vorderingsregels | ForEach-Object { "'$_', " + (Get-Effective 'vorderingsregels' 'r' $_) }) -join ', '
        $json = (Invoke-Change @"
SELECT json_object('project', pr.code, 'documenten', json((SELECT json_group_array(json_object(
  'id', d.id, 'vingerafdruk', d.vingerafdruk, 'kopie', d.kopie_pad, 'datum', d.datum, 'staat', d.staat, 'leesstaat', d.leesstaat,
  'vervangen_door', (SELECT vingerafdruk FROM documenten WHERE id = d.vervangen_door_id),
  'posten', json((SELECT json_group_array(json_object('id', p.id, 'pagina', p.pagina, 'nummer', p.nummer, 'tekst', p.tekst,
      $postFields, 'voorwaarden', p.voorwaarden, 'soort', p.soort,
      'meegeteld', json(CASE p.meegeteld WHEN 1 THEN 'true' ELSE 'false' END), 'waarom_niet', p.waarom_niet, 'post_id', p.post_id,
      'gekoppeld_door', p.gekoppeld_door, 'correcties', $(Get-CorrectiesJson 'posten' 'p')) ORDER BY p.volgorde, p.id) FROM posten p WHERE p.document_id = d.id)),
  'totalen', json((SELECT json_group_array(json_object('pagina', t.pagina, 'label', t.label, 'gedrukt_cent', t.gedrukt_cent) ORDER BY t.id)
    FROM totalen t WHERE t.document_id = d.id)),
  'vordering', json((SELECT json_object('id', v.id, 'project', vp.code, 'nummer', v.nummer, 'datum', v.datum, 'fase', v.fase,
      'regels', json((SELECT json_group_array(json_object('id', r.id, 'pagina', r.pagina, 'nummer', r.nummer, 'tekst', r.tekst, $regelFields,
        'post_id', r.post_id, 'gekoppeld_door', r.gekoppeld_door, 'correcties', $(Get-CorrectiesJson 'vorderingsregels' 'r')) ORDER BY r.volgorde, r.id)
        FROM vorderingsregels r WHERE r.vordering_id = v.id)))
    FROM vorderingen v JOIN projecten vp ON vp.id = v.project_id WHERE v.document_id = d.id))) ORDER BY d.id)
  FROM documenten d WHERE d.project_id = pr.id)))
FROM projecten pr WHERE pr.id = $projectId;
"@).Trim()
        [Console]::Out.WriteLine($json)
    }
    'vervangen' {
        # DB-05: Document -Nieuw replaces Document -Vingerafdruk (same Project). The open Correcties on the old one
        # are compared with the new one at once; when the new one is read later, the store verb compares them then.
        foreach ($v in @($Vingerafdruk, $Nieuw)) { if ($v -notmatch '^[0-9A-Fa-f]{64}\z') { Stop-Assistent "Niet gedaan: '$v' is geen vingerafdruk (SHA-256). $usage" } }
        $ids = (Invoke-Change ("SELECT o.id || '|' || n.id || '|' || (o.project_id = n.project_id) || '|' || coalesce(o.vervangen_door_id, 0) || '|' || coalesce(n.vervangen_door_id, 0) FROM documenten o, documenten n WHERE o.vingerafdruk = " +
            (ConvertTo-SqlText $Vingerafdruk.ToLowerInvariant()) + " AND n.vingerafdruk = " + (ConvertTo-SqlText $Nieuw.ToLowerInvariant()) + ";")).Trim()
        if (-not $ids) { Stop-Assistent "Niet gedaan: een van beide Documenten bestaat niet." }
        $old, $new, $sameProject, $before, $newReplaced = $ids.Split('|')
        if ($old -eq $new) { Stop-Assistent "Niet gedaan: een Document vervangt zichzelf niet." }
        if ($sameProject -ne '1') { Stop-Assistent "Niet gedaan: de twee Documenten horen bij een ander Project." }
        if ($before -ne '0' -and $before -ne $new) { Stop-Assistent "Niet gedaan: dit Document is al vervangen door een ander Document." }
        # A new Document that is itself replaced would make a chain or a loop: the newest version replaces.
        if ($newReplaced -ne '0') { Stop-Assistent "Niet gedaan: het nieuwe Document is zelf al vervangen; geef de nieuwste versie." }
        $today = (Get-Date).ToString('yyyy-MM-dd')
        $out = (Invoke-Change @"
BEGIN IMMEDIATE;
CREATE TEMP TABLE begin_vragen AS SELECT coalesce(max(id), 0) AS m FROM vragen;
CREATE TEMP TABLE begin_bevestigd AS SELECT count(*) AS m FROM correcties WHERE staat = 'bevestigd';
UPDATE documenten SET staat = 'vervangen', vervangen_door_id = $new, vervangen_op = coalesce(vervangen_op, '$today') WHERE id = $old;
$(Get-ConfirmSql $new $today)
SELECT (SELECT count(*) FROM correcties WHERE staat = 'bevestigd') - (SELECT m FROM temp.begin_bevestigd) || '|' ||
  (SELECT count(*) FROM vragen WHERE id > (SELECT m FROM temp.begin_vragen));
COMMIT;
"@).Trim()
        $confirmed, $asked = $out.Split('|')
        [Console]::Out.WriteLine("Document $old is vervangen door Document $new. $confirmed Correctie(s) bevestigd; $asked vraag/vragen voor de gebruiker (zie: vragen).")
    }
    'fout' {
        # DB-09: a Fout in a Document. The same Fout found again (same Document, page and what it says) updates the
        # old one, so its Afhandeling stays.
        if ($Vingerafdruk -notmatch '^[0-9A-Fa-f]{64}\z') { Stop-Assistent "Niet gedaan: de vingerafdruk is geen SHA-256. $usage" }
        if (-not $WatErStaat -or -not $WatErStaat.Trim()) { Stop-Assistent "Niet gedaan: geef met -WatErStaat wat het Document zegt. $usage" }
        if (-not $Waarom -or -not $Waarom.Trim()) { Stop-Assistent "Niet gedaan: geef met -Waarom waarom het een Fout is. $usage" }
        $page = if ($Pagina) { [string](ConvertTo-Whole $Pagina 'Pagina') } else { 'NULL' }
        $amount = if ($Bedrag) { [string](ConvertTo-Whole $Bedrag 'Bedrag (in hele cent)') } else { 'NULL' }
        $doc = (Invoke-Change ("SELECT id FROM documenten WHERE vingerafdruk = " + (ConvertTo-SqlText $Vingerafdruk.ToLowerInvariant()) + ";")).Trim()
        if (-not $doc) { Stop-Assistent "Niet gedaan: er is geen Document met vingerafdruk $Vingerafdruk." }
        $same = "document_id = $doc AND pagina IS $page AND wat_er_staat = $(ConvertTo-SqlText $WatErStaat)"
        $set = "juiste_waarde = $(ConvertTo-SqlText $(if ($Juist) { $Juist })), bedrag_cent = $amount, waarom = $(ConvertTo-SqlText $Waarom)"
        $out = (Invoke-Change @"
BEGIN IMMEDIATE;
SELECT CASE WHEN EXISTS (SELECT 1 FROM fouten WHERE $same) THEN 'weer' ELSE 'nieuw' END;
UPDATE fouten SET $set WHERE id = (SELECT min(id) FROM fouten WHERE $same);
INSERT INTO fouten (document_id, pagina, wat_er_staat, juiste_waarde, bedrag_cent, waarom)
  SELECT $doc, $page, $(ConvertTo-SqlText $WatErStaat), $(ConvertTo-SqlText $(if ($Juist) { $Juist })), $amount, $(ConvertTo-SqlText $Waarom)
  WHERE NOT EXISTS (SELECT 1 FROM fouten WHERE $same);
SELECT min(id) FROM fouten WHERE $same;
COMMIT;
"@).Trim() -split "`r?`n"
        if ($out[0] -eq 'weer') { [Console]::Out.WriteLine("Fout $($out[1]) bestond al en is bijgewerkt; haar Afhandeling blijft.") }
        else { [Console]::Out.WriteLine("Fout $($out[1]) opgeslagen.") }
    }
    'afhandeling' {
        # What the user decided about a Fout (a decision: no re-read removes it).
        $foutId = ConvertTo-Whole $Fout 'Fout'
        if (-not $Afhandeling -or -not $Afhandeling.Trim()) { Stop-Assistent "Niet gedaan: geef met -Afhandeling wat de gebruiker besliste. $usage" }
        $changed = (Invoke-Change "UPDATE fouten SET afhandeling = $(ConvertTo-SqlText $Afhandeling) WHERE id = $foutId; SELECT changes();").Trim()
        if ($changed -ne '1') { Stop-Assistent "Niet gedaan: er is geen Fout $foutId." }
        [Console]::Out.WriteLine("Afhandeling van Fout $($foutId): $Afhandeling")
    }
    'fouten' {
        # The Fouten of a Project as a JSON list, with the user's Afhandeling and the Correctie that settled each.
        $projectId = Get-ProjectId $Project
        $json = (Invoke-Change @"
SELECT coalesce(json_group_array(json(x)), '[]') FROM (SELECT json_object('id', f.id, 'document', d.vingerafdruk, 'kopie', d.kopie_pad,
  'pagina', f.pagina, 'wat_er_staat', f.wat_er_staat, 'juiste_waarde', f.juiste_waarde, 'bedrag_cent', f.bedrag_cent, 'waarom', f.waarom,
  'afhandeling', f.afhandeling, 'correctie_id', (SELECT min(c.id) FROM correcties c WHERE c.fout_id = f.id)) AS x
  FROM fouten f JOIN documenten d ON d.id = f.document_id WHERE d.project_id = $projectId ORDER BY f.id);
"@).Trim()
        [Console]::Out.WriteLine($json)
    }
    'koppel' {
        # DB-10: a link answer: this line counts as that Post (a line of posten that no other line counts as, in the
        # same Project). One level only: a Post that is itself linked on, or that other lines count as, is refused.
        if (-not $correctable.ContainsKey($Tabel)) { Stop-Assistent "Niet gedaan: -Tabel '$Tabel' kan niet; kies posten of vorderingsregels." }
        if (@('Claude', 'gebruiker') -cnotcontains $Door) { Stop-Assistent "Niet gedaan: -Door '$Door' kan niet; kies Claude of gebruiker." }
        $row = ConvertTo-Whole $Rij 'Rij'
        $target = ConvertTo-Whole $Post 'Post'
        $sourceProject = Get-RowProjectSql $Tabel $row
        $sourceDoc = Get-RowDocumentSql $Tabel $row
        $check = @"
CASE
  WHEN NOT EXISTS (SELECT 1 FROM $Tabel WHERE id = $row) THEN '$Tabel heeft geen rij $row'
  WHEN NOT EXISTS (SELECT 1 FROM posten WHERE id = $target) THEN 'er is geen Post met rij $target'
  WHEN (SELECT post_id FROM posten WHERE id = $target) IS NOT NULL THEN 'rij $target telt zelf al als een andere Post; koppel aan die Post'
  WHEN '$Tabel' = 'posten' AND $row = $target THEN 'een regel telt niet als zichzelf'
  WHEN '$Tabel' = 'posten' AND EXISTS (SELECT 1 FROM posten WHERE post_id = $row) THEN 'andere regels tellen al als rij $row; koppel eerst die'
  WHEN $sourceDoc = (SELECT document_id FROM posten WHERE id = $target) THEN 'een regel telt niet als een Post van haar eigen Document'
  WHEN $sourceProject IS NOT (SELECT d.project_id FROM posten p JOIN documenten d ON d.id = p.document_id WHERE p.id = $target) THEN 'de regel en de Post horen bij een ander Project'
  ELSE 'ok' END
"@
        $out = (Invoke-Change @"
BEGIN IMMEDIATE;
SELECT $check;
UPDATE $Tabel SET post_id = $target, gekoppeld_door = '$Door' WHERE id = $row AND ($check) = 'ok';
COMMIT;
"@).Trim()
        if ($out -ne 'ok') { Stop-Assistent "Niet gedaan: $out. Er is niets veranderd." }
        [Console]::Out.WriteLine("Gekoppeld: $Tabel rij $row telt als Post $target (door $Door).")
    }
    'vragen' {
        # DB-05, DB-09: the open questions for the user, as a JSON list; the chat asks them in one block.
        $filter = ''
        if ($Project) { $filter = "AND d.project_id = $(Get-ProjectId $Project)" }
        $json = (Invoke-Change @"
SELECT coalesce(json_group_array(json(x)), '[]') FROM (SELECT json_object('id', q.id, 'soort', q.soort, 'document', d.vingerafdruk,
  'kopie', d.kopie_pad, 'correctie_id', q.correctie_id, 'gesteld_op', q.gesteld_op, 'gegevens', json(q.gegevens),
  'vraag', CASE q.soort
    WHEN 'correctie' THEN 'Correctie ' || q.correctie_id || ': de gebruiker gaf ' || (q.gegevens ->> '$.veld') || ' ' ||
      (q.gegevens ->> '$.eigen_waarde') || ' (het Document zei ' || coalesce(q.gegevens ->> '$.documentwaarde', 'niets') || ', ' ||
      (q.gegevens ->> '$.datum') || '). Die regel (' || coalesce(q.gegevens ->> '$.regel.nummer', '') || ' ' || (q.gegevens ->> '$.regel.tekst') ||
      ') staat niet meer in de nieuwe lezing. Bij welke regel hoort de Correctie?'
    WHEN 'koppeling' THEN 'De regel ' || coalesce(q.gegevens ->> '$.regel.nummer', '') || ' ' || (q.gegevens ->> '$.regel.tekst') ||
      ' telde als Post ' || coalesce(q.gegevens ->> '$.post.nummer', '') || ' ' || (q.gegevens ->> '$.post.tekst') ||
      '; een van beide staat niet meer in de nieuwe lezing. Als welke Post telt de regel nu?'
    WHEN 'verschillend' THEN 'De regel ' || coalesce(q.gegevens ->> '$.regel.nummer', '') || ' ' || (q.gegevens ->> '$.regel.tekst') ||
      ' en Post ' || coalesce(q.gegevens ->> '$.post.nummer', '') || ' ' || coalesce(q.gegevens ->> '$.post.tekst', '') ||
      ' waren als verschillend gemarkeerd; een van beide staat niet meer in de nieuwe lezing. Kijk opnieuw (gelijkend).'
    ELSE 'Correctie ' || q.correctie_id || ': de gebruiker gaf ' || (q.gegevens ->> '$.veld') || ' ' || (q.gegevens ->> '$.eigen_waarde') ||
      ' (' || (q.gegevens ->> '$.datum') || '); ' || CASE q.gegevens ->> '$.grond' WHEN 'herlezing' THEN 'een nieuwe lezing van het Document'
      ELSE 'het nieuwe Document' END || ' zegt ' || coalesce(q.gegevens ->> '$.nieuwe_waarde', 'niets') ||
      '. Welke waarde geldt?' END) AS x
  FROM vragen q JOIN documenten d ON d.id = q.document_id WHERE q.antwoord IS NULL $filter ORDER BY q.id);
"@).Trim()
        [Console]::Out.WriteLine($json)
    }
    'beantwoord' {
        # The user's answer to one question. -Rij: the row a Correctie belongs to now. -Keuze document: the user takes
        # the Document's value after all, so his Correctie is ingetrokken. -Keuze eigen: his value stays (DB-05).
        $question = ConvertTo-Whole $Vraag 'Vraag'
        if (-not $Antwoord -or -not $Antwoord.Trim()) { Stop-Assistent "Niet gedaan: geef het antwoord van de gebruiker met -Antwoord. $usage" }
        if ($Keuze -and @('eigen', 'document') -cnotcontains $Keuze) { Stop-Assistent "Niet gedaan: -Keuze '$Keuze' kan niet; kies eigen of document." }
        $info = (Invoke-Change "SELECT q.soort, coalesce(q.correctie_id, 0), coalesce(c.tabel, ''), coalesce(c.veld, ''), coalesce(q.gegevens ->> '$.nieuwe_rij', 0), d.project_id FROM vragen q JOIN documenten d ON d.id = q.document_id LEFT JOIN correcties c ON c.id = q.correctie_id WHERE q.id = $question AND q.antwoord IS NULL;").Trim()
        if (-not $info) { Stop-Assistent "Niet gedaan: er is geen open vraag $question." }
        $soort, $cid, $table, $field, $newRow, $questionProject = $info.Split('|')
        if ($cid -ne '0' -and (-not $correctable.ContainsKey($table) -or $correctable[$table] -cnotcontains $field)) { Stop-Assistent "Niet gedaan: de Correctie van vraag $question is stuk." }
        $today = (Get-Date).ToString('yyyy-MM-dd')
        $change = ''
        if ($Rij -and $Keuze) { Stop-Assistent "Niet gedaan: geef -Rij of -Keuze, niet allebei." }
        if ($Rij) {
            if ($soort -ne 'correctie') { Stop-Assistent "Niet gedaan: -Rij past alleen bij een vraag over een Correctie zonder regel." }
            $row = ConvertTo-Whole $Rij 'Rij'
            $project = (Invoke-Change "SELECT $(Get-RowProjectSql $table $row);").Trim()
            if (-not $project) { Stop-Assistent "Niet gedaan: $table heeft geen rij $row. Er is niets veranderd." }
            if ($project -ne $questionProject) { Stop-Assistent "Niet gedaan: $table rij $row hoort bij een ander Project dan de vraag. Er is niets veranderd." }
            $change = "UPDATE correcties SET rij_id = $row, documentwaarde = (SELECT CAST($field AS TEXT) FROM $table WHERE id = $row) WHERE id = $cid;"
        } elseif ($Keuze -eq 'document') {
            if ($cid -eq '0') { Stop-Assistent "Niet gedaan: vraag $question gaat niet over een Correctie." }
            $change = "UPDATE correcties SET staat = 'ingetrokken' WHERE id = $cid;"
        } elseif ($Keuze -eq 'eigen') {
            if ($soort -ne 'andere waarde') { Stop-Assistent "Niet gedaan: -Keuze eigen past alleen bij een vraag over een andere waarde." }
            $exists = (Invoke-Change "SELECT count(*) FROM $table WHERE id = $newRow;").Trim()
            if ($exists -ne '1') { Stop-Assistent "Niet gedaan: de regel van vraag $question staat niet meer in de database; de vraag blijft open. Vraag de lijst opnieuw op (vragen)." }
            # His value stays and now sits on the line the question names, beside that line's Document value.
            $change = "UPDATE correcties SET rij_id = $newRow, documentwaarde = (SELECT CAST($field AS TEXT) FROM $table WHERE id = $newRow) WHERE id = $cid;"
        } elseif ($soort -eq 'andere waarde') {
            Stop-Assistent "Niet gedaan: vraag $question vraagt welke waarde geldt; geef -Keuze eigen of -Keuze document."
        } elseif ($soort -eq 'correctie') {
            Stop-Assistent "Niet gedaan: vraag $question gaat over een Correctie zonder regel; geef de regel met -Rij, of -Keuze document als de waarde van het Document geldt."
        }
        [void](Invoke-Change @"
BEGIN IMMEDIATE;
$change
UPDATE vragen SET antwoord = $(ConvertTo-SqlText $Antwoord), beantwoord_op = '$today' WHERE id = $question AND antwoord IS NULL;
COMMIT;
"@)
        [Console]::Out.WriteLine("Vraag $question beantwoord: $Antwoord")
    }
    'correctie' {
        # DB-04: the user's value for one field of one row; the Document and its read data stay as they are. A second
        # Correctie on the same field replaces his earlier value. DB-06: -Fout links the Fout it settles; an open
        # Fout gets the Afhandeling gecorrigeerd. No Fout is ever made here.
        if (-not $correctable.ContainsKey($Tabel)) { Stop-Assistent "Niet gedaan: -Tabel '$Tabel' kan niet; kies posten of vorderingsregels." }
        if ($correctable[$Tabel] -cnotcontains $Veld) { Stop-Assistent "Niet gedaan: -Veld '$Veld' kan niet in $Tabel; kies $($correctable[$Tabel] -join ', ')." }
        $row = ConvertTo-Whole $Rij 'Rij'
        $value = ConvertTo-Whole $Waarde 'Waarde (bedragen in hele cent, aandelen en tarieven in honderdsten van een procent)'
        if (-not $Reden -or -not $Reden.Trim()) { Stop-Assistent "Niet gedaan: geef de reden van de gebruiker met -Reden. $usage" }
        $today = (Get-Date).ToString('yyyy-MM-dd')
        $same = "tabel = '$Tabel' AND rij_id = $row AND veld = '$Veld' AND staat <> 'ingetrokken'"
        $set = "eigen_waarde = '$value', datum = '$today', reden = $(ConvertTo-SqlText $Reden)"
        $link = ''
        if ($Fout) {
            $foutId = ConvertTo-Whole $Fout 'Fout'
            $rowDoc = if ($Tabel -eq 'posten') { "SELECT document_id FROM posten WHERE id = $row" }
                else { "SELECT v.document_id FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id WHERE r.id = $row" }
            $fits = (Invoke-Change "SELECT count(*) FROM fouten WHERE id = $foutId AND document_id = ($rowDoc);").Trim()
            if ($fits -ne '1') { Stop-Assistent "Niet gedaan: Fout $foutId bestaat niet, of hoort niet bij het Document van $Tabel rij $row. Er is niets veranderd." }
            $link = "UPDATE correcties SET fout_id = $foutId WHERE $same;`n" +
                "UPDATE fouten SET afhandeling = 'gecorrigeerd' WHERE id = $foutId AND afhandeling IS NULL AND EXISTS (SELECT 1 FROM correcties WHERE $same);"
        }
        $out = (Invoke-Change @"
BEGIN IMMEDIATE;
UPDATE correcties SET $set, staat = 'open', gesloten_door_id = NULL, documentwaarde = (SELECT CAST($Veld AS TEXT) FROM $Tabel WHERE id = $row)
  WHERE $same AND EXISTS (SELECT 1 FROM $Tabel WHERE id = $row);
INSERT INTO correcties (tabel, rij_id, veld, documentwaarde, eigen_waarde, datum, reden)
  SELECT '$Tabel', id, '$Veld', CAST($Veld AS TEXT), '$value', '$today', $(ConvertTo-SqlText $Reden) FROM $Tabel
  WHERE id = $row AND NOT EXISTS (SELECT 1 FROM correcties WHERE $same);
$link
SELECT id, coalesce(documentwaarde, 'leeg') FROM correcties WHERE $same;
COMMIT;
"@).Trim()
        if (-not $out) { Stop-Assistent "Niet gedaan: $Tabel heeft geen rij $row. Er is niets veranderd." }
        $parts = $out.Split('|')
        [Console]::Out.WriteLine("Correctie $($parts[0]) opgeslagen: $Tabel rij $row, $Veld van de gebruiker $value (het Document zegt $($parts[1])), $today.")
    }
    'gelijkend' {
        # DB-10: look-alike lines of a Project that do not count as one Post, as a JSON list of pairs; Claude links
        # them (koppel) or puts an unclear pair in the question block.
        $projectId = Get-ProjectId $Project
        [Console]::Out.WriteLine((Get-LookAlikeJson $projectId))
    }
    'verschillend' {
        # DB-10: two look-alike lines are two different things; the mark stops the check before Excel from failing on
        # them. -Tabel/-Rij: a line of posten or a Vorderingsregel; -Post: a line of posten of another Document.
        if (-not $correctable.ContainsKey($Tabel)) { Stop-Assistent "Niet gedaan: -Tabel '$Tabel' kan niet; kies posten of vorderingsregels." }
        if (@('Claude', 'gebruiker') -cnotcontains $Door) { Stop-Assistent "Niet gedaan: -Door '$Door' kan niet; kies Claude of gebruiker." }
        $row = ConvertTo-Whole $Rij 'Rij'
        $target = ConvertTo-Whole $Post 'Post'
        $check = @"
CASE
  WHEN $(Get-RowProjectSql $Tabel $row) IS NULL THEN '$Tabel heeft geen rij $row'
  WHEN $(Get-RowProjectSql 'posten' $target) IS NULL THEN 'er is geen Post met rij $target'
  WHEN $(Get-RowProjectSql $Tabel $row) <> $(Get-RowProjectSql 'posten' $target) THEN 'de twee regels horen bij een ander Project'
  WHEN $(Get-RowDocumentSql $Tabel $row) = $(Get-RowDocumentSql 'posten' $target) THEN 'de twee regels staan in hetzelfde Document'
  ELSE 'ok' END
"@
        $out = (Invoke-Change @"
BEGIN IMMEDIATE;
SELECT $check;
INSERT INTO verschillend (a_tabel, a_id, post_id, door, datum) SELECT '$Tabel', $row, $target, '$Door', '$((Get-Date).ToString('yyyy-MM-dd'))'
  WHERE ($check) = 'ok' AND NOT EXISTS (SELECT 1 FROM verschillend WHERE a_tabel = '$Tabel' AND a_id = $row AND post_id = $target);
COMMIT;
"@).Trim()
        if ($out -ne 'ok') { Stop-Assistent "Niet gedaan: $out. Er is niets veranderd." }
        [Console]::Out.WriteLine("Gemarkeerd als verschillend: $Tabel rij $row en Post $target (door $Door).")
    }
    'controle' {
        # DB-03: a Vordering's Project equals its Document's Project (reported). XLS-05, with -Project: the check
        # before each Excel file; it fails (exit 1) when stored lines do not add up or a Post counts twice.
        $failures = @()
        $filter = ''
        if ($Project) {
            $projectId = Get-ProjectId $Project
            $filter = "AND $projectId IN (v.project_id, d.project_id)"
            $failures = @(Get-CheckFailures $projectId)
        }
        $found = @((Invoke-Change @"
SELECT 'Vordering ' || v.nummer || ' van Project ' || pv.code || ': haar Document (' ||
  coalesce(d.kopie_pad, substr(d.vingerafdruk, 1, 12)) || ') hoort bij Project ' || pd.code || '.'
FROM vorderingen v
JOIN documenten d ON d.id = v.document_id
JOIN projecten pv ON pv.id = v.project_id
JOIN projecten pd ON pd.id = d.project_id
WHERE v.project_id <> d.project_id $filter
ORDER BY pv.code, v.nummer;
"@) -split "`r?`n" | Where-Object { $_ })
        $found = @($failures) + $found
        if ($found.Count -eq 0) { [Console]::Out.WriteLine('Geen problemen gevonden.') }
        else {
            [Console]::Out.WriteLine("$($found.Count) probleem/problemen:")
            foreach ($line in $found) { [Console]::Out.WriteLine($line) }
        }
        if ($failures.Count -gt 0) { exit 1 }
    }
    'lezing' {
        if ($Vingerafdruk -notmatch '^[0-9A-Fa-f]{64}\z') { Stop-Assistent "Niet gedaan: de vingerafdruk is geen SHA-256. $usage" }
        $fp = ConvertTo-SqlText $Vingerafdruk.ToLowerInvariant()
        $json = (Invoke-Change @"
SELECT json_object(
  'vingerafdruk', d.vingerafdruk, 'leesstaat', d.leesstaat,
  'posten', json((SELECT json_group_array(json_object('pagina', pagina, 'nummer', nummer, 'tekst', tekst,
      'prijs_cent', prijs_cent, 'btw_bp', btw_bp, 'korting_bp', korting_bp, 'voorwaarden', voorwaarden, 'soort', soort,
      'meegeteld', json(CASE meegeteld WHEN 1 THEN 'true' ELSE 'false' END), 'waarom_niet', waarom_niet) ORDER BY volgorde, id)
    FROM posten WHERE document_id = d.id)),
  'totalen', json((SELECT json_group_array(json_object('pagina', pagina, 'label', label, 'gedrukt_cent', gedrukt_cent) ORDER BY id)
    FROM totalen WHERE document_id = d.id)),
  'vordering', json((SELECT json_object('project', p.code, 'nummer', v.nummer, 'datum', v.datum, 'fase', v.fase,
      'regels', json((SELECT json_group_array(json_object('pagina', r.pagina, 'nummer', r.nummer, 'tekst', r.tekst, 'aandeel_bp', r.aandeel_bp,
        'bedrag_cent', r.bedrag_cent, 'btw_bp', r.btw_bp) ORDER BY r.volgorde, r.id) FROM vorderingsregels r WHERE r.vordering_id = v.id)))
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
