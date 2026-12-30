# Tests EXP-23 (TASK-110.17, EXP-12, EXP-16, EXP-18): the question page vragen.html of a Project, written from the database by the verb
# vragen-schrijven (open questions of vragen -Project plus open Vermoedens, sections by size, the top 20 by amount, the rest as one count
# line, the parts Niet nagekeken and Beantwoord), and the verb vragen-lezen that reads the answers back (the text block of the page, or plain
# lines such as "F42 ja") with one mapping per kind of question. An unknown key or odd text is reported, never guessed; weet niet stays open;
# an answer is never taken twice. Every value is made up; no dossier data. Windows PowerShell 5.1 compatible; ASCII only.
param([string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1'))
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) { "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3"; exit 1 }
Add-Type -Namespace TestVragen -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestVragen.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('vragen-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
[void][IO.Directory]::CreateDirectory($w)
function Invoke-Ps([string]$file, [string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + ($_ -replace '"', '\"') + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$file`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode }
}
function Invoke-Werkmap([string]$verb, [string[]]$rest = @()) { return Invoke-Ps $Script (@($verb, '-Werkmap', $w) + $rest) }
function Show([hashtable]$r) { return "code=$($r.code) out=$($r.out) err=$($r.err)" }
$db = Join-Path $w 'assistent.db'
function Invoke-Db([string]$sql) { return (($sql | & $env:ASSISTENT_SQLITE3 -batch $db) -join "`n").Trim() }
$n = 0
function Save-Lezing([string]$json) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' @('-Bestand', $path)
}
function Read-Page([string]$path) { if ([IO.File]::Exists($path)) { return [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) } else { return '' } }
function Get-Cards([string]$html) { return @([regex]::Matches($html, '<article class="q ')).Count }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Vragena', '-Code', 'TS17-A'))
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Vragenb', '-Code', 'TS17-B'))
$fpO = 'a7' * 32; $fpV = 'b7' * 32; $fpB = 'c7' * 32
foreach ($fp in @($fpO, $fpV)) { [void](Invoke-Werkmap 'document' @('-Project', 'TS17-A', '-Vingerafdruk', $fp, '-Kopie', "Documenten\$($fp.Substring(0, 4)).pdf", '-Datum', '2026-01-10')) }
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-B', '-Vingerafdruk', $fpB, '-Kopie', "Documenten\$($fpB.Substring(0, 4)).pdf", '-Datum', '2026-01-10'))
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpO`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Sloopwerk`", `"prijs_cent`": 100000, `"btw_bp`": 600 } ] }"
Test-That 'setup: the Offerte with a Post is stored' ($r.code -eq 0) (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV`", `"vordering`": { `"project`": `"TS17-A`", `"nummer`": 1, `"datum`": `"2026-03-01`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"7.1`", `"tekst`": `"Sloop dak`", `"aandeel_bp`": 5000, `"bedrag_cent`": 50000, `"btw_bp`": 600 } ] } }"
Test-That 'setup: the Vordering with one line is stored' ($r.code -eq 0) (Show $r)
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpB`", `"posten`": [ { `"pagina`": 1, `"nummer`": `"1.1`", `"tekst`": `"Ander werk`", `"prijs_cent`": 5000, `"btw_bp`": 600 } ] }"
$docO = Invoke-Db "SELECT id FROM documenten WHERE vingerafdruk = '$fpO';"
$docV = Invoke-Db "SELECT id FROM documenten WHERE vingerafdruk = '$fpV';"
$docB = Invoke-Db "SELECT id FROM documenten WHERE vingerafdruk = '$fpB';"
$postId = Invoke-Db "SELECT id FROM posten WHERE tekst = 'Sloopwerk';"
$regelId = Invoke-Db "SELECT id FROM vorderingsregels;"

# The questions of Project A: two Vermoedens (via the verb fout), two questions of the level vraag, two of the Expert, a koppeling, a correctie.
function Add-Vermoeden([string]$wat, [string]$bedrag, [string]$vraag) {
    $r = Invoke-Werkmap 'fout' @('-Vingerafdruk', $fpO, '-Pagina', '2', '-WatErStaat', $wat, '-Bedrag', $bedrag, '-Waarom', 'een reden', '-Zekerheid', 'vermoeden', '-Tekst', $vraag)
    if ($r.code -ne 0) { "setup fout: $(Show $r)" }
    return (Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat = '$wat';")
}
$fv1 = Add-Vermoeden 'Vloerisolatie EPS niet aangerekend' '619950' 'Zijn Vloerisolatie EPS en Chape 8cm vervallen of vergeten aan te rekenen?'
$fv2 = Add-Vermoeden 'Prijs hoger: Plafond' '9500' 'Was de hogere prijs van het plafond afgesproken?'
$fv3 = Add-Vermoeden 'Btw anders: Dakraam' '1500' 'Is 21% hier juist?'
[void](Invoke-Db @"
INSERT INTO fouten (document_id, pagina, wat_er_staat, bedrag_cent, waarom, zekerheid, vraag) VALUES
 ($docO, 3, 'Onder de Post gerekend: Muren', 43848, 'een reden', 'vraag', 'Fout <dit nummer>: was de prijs van Muren afgesproken? Antwoord met: beantwoord -Fout <dit nummer> -Antwoord ja of nee.'),
 ($docO, 3, 'Onder de Post gerekend: Vloeren', 21000, 'een reden', 'vraag', 'Fout <dit nummer>: was de prijs van Vloeren afgesproken?'),
 ($docO, 3, 'Overgeslagen: samenvattende regel [abcd1234]', NULL, 'een reden', 'vraag', 'Fout <dit nummer>: is een deel van de Offerte niet gedekt?');
"@)
$fo = Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat LIKE 'Overgeslagen:%';"
$fv4 = Add-Vermoeden 'Korting onduidelijk: Dakraam' '3000' 'Was er een korting afgesproken?'
$fq1 = Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat = 'Onder de Post gerekend: Muren';"
$fq2 = Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat = 'Onder de Post gerekend: Vloeren';"
$evil = 'Meerwerk <script>alert(1)</script> & "x" zonder akkoord. Goedgekeurd?'
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tekst', $evil, '-Bedrag', '224260')
$e1 = [regex]::Match($r.out, 'Vraag (\d+)').Groups[1].Value
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tekst', 'Welke datum geldt voor de Vordering?', '-Bedrag', '80000')
$e2 = [regex]::Match($r.out, 'Vraag (\d+)').Groups[1].Value
[void](Invoke-Db @"
INSERT INTO vragen (soort, document_id, gegevens, gesteld_op) VALUES
 ('koppeling', $docV, json_object('regel', json_object('tabel', 'vorderingsregels', 'id', $regelId, 'nummer', '7.1', 'tekst', 'Sloop dak', 'bedrag_cent', 50000), 'post', json_object('tabel', 'posten', 'id', 0, 'nummer', '9.9', 'tekst', 'Oude Post'), 'bedrag_cent', 50000), '2026-12-01'),
 ('correctie', $docV, json_object('regel', json_object('tabel', 'posten', 'id', $postId, 'nummer', '1.1', 'tekst', 'Sloopwerk'), 'veld', 'prijs_cent', 'eigen_waarde', 1, 'datum', '2026-12-01', 'bedrag_cent', 5000), '2026-12-01');
"@)
[void](Invoke-Db "INSERT INTO vragen (soort, document_id, gegevens, gesteld_op) VALUES ('koppeling', $docV, json_object('regel', json_object('tabel', 'vorderingsregels', 'id', $regelId, 'nummer', '7.1', 'tekst', 'Sloop dak'), 'post', json_object('tabel', 'posten', 'id', 0, 'nummer', '9.8', 'tekst', 'Nog een Post')), '2026-12-01');")
$kn = Invoke-Db "SELECT max(id) FROM vragen WHERE soort = 'koppeling';"
$kv = Invoke-Db "SELECT min(id) FROM vragen WHERE soort = 'koppeling';"
$cv = Invoke-Db "SELECT id FROM vragen WHERE soort = 'correctie';"
Test-That 'setup: ids of all questions found' (@($fv1, $fv2, $fv3, $fv4, $fo, $fq1, $fq2, $e1, $e2, $kv, $kn, $cv | Where-Object { -not $_ }).Count -eq 0) "fv=$fv1,$fv2,$fv3 fq=$fq1,$fq2 e=$e1,$e2 k=$kv c=$cv"


# ---- vragen-schrijven
$r = Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-A')
$page = ([regex]::Match($r.out, "'([^']+vragen\.html)'")).Groups[1].Value
$html = Read-Page $page
$cardsA = 12
Test-That 'EXP-23 vragen-schrijven writes vragen.html in the project folder' ($r.code -eq 0 -and $page -and $page.StartsWith($w + '\') -and $html.Length -gt 1000) (Show $r)
Test-That 'EXP-23 the page has one card per open point with its number F<id> or V<id> (a Vermoeden, a level vraag, a skip question, an Expert question, a koppeling, a correctie)' (
    (Get-Cards $html) -eq $cardsA -and $html -match "data-key=`"F$fv1`"" -and $html -match "data-key=`"F$fq1`"" -and $html -match "data-key=`"F$fo`"" -and $html -match "data-key=`"V$e1`"" -and $html -match "data-key=`"V$kv`"" -and $html -match "data-key=`"V$cv`"") "cards=$(Get-Cards $html)"
Test-That 'EXP-23 sections by size, in Dutch, the biggest amount first; amounts in Dutch notation' (
    $html -match 'Boven 1\.000 euro' -and $html -match '100 tot 1\.000 euro' -and $html -match 'Onder 100 euro' -and $html.IndexOf('6.199,50') -ge 0 -and
    $html.IndexOf("data-key=`"F$fv1`"") -lt $html.IndexOf("data-key=`"V$e1`"") -and $html.IndexOf("data-key=`"V$e1`"") -lt $html.IndexOf("data-key=`"F$fq1`""))
Test-That 'EXP-23 a point with no amount (a skip question, a koppeling) is shown in its own short part, "Zonder bedrag", after the others' (
    $html -match 'Zonder bedrag' -and $html.IndexOf("data-key=`"F$fo`"") -gt $html.IndexOf("data-key=`"F$fv3`"") -and $html.IndexOf("data-key=`"V$kn`"") -gt $html.IndexOf('>Zonder bedrag<'))
Test-That 'EXP-23 the card holds the question, not the how-to-answer sentence for Claude' ($html -match 'was de prijs van Muren afgesproken' -and $html -notmatch 'Antwoord met' -and $html -notmatch 'beantwoord -Fout')
Test-That 'EXP-23 per point the buttons Ja, Nee, Weet niet and a text field; one button Kopieer antwoorden' (
    @([regex]::Matches($html, 'data-w="ja"')).Count -eq $cardsA -and @([regex]::Matches($html, 'data-w="nee"')).Count -eq $cardsA -and @([regex]::Matches($html, 'data-w="weet niet"')).Count -eq $cardsA -and
    @([regex]::Matches($html, '<textarea')).Count -ge $cardsA -and @([regex]::Matches($html, 'Kopieer antwoorden')).Count -ge 1 -and $html -match 'navigator\.clipboard\.writeText')
Test-That 'EXP-23 a fallback selects the text in a box when the clipboard is refused' ($html -match 'id="blok"' -and $html -match '\.select\(\)')
Test-That 'EXP-23 document text is HTML-escaped: a script tag and quotes in a question never become markup' (
    $html -match '&lt;script&gt;alert\(1\)&lt;/script&gt;' -and $html -notmatch '<script>alert' -and $html -match '&amp; &quot;x&quot;' -and $html -notmatch 'alert\(1\)</script>')
$urls = @([regex]::Matches($html, 'https?://[^"''\s)]+') | ForEach-Object { $_.Value } | Where-Object { $_ -notmatch '^https://fonts\.(googleapis|gstatic)\.com' })
Test-That 'EXP-23 no external URL except Google Fonts, and a fallback font stack' ($urls.Count -eq 0 -and $html -match 'fonts\.googleapis\.com' -and $html -match 'system-ui') ($urls -join ', ')
Test-That 'EXP-23 the page has the parts Niet nagekeken and Beantwoord, and a stand mark' ($html -match '>Niet nagekeken<' -and $html -match '>Beantwoord<' -and $html -match 'data-stand="[0-9a-f]{8}"' -and $html -match 'niet afgesloten|niet gelezen')
Test-That 'EXP-23 the page is written through a temp file: no temp file stays' (@(Get-ChildItem -LiteralPath ([IO.Path]::GetDirectoryName($page)) -Filter '*.tmp' -Force).Count -eq 0)
$again = Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-A')
Test-That 'EXP-23 a second write over the first page works and gives the same cards' ($again.code -eq 0 -and (Get-Cards (Read-Page $page)) -eq $cardsA) (Show $again)

# ---- the top 20 rule
$vals = (1..25 | ForEach-Object { "('expert', $docB, json_object('vraag', 'Vraag nummer $_ over de prijs?', 'tabel', NULL, 'rij', NULL, 'bedrag_cent', $(10000 + $_ * 1000)), '2026-12-01')" }) -join ', '
[void](Invoke-Db "INSERT INTO vragen (soort, document_id, gegevens, gesteld_op) VALUES $vals, ('expert', $docB, json_object('vraag', 'Vraag zonder bedrag over de naam?', 'tabel', NULL, 'rij', NULL, 'bedrag_cent', NULL), '2026-12-01');")
$r = Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-B')
$pageB = ([regex]::Match($r.out, "'([^']+vragen\.html)'")).Groups[1].Value
$htmlB = Read-Page $pageB
Test-That 'EXP-23 AC3 25 questions with an amount: the 20 biggest by amount are shown, the rest as one count line with its sum' (
    $r.code -eq 0 -and $htmlB -match 'Nog 5 vragen' -and $htmlB -match 'samen 650,00' -and $htmlB -match '35\.000|350,00' -and
    $htmlB -match 'Vraag nummer 25 ' -and $htmlB -match 'Vraag nummer 6 ' -and $htmlB -notmatch 'Vraag nummer 5 ' -and $htmlB -notmatch 'Vraag nummer 1 ' -and @([regex]::Matches($htmlB, 'Nog \d+ vragen')).Count -eq 1) "cards=$(Get-Cards $htmlB)"
Test-That 'EXP-23 the question with no amount is never hidden by the top 20: 20 cards with an amount plus 1 without' ((Get-Cards $htmlB) -eq 21 -and $htmlB -match 'Vraag zonder bedrag')
Test-That 'EXP-23 AC3 the totals of the size sections still count all 26 questions' ($htmlB -match '26 open vragen') ''
$r = Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-B', '-Alle')
Test-That 'EXP-23 AC3 -Alle (toon alle) shows every question and no count line' ((Get-Cards (Read-Page $pageB)) -eq 26 -and (Read-Page $pageB) -notmatch 'Nog \d+ vragen') (Show $r)
$r = Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-ONBEKEND')
Test-That 'EXP-23 an unknown Project is refused in one line' ($r.code -ne 0 -and $r.out -match 'Niet gedaan') (Show $r)
# One point only: Windows PowerShell 5.1 unrolls a one-item list; -Alle must still work.
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Vragenc', '-Code', 'TS17-C'))
[void](Invoke-Werkmap 'document' @('-Project', 'TS17-C', '-Vingerafdruk', ('d7' * 32), '-Kopie', 'Documenten\d7d7.pdf', '-Datum', '2026-01-10'))
$docC = Invoke-Db "SELECT id FROM documenten WHERE vingerafdruk = '$('d7' * 32)';"
[void](Invoke-Db "INSERT INTO vragen (soort, document_id, gegevens, gesteld_op) VALUES ('expert', $docC, json_object('vraag', 'Enige vraag over de prijs?', 'tabel', NULL, 'rij', NULL, 'bedrag_cent', 5000), '2026-12-01');")
$r = Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-C', '-Alle')
$pageC = ([regex]::Match($r.out, "'([^']+vragen\.html)'")).Groups[1].Value
Test-That 'EXP-23 -Alle with exactly one open point works and shows its card' ($r.code -eq 0 -and (Get-Cards (Read-Page $pageC)) -eq 1 -and $r.out -match '1 open vragen, 1 getoond') (Show $r)

# ---- vragen-lezen: one mapping per kind
function Read-Antwoorden([string]$code, [string]$text) { return Invoke-Werkmap 'vragen-lezen' @('-Project', $code, '-Tekst', $text) }
# A nee with a Post name is no link: it goes to Claude, the line stays unlinked and the question open (read first, before the real link).
$r = Read-Antwoorden 'TS17-A' "V$kn nee | post 1.1"
$knq = Invoke-Db "SELECT coalesce(antwoord, 'open') || '|' || coalesce((SELECT post_id FROM vorderingsregels WHERE id = $regelId), 'geen') FROM vragen WHERE id = $kn;"
Test-That 'EXP-23 a koppeling answered nee (with a Post name) is never linked: it goes to Claude, nothing changes' ($knq -eq 'open|geen' -and $r.out -match "Voor Claude: V$kn" -and $r.out -match '1 voor Claude') "$knq / $($r.out)"
$r = Read-Antwoorden 'TS17-A' "V$kn niet post 1.1"
$knq2 = Invoke-Db "SELECT coalesce(antwoord, 'open') || '|' || coalesce((SELECT post_id FROM vorderingsregels WHERE id = $regelId), 'geen') FROM vragen WHERE id = $kn;"
Test-That 'EXP-23 a koppeling is linked only when the whole answer is "post N" or "ja post N": "niet post 1.1" goes to Claude' ($knq2 -eq 'open|geen' -and $r.out -match "Voor Claude: V$kn") "$knq2 / $($r.out)"
# A ja on a skip question ("Overgeslagen") would become a Zeker Fout with no amount: it goes to Claude, with the kind named.
$r = Read-Antwoorden 'TS17-A' "F$fo ja | de achterkant ontbreekt"
$foq = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '-') || '|' || coalesce(afhandeling, '-') FROM fouten WHERE id = $fo;"
Test-That 'EXP-23 a ja on an Overgeslagen question goes to Claude with the kind named, nothing is stored, no Zekere Fout' ($foq -eq 'vraag|-|-' -and $r.out -match "Voor Claude: F$fo" -and $r.out -match 'Overgeslagen' -and $r.out -match 'eigen bedrag') "$foq / $($r.out)"
$r = Read-Antwoorden 'TS17-A' "F$fv4 ja | met 5% korting"
$f6 = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '-') FROM fouten WHERE id = $fv4;"
Test-That 'EXP-23 a Vermoeden + ja with text goes to Claude with the question text, nothing changes' ($f6 -eq 'vermoeden|-' -and $r.out -match "Voor Claude: F$fv4" -and $r.out -match 'De vraag: Was er een korting afgesproken') "$f6 / $($r.out)"
$block = "Antwoorden TS17-A stand 0badc0de`nF$fv1 ja`nF$fv2 nee | was afgesproken`nF$fq1 nee`nF$fq2 ja | klopt`nV$e1 weet niet`nV$e2 | de datum van de offerte geldt`nV$kv post 1.1`nV$cv ja`nF$fv3 het is een 6% werk`nF99999 ja`nhallo wereld"
$r = Read-Antwoorden 'TS17-A' $block
$o = $r.out
Test-That 'EXP-23 AC1 vragen-lezen runs and reports its counts' ($r.code -eq 0 -and $o -match 'Gelezen:') (Show $r)
$f1 = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '') FROM fouten WHERE id = $fv1;"
Test-That 'EXP-23 AC1 Vermoeden + plain ja: bevestig, the Fout is Zeker with his answer kept' ($f1 -eq 'zeker|ja') $f1
$f2 = Invoke-Db "SELECT zekerheid || '|' || coalesce(afhandeling, '') || '|' || coalesce(antwoord, '') FROM fouten WHERE id = $fv2;"
Test-That 'EXP-23 AC1 Vermoeden + nee: afhandeling by the user, no Zekere Fout' ($f2 -eq 'vermoeden|Antwoord van de gebruiker: nee: was afgesproken|') $f2
$f3 = Invoke-Db "SELECT zekerheid || '|' || coalesce(afhandeling, '') || '|' || coalesce(antwoord, '') FROM fouten WHERE id = $fq1;"
Test-That 'EXP-23 AC1 Vraag (level vraag) + nee: closed with his answer' ($f3 -eq 'vraag|Antwoord van de gebruiker: nee|') $f3
$f4 = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '') FROM fouten WHERE id = $fq2;"
Test-That 'EXP-23 AC1 Vraag (level vraag) + ja: Zeker, his answer kept' ($f4 -eq 'zeker|ja: klopt') $f4
$q1 = Invoke-Db "SELECT coalesce(antwoord, 'open') FROM vragen WHERE id = $e1;"
Test-That 'EXP-23 AC1 weet niet: nothing changes, the question stays open' ($q1 -eq 'open' -and $o -match 'weet niet') "$q1 / $o"
$q2 = Invoke-Db "SELECT coalesce(antwoord, 'open') FROM vragen WHERE id = $e2;"
Test-That 'EXP-23 AC1 an Expert question + free text goes to Claude with the question text, nothing changes' ($q2 -eq 'open' -and $o -match "Voor Claude: V$e2" -and $o -match 'De vraag: Welke datum geldt') "$q2 / $o"
$kq = Invoke-Db "SELECT coalesce(antwoord, 'open') || '|' || coalesce((SELECT post_id FROM vorderingsregels WHERE id = $regelId), 'geen') FROM vragen WHERE id = $kv;"
Test-That 'EXP-23 AC1 a koppeling + "post 1.1": koppel by the user, then beantwoord' ($kq -eq "post 1.1|$postId") $kq
$cq = Invoke-Db "SELECT coalesce(antwoord, 'open') FROM vragen WHERE id = $cv;"
Test-That 'EXP-23 AC1 a correctie needs a row: it is handed to Claude, not answered, and named' ($cq -eq 'open' -and $o -match "Voor Claude: V$cv") "$cq / $o"
$f5 = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '-') || '|' || coalesce(afhandeling, '-') FROM fouten WHERE id = $fv3;"
Test-That 'EXP-23 AC1 a Vermoeden + free text (no ja or nee): handed to Claude, nothing changed' ($f5 -eq 'vermoeden|-|-' -and $o -match "Voor Claude: F$fv3") "$f5 / $o"
Test-That 'EXP-23 AC1 an unknown key and an odd line are reported and change nothing' ($o -match 'F99999' -and $o -match 'onbekend' -and $o -match 'hallo wereld' -and $o -match 'niet begrepen') $o
Test-That 'EXP-23 the summary line counts what happened (5 done, 1 open, 3 for Claude, 2 not understood)' ($o -match '5 verwerkt' -and $o -match '1 blijft open' -and $o -match '3 voor Claude' -and $o -match '2 niet') $o
Test-That 'EXP-23 what was stored is printed before the page note (the order of the lines)' ($o.IndexOf('verwerkt (ja)') -ge 0 -and $o.IndexOf('Vragen geschreven') -gt $o.IndexOf('verwerkt (ja)')) $o

# ---- no answer twice, and an answer from an older page is never lost
$r = Read-Antwoorden 'TS17-A' "F$fv1 nee | toch niet`nF$fq1 ja"
$f1b = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '') FROM fouten WHERE id = $fv1;"
$f3b = Invoke-Db "SELECT zekerheid || '|' || coalesce(afhandeling, '') FROM fouten WHERE id = $fq1;"
Test-That 'EXP-23 AC1 an answer is never taken twice: the second answer is refused and reported, the first stays' ($f1b -eq 'zeker|ja' -and $f3b -eq 'vraag|Antwoord van de gebruiker: nee' -and $r.out -match 'al beantwoord' -and $r.out -match '0 verwerkt') "$f1b / $f3b / $($r.out)"
$r = Read-Antwoorden 'TS17-A' "F$fv3 ja`nF$fv3 nee"
$f5b = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, '-') FROM fouten WHERE id = $fv3;"
Test-That 'EXP-23 a point twice in one block: the first line counts, the second is reported' ($f5b -eq 'zeker|ja' -and $r.out -match 'twee keer') "$f5b / $($r.out)"
# AC2: the page was made (stand S1), the user typed answers on it; meanwhile a new question arrived and the page was written again (stand S2).
[void](Invoke-Db "INSERT INTO fouten (document_id, pagina, wat_er_staat, bedrag_cent, waarom, zekerheid, vraag) VALUES ($docO, 4, 'Onder de Post gerekend: Daken', 7777, 'een reden', 'vraag', 'Fout <dit nummer>: was de prijs van Daken afgesproken?'), ($docO, 4, 'Onder de Post gerekend: Gevels', 6666, 'een reden', 'vraag', 'Fout <dit nummer>: was de prijs van Gevels afgesproken?');")
$fq3 = Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat = 'Onder de Post gerekend: Daken';"
$fq4 = Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat = 'Onder de Post gerekend: Gevels';"
$r = Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-A')
$s1 = [regex]::Match((Read-Page $page), 'data-stand="([0-9a-f]{8})"').Groups[1].Value
$r = Invoke-Werkmap 'vraag' @('-Vingerafdruk', $fpV, '-Tekst', 'Een nieuwe vraag na de pagina?', '-Bedrag', '12300')
$e3 = [regex]::Match($r.out, 'Vraag (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'vragen-schrijven' @('-Project', 'TS17-A'))
$s2 = [regex]::Match((Read-Page $page), 'data-stand="([0-9a-f]{8})"').Groups[1].Value
$r = Read-Antwoorden 'TS17-A' "Antwoorden TS17-A stand $s1`nF$fq3 ja | akkoord gegeven"
$q3b = Invoke-Db "SELECT zekerheid || '|' || coalesce(antwoord, 'open') FROM fouten WHERE id = $fq3;"
Test-That 'EXP-23 AC2 an answer typed on an older page (another stand) is still read: an edit between page and rewrite is never lost' ($s1 -ne $s2 -and $q3b -eq 'zeker|ja: akkoord gegeven') "$s1 $s2 $q3b $($r.out)"
$newPage = Read-Page $page
Test-That 'EXP-23 AC2 the rewritten page keeps the new question, drops the answered ones, and lists the answers under Beantwoord' (
    $newPage -match "data-key=`"V$e3`"" -and $newPage -notmatch "data-key=`"F$fq3`"" -and $newPage -notmatch "data-key=`"F$fv1`"" -and $newPage -match 'ja: akkoord gegeven' -and $newPage -match 'Antwoord|&quot;ja&quot;')
Test-That 'EXP-23 the page restores typed answers after a rewrite (localStorage, by key) so a rewrite loses nothing' ($newPage -match 'localStorage' -and $newPage -match 'getItem' -and $newPage -match 'setItem')

# ---- a block from a file, and the ways to be refused
$blockFile = Join-Path $w 'antwoorden.txt'
[IO.File]::WriteAllText($blockFile, "Antwoorden TS17-A stand $s2`nF$fq4 nee | niet nodig`n", (New-Object Text.UTF8Encoding $false))
$r = Invoke-Werkmap 'vragen-lezen' @('-Project', 'TS17-A', '-Bestand', $blockFile)
Test-That 'EXP-23 a block can be read from a file (-Bestand) inside the work folder' ((Invoke-Db "SELECT afhandeling FROM fouten WHERE id = $fq4;") -eq 'Antwoord van de gebruiker: nee: niet nodig') (Show $r)
$r = Invoke-Werkmap 'vragen-lezen' @('-Project', 'TS17-A', '-Bestand', (Join-Path $base 'buiten.txt'))
Test-That 'EXP-23 a file outside the work folder is refused' ($r.code -ne 0 -and $r.out -match 'Niet gedaan') (Show $r)
$r = Invoke-Werkmap 'vragen-lezen' @('-Project', 'TS17-A')
Test-That 'EXP-23 no text and no file: refused with a Dutch line' ($r.code -ne 0 -and $r.out -match 'Niet gedaan') (Show $r)
Test-That 'EXP-23 a point of another Project is refused: the question of Project B is not answered from Project A' ((Read-Antwoorden 'TS17-A' "V$((Invoke-Db "SELECT min(id) FROM vragen WHERE document_id = $docB;")) ja").out -match 'ander Project' -and (Invoke-Db "SELECT count(*) FROM vragen WHERE document_id = $docB AND antwoord IS NOT NULL;") -eq '0')
$r = Read-Antwoorden 'TS17-A' "F$fq2 weet niet"
Test-That 'EXP-23 a plain chat line on a question that is already answered says so' ($r.out -match 'al beantwoord|gesloten') (Show $r)
[void](Invoke-Db "INSERT INTO fouten (document_id, pagina, wat_er_staat, bedrag_cent, waarom, zekerheid, vraag) VALUES ($docB, 4, 'Onder de Post gerekend: Tuin', 5555, 'een reden', 'vraag', 'Fout <dit nummer>: was de prijs afgesproken?');")
$fb = Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat = 'Onder de Post gerekend: Tuin';"
Test-That 'EXP-23 plain chat lines such as "F<id> ja" are read (no header needed)' ((Read-Antwoorden 'TS17-B' "F$fb ja").out -match '1 verwerkt')

Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
if ($fail -gt 0) { "`n$fail FAILED"; exit 1 } else { "`nall passed" }
