# Tests EXP-18 and EXP-19 (TASK-60): a re-read that changes a kept line (VAT, discount, share, meegeteld, soort) or the Vordering
# (project, number, date) raises one Herlezing Vermoeden; a row closes only through the line it was raised on (twin lines),
# and a dropped line closes only when the new reading holds more such lines than the stored one. Nagekeken refuses while open.
# Made-up data only. Windows PowerShell 5.1 compatible; ASCII only.
param(
    [string]$Script = (Join-Path $PSScriptRoot '..\plugins\assistent-expertise\scripts\assistent.ps1')
)
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
if (-not $env:ASSISTENT_SQLITE3) { $env:ASSISTENT_SQLITE3 = Join-Path $env:USERPROFILE 'renovatie-proef\testdata\tools\sqlite3.exe' }
if (-not [IO.File]::Exists($env:ASSISTENT_SQLITE3)) { "FAIL  sqlite3.exe not found: set ASSISTENT_SQLITE3"; exit 1 }
Add-Type -Namespace TestHerlezing -Name Paths -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
public static extern uint GetLongPathName(string shortPath, System.Text.StringBuilder longPath, uint size);
'@
$longTemp = New-Object Text.StringBuilder 1024
[void][TestHerlezing.Paths]::GetLongPathName([IO.Path]::GetTempPath(), $longTemp, 1024)
$base = Join-Path $longTemp.ToString() ('herlezing-test-' + [guid]::NewGuid().ToString('N'))
$w = Join-Path $base 'werkmap'
[void][IO.Directory]::CreateDirectory($w)
function Invoke-Ps([string]$file, [string[]]$arguments) {
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $psi = New-Object Diagnostics.ProcessStartInfo 'powershell', "-NoProfile -ExecutionPolicy Bypass -File `"$file`" $quoted"
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEnd(); $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
    return @{ out = $out; err = $err; code = $p.ExitCode }
}
function Invoke-Werkmap([string]$verb, [string[]]$rest = @()) { return Invoke-Ps $Script (@($verb, '-Werkmap', $w) + $rest) }
function Show([hashtable]$r) { $t = "code=$($r.code) out=$($r.out) err=$($r.err)"; return $t.Substring(0, [Math]::Min(900, $t.Length)) }
$n = 0
function Save-Lezing([string]$json, [string[]]$extra = @()) {
    $script:n++
    $path = Join-Path $base "lezing-$($script:n).json"
    [IO.File]::WriteAllText($path, $json, (New-Object Text.UTF8Encoding $false))
    return Invoke-Werkmap 'opslaan' (@('-Bestand', $path) + $extra)
}
$db = Join-Path $w 'assistent.db'
function Invoke-Db([string]$sql) { return ($sql | & $env:ASSISTENT_SQLITE3 -batch $db) }

[void](Invoke-Werkmap 'aanmaken')
$k = [regex]::Match((Invoke-Werkmap 'klant' @('-Naam', 'Testklant')).out, 'Klant (\d+)').Groups[1].Value
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Herlezing', '-Code', 'TS60-HER'))
[void](Invoke-Werkmap 'project' @('-Klant', $k, '-Naam', 'Tweede', '-Code', 'TS60-TWE'))
$docNr = 0
function New-Doc { $script:docNr++; $fp = ('{0:x2}' -f (0x10 + $script:docNr)) * 32; [void](Invoke-Werkmap 'document' @('-Project', 'TS60-HER', '-Vingerafdruk', $fp, '-Kopie', "Documenten\d$($script:docNr).pdf", '-Datum', '2026-01-15')); return $fp }
# One line as JSON: number, text, amount, VAT, then free extra fields (", ...").
function Ln([string]$nr, [string]$tekst, [int]$bedrag, [string]$btw = '600', [string]$extra = '') { return "{ `"pagina`": 1, `"nummer`": `"$nr`", `"tekst`": `"$tekst`", `"prijs_cent`": $bedrag, `"btw_bp`": $btw$extra }" }
function Lez([string]$fp, [string[]]$lines) { return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($lines -join ', ') ] }" }
function Get-Her([string]$fp, [string]$like = 'Herlezing:%') { return @((Invoke-Db "SELECT wat_er_staat FROM fouten WHERE wat_er_staat LIKE '$like' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp') ORDER BY id;") -split "`r?`n" | Where-Object { $_ }) }
function Get-HerOpen([string]$fp) { return [int](Invoke-Db "SELECT count(*) FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp');") }
function Close-Rows([string]$fp) { foreach ($row in @((Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp');") -split "`r?`n" | Where-Object { $_ })) { [void](Invoke-Werkmap 'afhandeling' @('-Fout', $row, '-Afhandeling', 'ok', '-Door', 'gebruiker')) } }
$A = Ln '9.1' 'Dakwerk' 50000 '2100'

# ---- a changed VAT, discount, meegeteld on a kept line
$fp = New-Doc
$r = Save-Lezing (Lez $fp @($A, (Ln '9.2' 'Schilderwerk' 20000)))
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp)
Test-That 'setup: a Document with two lines is stored and closes' ($r.code -eq 0) (Show $r)
$r = Save-Lezing (Lez $fp @($A, (Ln '9.2' 'Schilderwerk' 20000)))
Test-That 'TASK-60 EXP-18 an unchanged re-read raises nothing' ($r.code -eq 0 -and (Get-HerOpen $fp) -eq 0) (Show $r)
$r = Save-Lezing (Lez $fp @((Ln '9.1' 'Dakwerk' 50000 '600'), (Ln '9.2' 'Schilderwerk' 20000)))
$wz = @(Get-Her $fp)
Test-That 'TASK-60 EXP-18 a re-read that changes the VAT of a kept line is one Vermoeden with the old and the new value; the other line raises none' ($r.code -eq 0 -and $wz.Count -eq 1 -and $wz[0] -eq 'Herlezing: regel gewijzigd (oud btw 21,00%, korting geen, meegeteld ja, soort offerte; nu btw 6,00%): 9.1 Dakwerk') ($wz -join "`n")
$fout = (Invoke-Db "SELECT zekerheid || '|' || pagina || '|' || bedrag_cent FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp');").Trim()
Test-That 'TASK-60 EXP-18 it is a Vermoeden with the page and the amount of the line' ($fout -eq 'vermoeden|1|50000') $fout
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp)
Test-That 'TASK-60 EXP-19 nagekeken refuses while it is open and names the change' ($r.code -ne 0 -and $r.out -match 'niet af te sluiten' -and $r.out -match 'Dakwerk' -and $r.out -match 'btw 6,00%') (Show $r)
$fid = (Invoke-Db "SELECT id FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp');").Trim()
$r = Invoke-Werkmap 'bevestig' @('-Fout', $fid, '-Antwoord', 'ja')
Test-That 'TASK-60 EXP-18 bevestig is refused on it' ($r.code -ne 0 -and $r.out -match 'Niet gedaan') (Show $r)
$r = Save-Lezing (Lez $fp @($A, (Ln '9.2' 'Schilderwerk' 20000)))
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp)
Test-That 'TASK-60 EXP-18 EXP-19 a re-read that holds the old VAT again closes the row by itself, raises none for the way back, and the Document closes' ((Get-HerOpen $fp) -eq 0 -and (Get-Her $fp).Count -eq 1 -and $r2.code -eq 0) "open=$(Get-HerOpen $fp) $(Show $r2)"
$r = Save-Lezing (Lez $fp @((Ln '9.1' 'Dakwerk' 50000 '2100' ', "korting_bp": 1000'), (Ln '9.2' 'Schilderwerk' 20000)))
$wz = @(Get-Her $fp | Where-Object { $_ -match 'nu korting 10,00%' })
Test-That 'TASK-60 EXP-18 a changed discount is a Vermoeden with old (geen) and new value' ($wz.Count -eq 1 -and $wz[0] -match 'oud btw 21,00%, korting geen, meegeteld ja, soort offerte; nu korting 10,00%\): 9\.1 Dakwerk$') ((Get-Her $fp) -join "`n")
$r = Save-Lezing (Lez $fp @((Ln '9.1' 'Dakwerk' 50000 '2100' ', "korting_bp": 1000, "meegeteld": false, "waarom_niet": "dubbel met 9.2"'), (Ln '9.2' 'Schilderwerk' 20000)))
$wz = @(Get-Her $fp | Where-Object { $_ -match 'nu meegeteld nee' })
Test-That 'TASK-60 EXP-18 a line that is no longer meegeteld is a Vermoeden that names the reason' ($wz.Count -eq 1 -and $wz[0] -match 'oud btw 21,00%, korting 10,00%, meegeteld ja, soort offerte; nu meegeteld nee \(reden: dubbel met 9\.2\)\): 9\.1 Dakwerk$') ((Get-Her $fp) -join "`n")
$r = Save-Lezing (Lez $fp @((Ln '9.1' 'Dakwerk' 50000 '2100' ', "korting_bp": 1000, "meegeteld": false, "waarom_niet": "andere reden"'), (Ln '9.2' 'Schilderwerk' 20000)))
Test-That 'TASK-60 EXP-18 only a changed reason of a line that stays niet meegeteld raises nothing' ((Get-Her $fp | Where-Object { $_ -match 'andere reden' }).Count -eq 0) ((Get-Her $fp) -join "`n")
Close-Rows $fp
$r = Save-Lezing (Lez $fp @((Ln '9.1' 'Dakwerk' 50000 '2100' ', "korting_bp": 1000'), (Ln '9.2' 'Schilderwerk' 20000)))
$wz = @(Get-Her $fp | Where-Object { $_ -match 'meegeteld nee, soort offerte; nu meegeteld ja' })
Test-That 'TASK-60 EXP-18 a line that counts again is a Vermoeden too' ($wz.Count -eq 1) ((Get-Her $fp) -join "`n")
$r = Save-Lezing (Lez $fp @((Ln '9.1' 'Dakwerk' 50000 '600' ', "meegeteld": false'), (Ln '9.2' 'Schilderwerk' 20000)))
$wz = @(Get-Her $fp | Where-Object { $_ -match 'nu btw 6,00%, korting geen, meegeteld nee \(reden: geen reden opgegeven\)' })
Test-That 'TASK-60 EXP-18 three changes at once are one Vermoeden; no reason is said so' ($wz.Count -eq 1) ((Get-Her $fp) -join "`n")

# ---- twin lines: a row closes only through the line it was raised on (reviewer finding 1)
$fp = New-Doc
$T = Ln '1.1' 'Stelpost' 10000 '2100'
$r = Save-Lezing (Lez $fp @($T, $T))
$r = Save-Lezing (Lez $fp @($T, (Ln '1.1' 'Stelpost' 10000 '600')))
Test-That 'TASK-60 EXP-18 twin lines: the one that changes VAT raises one row' ((Get-HerOpen $fp) -eq 1) ((Get-Her $fp) -join "`n")
$r = Save-Lezing (Lez $fp @($T, (Ln '1.1' 'Stelpost' 10000 '600')))
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp)
Test-That 'TASK-60 EXP-18 EXP-19 twin lines: an identical re-read does not close the row, and nagekeken refuses' ((Get-HerOpen $fp) -eq 1 -and $r2.code -ne 0) "open=$(Get-HerOpen $fp) $(Show $r2)"
$r = Save-Lezing (Lez $fp @($T, $T))
Test-That 'TASK-60 EXP-18 twin lines: the line that goes back to the old VAT closes the row' ((Get-HerOpen $fp) -eq 0) ((Get-Her $fp) -join "`n")
$fp = New-Doc
$M = Ln '2.1' 'Dubbelpost' 10000 '2100' ', "meegeteld": false, "waarom_niet": "dubbel"'
$r = Save-Lezing (Lez $fp @((Ln '2.1' 'Dubbelpost' 10000 '2100'), (Ln '2.1' 'Dubbelpost' 10000 '2100')))
$r = Save-Lezing (Lez $fp @((Ln '2.1' 'Dubbelpost' 10000 '2100'), $M))
$r = Save-Lezing (Lez $fp @((Ln '2.1' 'Dubbelpost' 10000 '2100'), $M))
Test-That 'TASK-60 EXP-18 twin lines: a second line that is no longer meegeteld keeps its row after an identical re-read' ((Get-HerOpen $fp) -eq 1) ((Get-Her $fp) -join "`n")

# ---- a dropped twin line closes only when the new reading holds more such lines (reviewer finding 2)
$fp = New-Doc
$r = Save-Lezing (Lez $fp @($T, $T, (Ln '3.1' 'Rest' 5000)))
$r = Save-Lezing (Lez $fp @($T, (Ln '3.1' 'Rest' 5000)))
$r = Save-Lezing (Lez $fp @($T, (Ln '3.1' 'Rest' 5000)))
Test-That 'TASK-60 EXP-18 a dropped twin line: an identical re-read with one such line leaves the row open' ((Get-HerOpen $fp) -eq 1) ((Get-Her $fp) -join "`n")
$r = Save-Lezing (Lez $fp @($T, $T, (Ln '3.1' 'Rest' 5000)))
Test-That 'TASK-60 EXP-18 a dropped twin line: a re-read that holds both again closes it' ((Get-HerOpen $fp) -eq 0) ((Get-Her $fp) -join "`n")
$fp = New-Doc
$tw = '{ "pagina": 1, "label": "Subtotaal", "gedrukt_cent": 50000 }'
$r = Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($T) ], `"totalen`": [ $tw, $tw ] }" @('-TeltNietOp')
$r = Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($T) ], `"totalen`": [ $tw ] }" @('-TeltNietOp')
$r = Save-Lezing "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($T) ], `"totalen`": [ $tw ] }" @('-TeltNietOp')
Test-That 'TASK-60 EXP-18 a dropped twin total stays open after an identical re-read with one such total' ((Get-HerOpen $fp) -eq 1) ((Get-Her $fp) -join "`n")

# ---- a changed soort
$fp = New-Doc
$r = Save-Lezing (Lez $fp @($T))
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '2100' ', "soort": "minwerk"')))
$wz = @(Get-Her $fp)
Test-That 'TASK-60 EXP-18 a changed soort (offerte to minwerk, the sign flips) is a Vermoeden with old and new soort' ($wz.Count -eq 1 -and $wz[0] -match 'soort offerte; nu soort minwerk\): 1\.1 Stelpost$') ($wz -join "`n")
$r = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp)
Test-That 'TASK-60 EXP-19 nagekeken refuses it' ($r.code -ne 0 -and $r.out -match 'soort') (Show $r)
$fp = New-Doc
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '2100' ', "soort": "meerwerk"')))
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '2100' ', "soort": "minwerk"')))
Test-That 'TASK-60 EXP-18 meerwerk to minwerk is a Vermoeden too' ((Get-HerOpen $fp) -eq 1) ((Get-Her $fp) -join "`n")

# ---- korting NULL and 0 are the same; a line with a changed amount and VAT names both
$fp = New-Doc
$r = Save-Lezing (Lez $fp @($T))
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '2100' ', "korting_bp": 0')))
Test-That 'TASK-60 EXP-18 korting NULL to 0 is no change' ((Get-HerOpen $fp) -eq 0) ((Get-Her $fp) -join "`n")
$fp = New-Doc
$r = Save-Lezing (Lez $fp @($T))
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 15000 '600')))
$ch = @((Invoke-Db "SELECT wat_er_staat || '|' || coalesce(juiste_waarde, '') FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp');") -split "`r?`n" | Where-Object { $_ })
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fp)
Test-That 'TASK-60 EXP-18 a line whose amount and VAT changed names the amount and the VAT' ($ch.Count -eq 1 -and $ch[0] -match 'regel gewijzigd: 1\.1 Stelpost\|150,00; btw oud 21,00%, nu 6,00%' -and $r2.out -match 'btw oud 21,00%, nu 6,00%') "$($ch -join "`n") / $(Show $r2)"

# ---- A, B, C, A leaves no stale row
$fp = New-Doc
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '2100')))
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '600')))
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '1200')))
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '2100')))
Test-That 'TASK-60 EXP-18 a line back at its first values closes every row of the chain' ((Get-HerOpen $fp) -eq 0 -and (Get-Her $fp).Count -eq 2) ((Get-Her $fp) -join "`n")

# ---- a line with a Correctie on the changed field: the question "andere waarde" is enough
$fp = New-Doc
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '2100')))
$rijId = (Invoke-Db "SELECT p.id FROM posten p JOIN documenten d ON d.id = p.document_id WHERE d.vingerafdruk = '$fp';").Trim()
$r = Invoke-Werkmap 'correctie' @('-Tabel', 'posten', '-Rij', $rijId, '-Veld', 'btw_bp', '-Waarde', '900', '-Reden', 'afspraak')
$r = Save-Lezing (Lez $fp @((Ln '1.1' 'Stelpost' 10000 '600')))
$q = [int](Invoke-Db "SELECT count(*) FROM vragen WHERE soort = 'andere waarde' AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fp');")
Test-That 'TASK-60 EXP-18 a changed VAT under a Correctie raises the question andere waarde and no second Vermoeden' ($q -eq 1 -and (Get-HerOpen $fp) -eq 0) "q=$q $((Get-Her $fp) -join "`n")"

# ---- a Vordering line: share and VAT; the Vordering itself: number, project, date
$fpN = New-Doc
function New-VLezing([string]$aandeel, [string]$btw, [string]$nummer = '2', [string]$project = 'TS60-HER', [string]$datum = '2026-03-02') {
    return "{ `"vingerafdruk`": `"$fpN`", `"vordering`": { `"project`": `"$project`", `"nummer`": $nummer, `"datum`": `"$datum`", `"regels`": [ { `"pagina`": 1, `"nummer`": `"8.1`", `"tekst`": `"Daken`", `"aandeel_bp`": $aandeel, `"bedrag_cent`": 30000, `"btw_bp`": $btw } ] } }"
}
$r = Save-Lezing (New-VLezing '5000' '600')
$r = Save-Lezing (New-VLezing '4000' '2100')
$vw = @(Get-Her $fpN)
Test-That 'TASK-60 EXP-18 a Vordering line whose share and VAT changed is one Vermoeden with old and new values' ($vw.Count -eq 1 -and $vw[0] -eq 'Herlezing: regel gewijzigd (oud aandeel 50,00%, btw 6,00%, meegeteld ja; nu aandeel 40,00%, btw 21,00%): 8.1 Daken') ($vw -join "`n")
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpN)
Test-That 'TASK-60 EXP-19 nagekeken refuses the Vordering until it is decided' ($r2.code -ne 0 -and $r2.out -match 'niet af te sluiten') (Show $r2)
$r = Save-Lezing (New-VLezing '5000' '600')
Test-That 'TASK-60 EXP-19 holding the old values again closes it by script, and raises no row for the way back' ((Get-HerOpen $fpN) -eq 0 -and (Get-Her $fpN).Count -eq 1) ((Get-Her $fpN) -join "`n")
$r = Save-Lezing (New-VLezing '5000' '600' '3' 'TS60-TWE' '2026-04-01')
$vw = @(Get-Her $fpN 'Herlezing: vordering gewijzigd (%')
$r2 = Invoke-Werkmap 'nagekeken' @('-Vingerafdruk', $fpN)
Test-That 'TASK-60 EXP-18 a re-read that changes the number, project and date of the Vordering is one Vermoeden with old and new values' ($vw.Count -eq 1 -and $vw[0] -match 'oud project TS60-HER, nummer 2, datum 2026-03-02; nu project TS60-TWE, nummer 3, datum 2026-04-01' -and $r2.code -ne 0 -and $r2.out -match 'vordering gewijzigd') "$($vw -join "`n") / $(Show $r2)"
$r = Save-Lezing (New-VLezing '5000' '600' '3' 'TS60-TWE' '2026-04-01')
Test-That 'TASK-60 EXP-18 the same Vordering again raises nothing new' ((Get-Her $fpN 'Herlezing: vordering gewijzigd (%').Count -eq 1) ((Get-Her $fpN) -join "`n")
$r = Save-Lezing (New-VLezing '5000' '600' '2' 'TS60-HER' '2026-03-02')
Test-That 'TASK-60 EXP-18 EXP-19 the Vordering back at its first values closes the row by script' ((Get-HerOpen $fpN) -eq 0) ((Get-Her $fpN) -join "`n")

# ---- TASK-76 (run t67-r2): a re-read that only regroups (the postgroep of a total, or the group name moved into the text of a line,
# same page and amount) raises nothing; a real gap in the same re-read still does (EXP-18).
function LnG([string]$tekst, [int]$bedrag, [string]$groep) { return "{ `"pagina`": 1, `"postgroep`": `"$groep`", `"tekst`": `"$tekst`", `"prijs_cent`": $bedrag, `"btw_bp`": 600 }" }
function TotG([string]$label, [int]$bedrag, [string]$groep = '') { $g = if ($groep) { ", `"postgroep`": `"$groep`"" } else { '' }; return "{ `"pagina`": 1, `"label`": `"$label`", `"gedrukt_cent`": $bedrag$g }" }
function LezT([string]$fp, [string[]]$lines, [string[]]$totals) { return "{ `"vingerafdruk`": `"$fp`", `"posten`": [ $($lines -join ', ') ], `"totalen`": [ $($totals -join ', ') ] }" }
$fpG = New-Doc
$oldLines = @((LnG 'Schilderwerk - Muren' 120000 'Binnen - Kelder'), (LnG 'Schilderwerk - Plafonds' 150000 'Binnen - Kelder'),
    (LnG 'Deuren' 70000 'Binnen - Kelder'))
$oldTotals = @((TotG 'Kelder' 340000 'Binnen - Kelder'), (TotG 'TOTAAL BINNEN' 340000), (TotG 'Subtotaal' 5000))
$r = Save-Lezing (LezT $fpG $oldLines $oldTotals) @('-TeltNietOp')
Test-That 'setup: TASK-76 a Document with three lines and three printed totals is stored' ($r.code -eq 0) (Show $r)
$regrouped = @((LnG 'Kelder - Schilderwerk - Muren' 120000 'Binnen'), (LnG 'Kelder - Schilderwerk - Plafonds' 150000 'Binnen'),
    (LnG 'Deuren' 70000 'Binnen'))
$r = Save-Lezing (LezT $fpG $regrouped @((TotG 'Kelder' 340000 'Binnen'), (TotG 'TOTAAL BINNEN' 340000 'Binnen'), (TotG 'Subtotaal' 5000))) @('-TeltNietOp')
Test-That 'TASK-76 EXP-18 AC4 a re-read that moves the group name into the line text and gives the totals another postgroep raises no Vermoeden' ($r.code -eq 0 -and (Get-HerOpen $fpG) -eq 0) "$(Show $r) / $((Get-Her $fpG) -join "`n")"
$r = Save-Lezing (LezT $fpG @((LnG 'Kelder - Schilderwerk - Muren' 120000 'Binnen'), (LnG 'Ramen' 70000 'Binnen')) @((TotG 'Kelder' 340000 'Binnen'), (TotG 'TOTAAL BINNEN' 339000 'Binnen'))) @('-TeltNietOp')
$her = @(Get-Her $fpG)
Test-That 'TASK-76 EXP-18 AC6 in the same kind of re-read a dropped line, a line whose text shares nothing (same amount), a total with another amount and a dropped total each stay a Vermoeden' (
    $her.Count -eq 4 -and @($her -match '^Herlezing: regel weg: Kelder - Schilderwerk - Plafonds$').Count -eq 1 -and @($her -match '^Herlezing: regel weg: Deuren$').Count -eq 1 -and
    @($her -match '^Herlezing: totaal weg: TOTAAL BINNEN$').Count -eq 1 -and @($her -match '^Herlezing: totaal weg: Subtotaal$').Count -eq 1) ($her -join "`n")
$r = Save-Lezing (LezT $fpG @((LnG 'Kelder - Schilderwerk - Muren' 120000 'Binnen'), (LnG 'Binnen - Kelder - Kelder - Schilderwerk - Plafonds' 150000 'Binnen'), (LnG 'Binnen - Deuren' 70000 'Binnen'),
    (LnG 'Ramen' 70000 'Binnen')) @((TotG 'Kelder' 340000 'Binnen'), (TotG 'TOTAAL BINNEN' 340000 'Binnen'), (TotG 'Subtotaal' 5000 'Binnen'))) @('-TeltNietOp')
$open = @((Invoke-Db "SELECT wat_er_staat || '|' || bedrag_cent FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpG') ORDER BY id;") -split "`r?`n" | Where-Object { $_ })
Test-That 'TASK-76 EXP-18 AC4 AC6 a later re-read that holds the dropped lines and totals again, in longer words or another group, closes their rows; only the total of 3.390,00 that it no longer has stays open' (
    $open.Count -eq 1 -and $open[0] -eq 'Herlezing: totaal weg: TOTAAL BINNEN|339000') ($open -join "`n")

# TASK-76 fix round 1, point 1: a regrouped line is the same line: it keeps its row, so the TASK-60 field check runs and its link stays.
function LnV([string]$tekst, [int]$bedrag, [string]$btw = '600', [string]$x = '') { return "{ `"pagina`": 1, `"tekst`": `"$tekst`", `"prijs_cent`": $bedrag, `"btw_bp`": $btw$x }" }
$fpR = New-Doc
$r = Save-Lezing (Lez $fpR @((LnV 'Schilderwerk - Muren' 120000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpR @((LnV 'Kelder - Schilderwerk - Muren' 120000 '2100'))) @('-TeltNietOp')
$her = @(Get-Her $fpR)
Test-That 'TASK-76 EXP-18 a regrouped line whose VAT changed is one Vermoeden regel gewijzigd with the old and the new VAT' (
    $her.Count -eq 1 -and $her[0] -match '^Herlezing: regel gewijzigd \(oud btw 6,00%.*; nu btw 21,00%\)') ($her -join "`n")
$fpM = New-Doc
$r = Save-Lezing (Lez $fpM @((LnV 'Schilderwerk - Muren' 120000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpM @((LnV 'Kelder - Schilderwerk - Muren' 120000 '600' ', "meegeteld": false, "waarom_niet": "optie"'))) @('-TeltNietOp')
$her = @(Get-Her $fpM)
Test-That 'TASK-76 EXP-18 a regrouped line that no longer counts is one Vermoeden regel gewijzigd with meegeteld nee' (
    $her.Count -eq 1 -and $her[0] -match '^Herlezing: regel gewijzigd \(oud .*meegeteld ja.*; nu meegeteld nee') ($her -join "`n")
$fpO = New-Doc
$r = Save-Lezing (Lez $fpO @((LnV 'Schilderwerk - Muren' 120000))) @('-TeltNietOp')
$postId = (Invoke-Db "SELECT p.id FROM posten p JOIN documenten d ON d.id = p.document_id WHERE d.vingerafdruk = '$fpO';").Trim()
$fpV = New-Doc
$r = Save-Lezing "{ `"vingerafdruk`": `"$fpV`", `"vordering`": { `"project`": `"TS60-HER`", `"nummer`": 5, `"datum`": `"2026-03-02`", `"regels`": [ { `"pagina`": 1, `"tekst`": `"Muren`", `"aandeel_bp`": 5000, `"bedrag_cent`": 60000, `"btw_bp`": 600 } ] } }"
$regel = (Invoke-Db "SELECT r.id FROM vorderingsregels r JOIN vorderingen v ON v.id = r.vordering_id JOIN documenten d ON d.id = v.document_id WHERE d.vingerafdruk = '$fpV';").Trim()
$k1 = Invoke-Werkmap 'koppel' @('-Tabel', 'vorderingsregels', '-Rij', $regel, '-Post', $postId, '-Door', 'gebruiker')
$r = Save-Lezing (Lez $fpO @((LnV 'Kelder - Schilderwerk - Muren' 120000))) @('-TeltNietOp')
$after = (Invoke-Db "SELECT coalesce(post_id, 'geen') || '|' || (SELECT tekst FROM posten WHERE id = $postId) FROM vorderingsregels WHERE id = $regel;").Trim()
Test-That 'TASK-76 DB-09 a regrouped Post keeps its row with the new text, so the line linked to it stays linked; no question, no Vermoeden' (
    $k1.code -eq 0 -and $after -eq "$postId|Kelder - Schilderwerk - Muren" -and (Get-HerOpen $fpO) -eq 0 -and
    [int](Invoke-Db "SELECT count(*) FROM vragen WHERE document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpO');") -eq 0) "koppel=$(Show $k1) after=$after"

# Point 2: the same line only on a whole " - " part: a short text inside another word is a dropped line, and does not close its row.
$fpW = New-Doc
$r = Save-Lezing (Lez $fpW @((LnV 'Wc' 50000), (LnV 'Douche' 30000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpW @((LnV 'Douche' 30000), (LnV 'Afvoer wc-pot en Wc-borstel' 50000))) @('-TeltNietOp')
$her = @(Get-Her $fpW)
Test-That 'TASK-76 EXP-18 a text that holds the old one only inside its words is not the same line: regel weg' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: regel weg: Wc') ($her -join "`n")

# TASK-116: a re-read that writes "group: text" (colon) is the same line too, in both directions; a real dropped line stays a Vermoeden.
$fpC = New-Doc
$r = Save-Lezing (Lez $fpC @((LnV 'Schilderwerk Muren' 120000), (LnV 'Kelder: Plafonds' 150000), (LnV 'Deuren' 70000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpC @((LnV 'Kelder: Schilderwerk Muren' 120000), (LnV 'Plafonds' 150000), (LnV 'Deuren' 70000))) @('-TeltNietOp')
Test-That 'TASK-116 AC1 a re-read that moves the group into the line text with a colon (and one that drops it) raises no Vermoeden' ($r.code -eq 0 -and (Get-HerOpen $fpC) -eq 0) "$(Show $r) / $((Get-Her $fpC) -join "`n")"
$r = Save-Lezing (Lez $fpC @((LnV 'Kelder: Schilderwerk Muren' 120000), (LnV 'Plafonds' 150000))) @('-TeltNietOp')
$her = @(Get-Her $fpC)
Test-That 'TASK-116 AC2 a really dropped line in the same Document still gives its regel weg Vermoeden' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: regel weg: Deuren') ($her -join "`n")
$fpD = New-Doc
$r = Save-Lezing (Lez $fpD @((LnV 'Wc' 50000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpD @((LnV 'Afvoer: Wc' 50000 '2100'))) @('-TeltNietOp')
$her = @(Get-Her $fpD)
Test-That 'TASK-116 EXP-18 a line regrouped with a colon keeps its row, so the field check runs: one regel gewijzigd, not regel weg' ($her.Count -eq 1 -and $her[0] -match '^Herlezing: regel gewijzigd \(oud btw 6,00%.*; nu btw 21,00%\)') ($her -join "`n")
# Review round 1, point 1: a prefix with an option word never pairs, in both directions.
$fpO1 = New-Doc
$r = Save-Lezing (Lez $fpO1 @((LnV 'Optie: Deuren' 70000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpO1 @((LnV 'Deuren' 70000))) @('-TeltNietOp')
$her = @(Get-Her $fpO1)
Test-That 'TASK-116 EXP-18 a line read again without its option prefix is a dropped line: regel weg' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: regel weg: Optie: Deuren') ($her -join "`n")
$fpO2 = New-Doc
$r = Save-Lezing (Lez $fpO2 @((LnV 'Deuren' 70000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpO2 @((LnV 'Alternatief: Deuren' 70000))) @('-TeltNietOp')
$her = @(Get-Her $fpO2)
Test-That 'TASK-116 EXP-18 a line read again with an option prefix is another line: regel weg' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: regel weg: Deuren') ($her -join "`n")
# Point 2: a total whose group name moved from the label to the postgroep with a colon is the same total; an option prefix is not.
$fpK1 = New-Doc
$r = Save-Lezing (LezT $fpK1 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren: Gelijkvloers' 651786))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpK1 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren: Gelijkvloers'))) @('-TeltNietOp')
$her = @(Get-Her $fpK1)
Test-That 'TASK-116 EXP-18 a total whose group name moved from label to postgroep with a colon raises no row totaal weg' ($her.Count -eq 0) ($her -join "`n")
$fpK2 = New-Doc
$r = Save-Lezing (LezT $fpK2 @((LnG 'Werk' 50000 'A')) @((TotG 'Optie: Gelijkvloers' 651786))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpK2 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Optie: Gelijkvloers'))) @('-TeltNietOp')
$her = @(Get-Her $fpK2)
Test-That 'TASK-116 EXP-18 a total with an option prefix in its postgroep is not the same total: row totaal weg' ($her.Count -eq 1 -and $her[0] -match '^Herlezing: totaal weg: ') ($her -join "`n")
$fpP = New-Doc
$r = Save-Lezing (Lez $fpP @((LnV 'Schilderwerk - Plafonds' 150000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpP @((LnV 'Ramen' 10000))) @('-TeltNietOp')
$r = Save-Lezing (Lez $fpP @((LnV 'Ramen' 10000), (LnV 'Schilderwerk - Plafonds en deuren' 150000))) @('-TeltNietOp')
$open = @((Invoke-Db "SELECT wat_er_staat FROM fouten WHERE wat_er_staat LIKE 'Herlezing:%' AND afhandeling IS NULL AND antwoord IS NULL AND document_id = (SELECT id FROM documenten WHERE vingerafdruk = '$fpP');") -split "`r?`n" | Where-Object { $_ })
Test-That 'TASK-76 EXP-18 a later line that only starts with the dropped text does not close its row' (@($open -match '^Herlezing: regel weg: Schilderwerk - Plafonds$').Count -eq 1) ($open -join "`n")

# Point 3: a total pairs without its postgroep only when it is the one candidate; twins in two groups keep the postgroep.
$fpT = New-Doc
$r = Save-Lezing (LezT $fpT @((LnG 'Werk' 50000 'A'), (LnG 'Werk' 50000 'B')) @((TotG 'Subtotaal' 50000 'A'), (TotG 'Subtotaal' 50000 'B'))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpT @((LnG 'Werk' 50000 'A'), (LnG 'Werk' 50000 'A')) @((TotG 'Subtotaal' 50000 'A'), (TotG 'Subtotaal' 50000 'A'))) @('-TeltNietOp')
$her = @(Get-Her $fpT)
Test-That 'TASK-76 EXP-18 two equal totals of groups A and B, read again both under A, raise one row totaal weg' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: totaal weg: Subtotaal') ($her -join "`n")

# TASK-84: a total whose group name moved from the label to the postgroep (same page and amount) is the same total.
$fpM1 = New-Doc
$r = Save-Lezing (LezT $fpM1 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'Vloeren - Verdieping 1' 273281))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpM1 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'), (TotG 'Verdieping 1' 273281 'Vloeren - Verdieping 1'))) @('-TeltNietOp')
$her = @(Get-Her $fpM1)
Test-That 'TASK-84 EXP-18 AC1 a total whose group name moved from label to postgroep raises no row totaal weg' ($her.Count -eq 0) ($her -join "`n")
$fpM2 = New-Doc
$r = Save-Lezing (LezT $fpM2 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'Vloeren - Verdieping 1' 273281))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpM2 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
$her = @(Get-Her $fpM2)
Test-That 'TASK-84 EXP-18 AC1 beside a moved total, a really dropped total still raises its row' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: totaal weg: Vloeren - Verdieping 1') ($her -join "`n")
$fpM3 = New-Doc
$r = Save-Lezing (LezT $fpM3 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpM3 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651700 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
$her = @(Get-Her $fpM3)
Test-That 'TASK-84 EXP-18 AC1 a moved name with another amount is a dropped total' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: totaal weg: Vloeren - Gelijkvloers') ($her -join "`n")
$fpM4 = New-Doc
$r = Save-Lezing (LezT $fpM4 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'Vloeren - Gelijkvloers' 651786))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpM4 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
$her = @(Get-Her $fpM4)
Test-That 'TASK-84 EXP-18 AC1 two stored equal totals, one moved: the other still raises one row' ($her.Count -eq 1 -and $her[0] -eq 'Herlezing: totaal weg: Vloeren - Gelijkvloers') ($her -join "`n")
$fpM5 = New-Doc
$r = Save-Lezing (LezT $fpM5 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'Subtotaal' 100))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpM5 @((LnG 'Werk' 50000 'A')) @((TotG 'Subtotaal' 100))) @('-TeltNietOp')
$open1 = Get-HerOpen $fpM5
$r = Save-Lezing (LezT $fpM5 @((LnG 'Werk' 50000 'A')) @((TotG 'Subtotaal' 100), (TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
Test-That 'TASK-84 EXP-18 an open row totaal weg closes when its total returns under a moved group name' ($open1 -eq 1 -and (Get-HerOpen $fpM5) -eq 0) "open1=$open1 now=$(Get-HerOpen $fpM5)"

# TASK-84 fix round 1: one name key per total, counted on both sides.
$fpN1 = New-Doc
$r = Save-Lezing (LezT $fpN1 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'Vloeren - Gelijkvloers' 651786))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpN1 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
$o2 = Get-HerOpen $fpN1
$r = Save-Lezing (LezT $fpN1 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
Test-That 'TASK-84 EXP-18 twin totals, one moved, read again unchanged: the open row stays open' ($o2 -eq 1 -and (Get-HerOpen $fpN1) -eq 1) "after2=$o2 after3=$(Get-HerOpen $fpN1)"
$fpN2 = New-Doc
$r = Save-Lezing (LezT $fpN2 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpN2 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'))) @('-TeltNietOp')
$her = @(Get-Her $fpN2)
Test-That 'TASK-84 EXP-18 stored in both forms, one total read again: one row totaal weg' ($her.Count -eq 1) ($her -join "`n")
$fpN3 = New-Doc
$r = Save-Lezing (LezT $fpN3 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'), (TotG 'Verdieping' 5 'Vloeren - Verdieping'))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpN3 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'Vloeren - Verdieping' 5))) @('-TeltNietOp')
$her = @(Get-Her $fpN3)
Test-That 'TASK-84 EXP-18 a group name moved back from the postgroep to the label raises no row' ($her.Count -eq 0) ($her -join "`n")
$fpN5 = New-Doc
$r = Save-Lezing (LezT $fpN5 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786 'Vloeren - Gelijkvloers'), (TotG 'Vloeren - Verdieping 1' 273281 'Vloeren - Verdieping 1'))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpN5 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Vloeren - Gelijkvloers'), (TotG 'Verdieping 1' 273281 'Vloeren - Verdieping 1'))) @('-TeltNietOp')
$her = @(Get-Her $fpN5)
Test-That 'TASK-84 EXP-18 the t67-r3 shape (label and postgroep both the full name, then label short) raises no row' ($her.Count -eq 0) ($her -join "`n")
$fpN4 = New-Doc
$r = Save-Lezing (LezT $fpN4 @((LnG 'Werk' 50000 'A')) @((TotG 'Vloeren - Gelijkvloers' 651786), (TotG 'X' 1))) @('-TeltNietOp')
$r = Save-Lezing (LezT $fpN4 @((LnG 'Werk' 50000 'A')) @((TotG 'Gelijkvloers' 651786 'Muren - Gelijkvloers'), (TotG 'X' 1))) @('-TeltNietOp')
$her = @(Get-Her $fpN4)
Test-That 'TASK-84 EXP-18 the same tail under another group is a dropped total' ($her.Count -eq 1) ($her -join "`n")

if ($fail -gt 0) { "$fail failed (test folder kept: $base)"; exit 1 }
[void][IO.Directory]::Delete($base, $true)
'all passed'
