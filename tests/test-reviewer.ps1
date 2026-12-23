# Tests the texts of the Reviewer helper and what points to it (TASK-23): DLG-04 (one fresh check by a helper that did
# not do the work; two disagreements show both numbers with sources), DLG-05 (the Reviewer runs on Opus, the Lezer
# inherits the chat model, no cheaper model touches money) and TAK-03 (no Taak becomes Klaar before the check).
# The helper is an LLM: what a test can pin down is its file (model, tools), what the Expert skill and the project
# rules tell the chat, and that every call of the store script in its text is a reading call (GRD-14).
# Windows PowerShell 5.1 compatible; ASCII only.
$expertise = (Resolve-Path (Join-Path $PSScriptRoot '..\plugins\assistent-expertise')).Path
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
function Get-Text([string]$path) {
    if (-not [IO.File]::Exists($path)) { return '' }
    return [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
}
function Get-Head([string]$text) {
    $m = [regex]::Match($text, '(?s)\A---\r?\n(.*?)\r?\n---')
    $head = @{}
    if ($m.Success) {
        foreach ($line in ($m.Groups[1].Value -split "\r?\n")) {
            $kv = [regex]::Match($line, '^([a-zA-Z]+):\s*(.*)$')
            if ($kv.Success) { $head[$kv.Groups[1].Value] = $kv.Groups[2].Value.Trim() }
        }
    }
    return $head
}
$reviewerPath = Join-Path $expertise 'agents\reviewer.md'
$reviewer = Get-Text $reviewerPath
$head = Get-Head $reviewer
$skill = Get-Text (Join-Path $expertise 'skills\expert\SKILL.md')
$rules = Get-Text (Join-Path $expertise 'regels.md')

# ---- DLG-05: the model of each helper
Test-That 'DLG-05 the Reviewer file exists and is named reviewer' ($head['name'] -ceq 'reviewer') "name=$($head['name'])"
Test-That 'DLG-05 the Reviewer runs on Opus' ($head['model'] -ceq 'opus') "model=$($head['model'])"
$models = @{}
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $expertise 'agents') -Filter '*.md')) {
    $models[$f.BaseName] = (Get-Head (Get-Text $f.FullName))['model']
}
Test-That 'DLG-05 the Lezer inherits the model of the chat' ($models['lezer'] -ceq 'inherit') "model=$($models['lezer'])"
Test-That 'DLG-05 only the Archivaris, who never judges an amount, is on Sonnet' (
    $models['archivaris'] -ceq 'sonnet' -and @($models.Keys | Where-Object { $models[$_] -cnotmatch '^(opus|inherit)$' -and $_ -cne 'archivaris' }).Count -eq 0) (($models.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ' ')
Test-That 'DLG-05 no helper file names Haiku' (-not (@(Get-ChildItem -LiteralPath (Join-Path $expertise 'agents') -Filter '*.md' | Where-Object { (Get-Text $_.FullName) -match '(?i)haiku' }).Count))

# ---- DLG-04: a fresh check by a helper that did not do the work
$tools = "$($head['disallowedTools'])"
$notBarred = @('Edit', 'Write', 'NotebookEdit', 'Agent', 'Bash') | Where-Object { $tools -notmatch "\b$_\b" }
# What the file enforces: no Edit, Write, NotebookEdit, Bash or Agent tool. That he only reads (PowerShell stays open for the
# reading calls) is by his instructions, not by the guard.
Test-That 'DLG-04 the Reviewer file bars the Edit, Write, NotebookEdit, Bash and Agent tools' ($tools -ne '' -and $notBarred.Count -eq 0) $tools
Test-That 'DLG-04 the Reviewer text tells him to change nothing and to start no helper' ($reviewer -match '(?i)wijzig niets' -and $reviewer -match '(?i)start geen andere helper')
Test-That 'DLG-04 the Reviewer description tells the chat to pass the leesscript, as the Lezer does' ((Get-Head $reviewer)['description'] -match '(?i)leesscript' -and (Get-Head (Get-Text (Join-Path $expertise 'agents\lezer.md')))['description'] -match '(?i)leesscript')
Test-That 'DLG-04 the Reviewer may read with reken -Project too (the fee)' ($reviewer -match "(?s)Je gebruikt alleen leesopdrachten:[^
]*reken -Project '<code>'")
Test-That 'DLG-04 the Reviewer gets the question, the documents and the result, not the reasoning' (
    $reviewer -match '(?i)zonder de redenering' -and $reviewer -match '(?i)nooit je redenering' -and $reviewer -match '(?i)zelf (opnieuw )?na')
Test-That 'DLG-04 the Reviewer takes every amount from the calculation script, never calculates himself' (
    $reviewer -match '(?s)reken -Bedrag' -and $reviewer -match '(?i)reken nooit zelf')
Test-That 'DLG-04 the Reviewer names the number of the result, his own number and the source of each' (
    $reviewer -match '(?i)resultaat' -and $reviewer -match '(?i)jouw bedrag|eigen bedrag' -and $reviewer -match '(?i)bron')
Test-That 'DLG-04 the Reviewer asks the user nothing' ($reviewer -match '(?i)stel de gebruiker geen vragen')
Test-That 'DLG-04 the Expert skill sends every money result to the Reviewer' ($skill -match '(?i)laat de reviewer')
Test-That 'DLG-04 the Expert skill no longer falls back to another helper' (-not ($skill -match '(?i)geen reviewer|nieuwe helper'))
Test-That 'DLG-04 the Expert skill gives the Reviewer no reasoning' ($skill -match '(?i)niet je redenering')
Test-That 'DLG-04 after two disagreements the user sees both numbers with their source and decides' (
    $skill -match '(?i)twee keer' -and $skill -match '(?i)beide bedragen met hun bron' -and $skill -match '(?i)gebruiker beslist')
Test-That 'DLG-04 the project rules name the Reviewer for the Klaar rule' ($rules -match '(?i)reviewer')

# ---- TAK-03: no Klaar before the check, a planted wrong total is caught
Test-That 'TAK-03 the project rules: Klaar only after the Reviewer agreed, or the user decided after two disagreements' (
    $rules -match '(?i)reviewer[^.]*(akkoord|nakeek)' -and $rules -match '(?i)gebruiker besliste na twee keer verschil')
Test-That 'TAK-03 (live E6, 23 Dec) the chat starts the Reviewer even when it sees a wrong total itself, before it asks the user' (
    $rules -match '(?i)zelf al een fout' -and $rules -match '(?i)start de reviewer')
Test-That 'TAK-03 a Taak whose Reviewer disagrees stays open and waits on the user' (
    $skill -match '(?i)blijft (open|niet klaar)|nog niet klaar' -and $skill -match '(?i)wacht op de gebruiker')
Test-That 'TAK-03 the Reviewer compares each number of the result with the database, the planted total too' (
    $reviewer -match '(?i)totaal' -and $reviewer -match '(?i)elk (getal|bedrag) van het resultaat')

# ---- GRD-14: every call of the store script in the Reviewer text is a reading call in the one-command form
$source = Get-Text (Join-Path $expertise 'scripts\assistent.ps1')
$verbs = @([regex]::Matches($source, "(?m)^    '([a-z]+)' \{") | ForEach-Object { $_.Groups[1].Value })
$reading = @('zoek', 'zoeklijst', 'waarden', 'totalen', 'controle', 'fouten', 'vragen', 'reken', 'tel', 'nooitaangerekend',
    'lezing', 'projectgegevens', 'projectcode', 'gelijkend', 'documenten', 'taken', 'vandaag')
$calls = @([regex]::Matches($reviewer, '`([^`\r\n]+)`') | ForEach-Object { $_.Groups[1].Value } | Where-Object { $verbs -contains ($_ -split ' ')[0] })
Test-That "GRD-14 the Reviewer text shows store script calls ($($calls.Count))" ($calls.Count -ge 4)
foreach ($call in $calls) {
    $verb = ($call -split ' ')[0]
    $form = $call -cmatch "^[a-z]+( -[A-Z][A-Za-z]+ ('[^']*'|\d+))*$"
    Test-That "GRD-14 the Reviewer's call $call is a reading call in the one-command form" ($form -and $reading -contains $verb)
}

if ($fail -gt 0) { "$fail failed"; exit 1 }
'all passed'
