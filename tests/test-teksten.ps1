# Tests the texts of the expertise plugin (TASK-22): every call of the store script that the Expert skill and the
# project rules show is written in the one-command form the guard knows (GRD-14), so it runs with no question (GRD-17,
# TASK-119), except the verbs that keep asking. Each call is taken from the text as written, its <placeholders> filled with fixed
# text, and fed to the real guard.ps1 with a made-up install of the expertise plugin (as in test-guard.ps1).
# Windows PowerShell 5.1 compatible; ASCII only.
param([string]$Hook = (Join-Path $PSScriptRoot '..\plugins\assistent-basis\hooks\guard.ps1'))
$expertise = (Resolve-Path (Join-Path $PSScriptRoot '..\plugins\assistent-expertise')).Path
$fail = 0
function Test-That([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name"; if ($detail) { "      $detail" } }
}
$werk = Join-Path ([IO.Path]::GetTempPath()) ('teksten-test-' + [guid]::NewGuid().ToString('N'))
$config = Join-Path ([IO.Path]::GetTempPath()) ('teksten-config-' + [guid]::NewGuid().ToString('N'))
$keepConfig = $env:CLAUDE_CONFIG_DIR; $keepProject = $env:CLAUDE_PROJECT_DIR
# GRD-14: the reading verbs of the store script; taken and vandaag read the Bord (TASK-22).
$reading = @('zoek', 'zoeklijst', 'waarden', 'totalen', 'controle', 'fouten', 'vragen', 'reken', 'tel', 'nooitaangerekend',
    'lezing', 'projectgegevens', 'projectcode', 'gelijkend', 'documenten', 'taken', 'vandaag')
# GRD-14, GRD-17: the verbs that keep asking ($storeAsks in guard.ps1), and kopieer from a source outside the Hoofdmap.
$asking = @('hoofdmap', 'leegmaken', 'herstel', 'opruimen', 'start', 'kopieer')
try {
    New-Item -ItemType Directory -Path (Join-Path $werk '.claude') -Force | Out-Null
    $install = Join-Path $config 'plugins\cache\renovatie-assistent\assistent-expertise\0.1.0'
    New-Item -ItemType Directory -Path (Join-Path $install 'scripts') -Force | Out-Null
    $script = Join-Path $install 'scripts\assistent.ps1'
    Set-Content -LiteralPath $script -Value '# stand-in for the installed store script'
    $list = @{ version = 2; plugins = @{ 'assistent-expertise@renovatie-assistent' = @(@{ scope = 'project'; installPath = $install; projectPath = $werk }) } }
    [IO.File]::WriteAllText((Join-Path $config 'plugins\installed_plugins.json'), ($list | ConvertTo-Json -Depth 6))
    $env:CLAUDE_CONFIG_DIR = $config; $env:CLAUDE_PROJECT_DIR = $werk

    # Every verb the store script knows, from its own switch.
    $source = [IO.File]::ReadAllText((Join-Path $expertise 'scripts\assistent.ps1'))
    $verbs = @([regex]::Matches($source, "(?m)^    '([a-z]+)' \{") | ForEach-Object { $_.Groups[1].Value })
    function Get-Calls([string]$path) {
        $text = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
        return @([regex]::Matches($text, '`([^`\r\n]+)`') | ForEach-Object { $_.Groups[1].Value } |
            Where-Object { $verbs -contains ($_ -split ' ')[0] })
    }
    function Get-Decision([string]$guard, [string]$command) {
        $json = @{ tool_name = 'PowerShell'; tool_input = @{ command = $command }; hook_event_name = 'PreToolUse'; cwd = $werk } | ConvertTo-Json -Compress
        $json = [regex]::Replace($json, '[^\x00-\x7F]', { param($m) '\u{0:x4}' -f [int][char]$m.Value })
        $out = $json | powershell -NoProfile -ExecutionPolicy Bypass -File $guard
        if (-not $out) { return 'none' }
        try { return ($out | ConvertFrom-Json).hookSpecificOutput.permissionDecision } catch { return "bad output: $out" }
    }
    $texts = @{ 'Expert skill' = (Join-Path $expertise 'skills\expert\SKILL.md'); 'project rules' = (Join-Path $expertise 'regels.md'); 'Reviewer helper' = (Join-Path $expertise 'agents\reviewer.md') }
    foreach ($name in $texts.Keys) {
        $calls = @(Get-Calls $texts[$name])
        Test-That "$name shows store script calls ($($calls.Count))" ($calls.Count -ge 5)
        foreach ($call in $calls) {
            $verb = ($call -split ' ')[0]
            # Only -Name 'value' or -Name number after the verb: nothing a guard would read as a second command.
            $form = $call -cmatch "^[a-z]+( -[A-Z][A-Za-z]+ ('[^']*'|\d+))*$"
            $filled = [regex]::Replace($call, "'<[^']*>'", "'1'")
            $command = "powershell -NoProfile -ExecutionPolicy Bypass -File '$script' $filled -Werkmap '$werk'"
            # GRD-17 (TASK-119, Q23 a): our own script with fixed text is on the guard's list, so a reading and a storing
            # call both run with no question (allow; before: a reading call got no decision and a storing call asked).
            # The verbs that delete, replace or add a read folder keep asking, and so does kopieer here: its source
            # ('1' after filling) is no file of the Hoofdmap.
            $got = Get-Decision $Hook $command
            if ($asking -contains $verb) {
                Test-That "$name, call $call asks (it deletes, replaces or copies from outside)" ($form -and $got -eq 'ask') "form=$form got=$got"
            } else {
                $kind = if ($reading -contains $verb) { 'reading' } else { 'storing' }
                Test-That "$name, $kind call $call runs without a question (GRD-17)" ($form -and $got -eq 'allow') "form=$form got=$got command=$command"
            }
        }
    }
    # The texts name only verbs the store script has.
    foreach ($name in $texts.Keys) {
        $text = [IO.File]::ReadAllText($texts[$name], [Text.Encoding]::UTF8)
        $unknown = @([regex]::Matches($text, "``([a-z]+) -[A-Z]") | ForEach-Object { $_.Groups[1].Value } | Where-Object { $_ -ne "powershell" -and $verbs -notcontains $_ } | Select-Object -Unique)
        Test-That "$name names no verb the store script lacks" ($unknown.Count -eq 0) ($unknown -join ', ')
    }
    # LRN-03, LRN-04: the Expert applies the basis rule about Onthouden to an answer with a general reason, and names the afspraak a finding leans on.
    $skillPath = $texts['Expert skill']
    $skill = [IO.File]::ReadAllText($skillPath, [Text.Encoding]::UTF8)
    Test-That 'LRN-03: the Expert skill applies the basis rule about Onthouden to an answer with a reason beyond this Document' ($skill -match 'basisregel over .Onthouden\?.' -and $skill -match 'blijft in de database')
    Test-That 'LRN-04: the Expert skill names the afspraak of the date in the waarom' ($skill -match 'afspraak van <datum>' -and $skill -match 'waarom')
    Test-That 'the Expert skill stays at most 120 lines' (@([IO.File]::ReadAllLines($skillPath)).Count -le 120)
} finally {
    $env:CLAUDE_CONFIG_DIR = $keepConfig; $env:CLAUDE_PROJECT_DIR = $keepProject
    foreach ($d in @($werk, $config)) { if ([IO.Directory]::Exists($d)) { [IO.Directory]::Delete($d, $true) } }
}
if ($fail -gt 0) { "$fail failed"; exit 1 }
'all passed'
