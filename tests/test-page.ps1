# Tests the public install page docs\index.html: the button opens exactly the request shown on the page, the request
# pins install.ps1 by commit and fingerprint and that fingerprint is right, and the page loads nothing from outside.
# The check for personal names runs in the private pre-publish scan, so no name list sits in this public repo.
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$page = Join-Path $repo 'docs\index.html'
$fail = 0
function Test-That([string]$name, [bool]$ok) { if ($ok) { "ok    $name" } else { $script:fail++; "FAIL  $name" } }
Test-That 'page exists' (Test-Path -LiteralPath $page)
$html = [IO.File]::ReadAllText($page, [Text.Encoding]::UTF8)
$request = [Net.WebUtility]::HtmlDecode(([regex]::Match($html, '(?s)<pre id="verzoek">(.*?)</pre>')).Groups[1].Value)
$href = [Net.WebUtility]::HtmlDecode(([regex]::Match($html, '<a [^>]*id="open" href="([^"]+)"')).Groups[1].Value)
Test-That 'request shown on the page' ($request.Length -gt 100)
Test-That 'button opens exactly that request' ($href -eq ('claude://code/new?prompt=' + [Uri]::EscapeDataString($request)))
$pin = [regex]::Match($request, 'renovatie-assistent/([0-9a-f]{40})/install\.ps1')
$print = [regex]::Match($request, '\b[0-9A-F]{64}\b')
Test-That 'request pins install.ps1 by commit' $pin.Success
Test-That 'request names a fingerprint' $print.Success
# The catalogue lives under the organization, not a personal account (Q13, 19 Dec).
Test-That 'request downloads from the organization' ($request -match 'githubusercontent\.com/bvb-inc/renovatie-assistent/')
$install = [IO.File]::ReadAllText((Join-Path $repo 'install.ps1'))
Test-That 'install adds the organization catalogue' ($install -match "\`$Catalogus = 'bvb-inc/renovatie-assistent'")
if ($pin.Success -and $print.Success) {
    $psi = New-Object Diagnostics.ProcessStartInfo 'git', ('-C "' + $repo + '" cat-file blob ' + $pin.Groups[1].Value + ':install.ps1')
    $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
    $p = [Diagnostics.Process]::Start($psi); $bytes = New-Object IO.MemoryStream
    $p.StandardOutput.BaseStream.CopyTo($bytes); $p.WaitForExit()
    $hash = -join ([Security.Cryptography.SHA256]::Create().ComputeHash($bytes.ToArray()) | ForEach-Object { $_.ToString('X2') })
    Test-That 'fingerprint matches the pinned install.ps1' ($hash -eq $print.Value)
    # The page must install the newest install.ps1, or new installs miss what the newest install sets up (17 Dec).
    $pinned = (& git -C $repo rev-parse ($pin.Groups[1].Value + ':install.ps1')) 2>$null
    # ./ resolves from $repo, so this also works when the package sits in a subfolder of the build repo.
    $current = (& git -C $repo rev-parse 'HEAD:./install.ps1') 2>$null
    Test-That 'the pinned install.ps1 is the newest one' ($pinned -and $pinned -eq $current)
}
Test-That 'nothing loaded from outside' (-not ($html -match '(?i)(src|href)\s*=\s*"(https?:)?//'))
Test-That 'no outside requests allowed' ($html -match "default-src 'none'")
Test-That 'never opens Claude by itself (no script)' (-not ($html -match '(?i)<script'))
Test-That 'tells the user when Enter is safe' ($html -match 'Druk alleen op Enter als het verzoek begint met')
"$fail failed"
if ($fail) { exit 1 }
