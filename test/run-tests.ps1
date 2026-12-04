<#
  web\logic.js の単体テストをヘッドレス Edge で実行する。
  使い方: powershell -ExecutionPolicy Bypass -File .\test\run-tests.ps1
#>
$ErrorActionPreference = 'Stop'
$edge = @(
    "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
    "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $edge) { throw 'Microsoft Edge が見つかりません。' }

$page = (Resolve-Path (Join-Path $PSScriptRoot 'logic.test.html')).Path
$url = 'file:///' + $page.Replace('\', '/')
$profile = Join-Path $env:TEMP ('exceltools-test-' + [guid]::NewGuid())
$dom = & $edge --headless=new --disable-gpu --no-first-run "--user-data-dir=$profile" --allow-file-access-from-files --dump-dom $url | Out-String
Remove-Item $profile -Recurse -Force -ErrorAction SilentlyContinue

if ($dom -match '(?s)<pre id="out">(.*?)</pre>') {
    $text = [Net.WebUtility]::HtmlDecode($Matches[1])
    Write-Host $text
    if ($text -notmatch 'RESULT: ALL PASSED') { exit 1 }
} else {
    Write-Host $dom
    throw 'テスト結果を取得できませんでした。'
}
