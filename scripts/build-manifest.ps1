<#
  配布用ファイルを dist\addin に作る。
    dist\addin\manifest.xml … 利用者に配る（共有フォルダーに置く）マニフェスト
    dist\addin\web\        … HTTPS サーバーに置く Web ファイル一式

  使い方:
    powershell -ExecutionPolicy Bypass -File .\scripts\build-manifest.ps1 -BaseUrl https://example.com/exceltools
    （開発用）-BaseUrl https://localhost:3000
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$BaseUrl,
    [string]$Version = '1.0.0.0'
)
$ErrorActionPreference = 'Stop'

$root = Split-Path $PSScriptRoot
$BaseUrl = $BaseUrl.TrimEnd('/')
if ($BaseUrl -notmatch '^https://') { throw 'BaseUrl は https:// で始まる URL を指定してください（Office アドインは HTTPS が必須です）。' }
if ($Version -notmatch '^\d+\.\d+\.\d+\.\d+$') { throw 'Version は 1.0.0.0 の形式で指定してください。' }

$dist = Join-Path $root 'dist\addin'
if (Test-Path $dist) { Remove-Item $dist -Recurse -Force }
New-Item -ItemType Directory -Force $dist | Out-Null

# アイコンがなければ作る
if (-not (Test-Path (Join-Path $root 'web\assets\logo-32.png'))) {
    & (Join-Path $PSScriptRoot 'make-icons.ps1')
}

# マニフェスト
$template = [IO.File]::ReadAllText((Join-Path $root 'manifest\manifest.template.xml'), [Text.Encoding]::UTF8)
$xmlText = $template.Replace('{BASE_URL}', [Security.SecurityElement]::Escape($BaseUrl)).Replace('{VERSION}', $Version)
$doc = New-Object Xml.XmlDocument
$doc.LoadXml($xmlText)   # 整形式チェック

# 参照している画像がすべてあるか確認
$ns = New-Object Xml.XmlNamespaceManager $doc.NameTable
$ns.AddNamespace('bt', 'http://schemas.microsoft.com/office/officeappbasictypes/1.0')
$missing = @()
foreach ($img in $doc.SelectNodes('//bt:Image[@DefaultValue]', $ns)) {
    $rel = $img.DefaultValue.Substring($BaseUrl.Length + 1)
    if (-not (Test-Path (Join-Path $root ('web\' + $rel.Replace('/', '\'))))) { $missing += $rel }
}
if ($missing) { throw ('アイコンが見つかりません: ' + ($missing -join ', ')) }

$utf8 = New-Object Text.UTF8Encoding($false)
[IO.File]::WriteAllText((Join-Path $dist 'manifest.xml'), $xmlText, $utf8)

# Web ファイル
Copy-Item (Join-Path $root 'web') (Join-Path $dist 'web') -Recurse

Write-Host "manifest : $(Join-Path $dist 'manifest.xml')"
Write-Host "web files: $(Join-Path $dist 'web')  ->  $BaseUrl/ に配置してください"
