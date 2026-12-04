<#
  マニフェストをこの PC の Excel にサイドロード（登録）する。共有フォルダー カタログを使わない場合や開発時に使う。
  Excel を再起動すると［便利ツール］タブが表示される。

  使い方:
    登録 : powershell -ExecutionPolicy Bypass -File .\scripts\sideload.ps1 -Manifest \\server\share\manifest.xml
    解除 : powershell -ExecutionPolicy Bypass -File .\scripts\sideload.ps1 -Manifest \\server\share\manifest.xml -Remove
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Manifest,
    [switch]$Remove
)
$ErrorActionPreference = 'Stop'

if (-not (Test-Path $Manifest)) { throw "マニフェストが見つかりません: $Manifest" }
$path = (Resolve-Path $Manifest).ProviderPath
[xml]$doc = Get-Content -LiteralPath $path -Raw -Encoding UTF8
$id = $doc.OfficeApp.Id
if (-not $id) { throw 'マニフェストから Id を読み取れませんでした。' }

$key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
if ($Remove) {
    Remove-ItemProperty -Path $key -Name $id -ErrorAction SilentlyContinue
    Write-Host "解除しました: $id"
} else {
    if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
    Set-ItemProperty -Path $key -Name $id -Value $path
    Write-Host "登録しました: $id -> $path"
    Write-Host 'Excel を再起動してください。'
}
