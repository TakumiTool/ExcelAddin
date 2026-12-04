<#
  ExcelTools.xlam をソースから生成するビルドスクリプト

  使い方:  powershell -ExecutionPolicy Bypass -File .\build.ps1

  ・Excel を自動操作して VBA モジュールとフォームを組み込み、dist\ExcelTools.xlam を作る。
  ・VBA プロジェクトを外部から操作するため、ビルド中だけ
    「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にし、終了後に元へ戻す。
#>
[CmdletBinding()]
param(
    [string]$Output
)
$ErrorActionPreference = 'Stop'

$root     = $PSScriptRoot
if (-not $Output) { $Output = Join-Path $root 'dist\ExcelTools.xlam' }
$modules  = Join-Path $root 'src\modules'
$forms    = Join-Path $root 'src\forms'
$uiXml    = Join-Path $root 'src\customUI\customUI14.xml'
$builder  = Join-Path $root 'build\FormBuilder.bas'

function Read-Source([string]$path) {
    $text = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
    return ($text -replace "`r?`n", "`r`n")
}

function Set-ModuleCode($component, [string]$code) {
    $cm = $component.CodeModule
    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
    $cm.AddFromString($code)
}

New-Item -ItemType Directory -Force (Split-Path $Output) | Out-Null
if (Test-Path $Output) { Remove-Item $Output -Force }

# --- VBOM アクセスを一時的に許可 -------------------------------------------
$secKey = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
if (-not (Test-Path $secKey)) { New-Item $secKey -Force | Out-Null }
$origVbom = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord

Add-Type -Namespace Win32 -Name Proc -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
$existing = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })

$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$excelPid = 0
    [void][Win32.Proc]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    if ($existing -contains $excelPid) {
        $excel = $null   # 既に開いている Excel に接続してしまった場合は触らない
        throw '起動中の Excel に接続されました。Excel をすべて閉じてから再実行してください。'
    }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    $wb  = $excel.Workbooks.Add()
    $vbp = $wb.VBProject
    $vbp.Name = 'ExcelTools'

    # 標準モジュール
    foreach ($f in Get-ChildItem $modules -Filter *.bas | Sort-Object Name) {
        Write-Host "module : $($f.BaseName)"
        $c = $vbp.VBComponents.Add(1)
        $c.Name = $f.BaseName
        Set-ModuleCode $c (Read-Source $f.FullName)
    }

    # フォームのレイアウト生成
    Write-Host 'forms  : building layout'
    $b = $vbp.VBComponents.Add(1)
    $b.Name = 'FormBuilder'
    Set-ModuleCode $b (Read-Source $builder)
    $excel.Run("'$($wb.Name)'!FormBuilder.BuildForms")
    $vbp.VBComponents.Remove($b)

    # フォームのコード
    foreach ($f in Get-ChildItem $forms -Filter *.vba) {
        Write-Host "form   : $($f.BaseName)"
        Set-ModuleCode $vbp.VBComponents.Item($f.BaseName) (Read-Source $f.FullName)
    }

    $wb.SaveAs($Output, 55)   # xlOpenXMLAddIn
    $wb.Close($false)
}
finally {
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        $excel = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        # Excel は終了時に信頼設定をレジストリへ書き戻すため、終了を待ってから元に戻す
        if ($excelPid -gt 0) {
            $p = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
            if ($p -and -not $p.WaitForExit(30000)) { Write-Warning 'Excel の終了を待てませんでした' }
        }
    }
    if ($null -eq $origVbom) {
        Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue
    } else {
        Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $origVbom -Type DWord
    }
}

# --- リボン定義 (customUI14.xml) を埋め込む -----------------------------------
Write-Host 'ribbon : injecting customUI14.xml'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = New-Object Text.UTF8Encoding($false)
$zip = [IO.Compression.ZipFile]::Open($Output, [IO.Compression.ZipArchiveMode]::Update)
try {
    $entry = $zip.CreateEntry('customUI/customUI14.xml')
    $s = $entry.Open()
    $bytes = [IO.File]::ReadAllBytes($uiXml)
    $s.Write($bytes, 0, $bytes.Length)
    $s.Close()

    $relsEntry = $zip.GetEntry('_rels/.rels')
    $reader = New-Object IO.StreamReader($relsEntry.Open())
    $rels = $reader.ReadToEnd()
    $reader.Close()
    $relsEntry.Delete()
    $rel = '<Relationship Id="rIdExcelToolsUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
    $rels = $rels.Replace('</Relationships>', "$rel</Relationships>")
    $newRels = $zip.CreateEntry('_rels/.rels')
    $w = New-Object IO.StreamWriter($newRels.Open(), $utf8)
    $w.Write($rels)
    $w.Close()
}
finally {
    $zip.Dispose()
}

Write-Host "done   : $Output"
