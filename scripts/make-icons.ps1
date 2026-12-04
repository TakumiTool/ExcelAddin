<#
  リボン用アイコン（16/32/80 px）とアドインのロゴを web\assets に生成する。
  使い方: powershell -ExecutionPolicy Bypass -File .\scripts\make-icons.ps1
#>
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$out = Join-Path (Split-Path $PSScriptRoot) 'web\assets'
New-Item -ItemType Directory -Force $out | Out-Null

# 名前 = 文字, 背景色, フォント
$icons = [ordered]@{
    pdf       = @('PDF', '#C43E1C', 'Segoe UI')
    image     = @('画', '#0F6CBD', 'Meiryo UI')
    formulas  = @('fx', '#107C41', 'Segoe UI')
    blanks    = @('□', '#605E5C', 'Meiryo UI')
    colored   = @('■', '#D69500', 'Meiryo UI')
    samefill  = @('背', '#CA5010', 'Meiryo UI')
    fontcolor = @('A', '#D13438', 'Segoe UI')
    fontsize  = @('Aa', '#5C2E91', 'Segoe UI')
    copy      = @('複', '#0078D4', 'Meiryo UI')
    paste     = @('貼', '#0078D4', 'Meiryo UI')
    pasteh    = @('→', '#0078D4', 'Segoe UI Symbol')
    pastev    = @('↓', '#0078D4', 'Segoe UI Symbol')
    undo      = @('↶', '#605E5C', 'Segoe UI Symbol')
    warp      = @('⇒', '#107C41', 'Segoe UI Symbol')
    back      = @('⇐', '#107C41', 'Segoe UI Symbol')
    logo      = @('便', '#107C41', 'Meiryo UI')
}

function New-Icon([string]$text, [string]$color, [string]$fontName, [int]$size, [string]$path) {
    $bmp = New-Object Drawing.Bitmap $size, $size
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([Drawing.Color]::Transparent)

    # 角丸の背景
    $r = [Math]::Max(2, [int]($size * 0.18))
    $rect = New-Object Drawing.Rectangle 0, 0, ($size - 1), ($size - 1)
    $gp = New-Object Drawing.Drawing2D.GraphicsPath
    $gp.AddArc($rect.X, $rect.Y, $r * 2, $r * 2, 180, 90)
    $gp.AddArc($rect.Right - $r * 2, $rect.Y, $r * 2, $r * 2, 270, 90)
    $gp.AddArc($rect.Right - $r * 2, $rect.Bottom - $r * 2, $r * 2, $r * 2, 0, 90)
    $gp.AddArc($rect.X, $rect.Bottom - $r * 2, $r * 2, $r * 2, 90, 90)
    $gp.CloseFigure()
    $brush = New-Object Drawing.SolidBrush ([Drawing.ColorTranslator]::FromHtml($color))
    $g.FillPath($brush, $gp)

    # 文字
    $scale = switch ($text.Length) { 1 { 0.62 } 2 { 0.48 } default { 0.34 } }
    $font = New-Object Drawing.Font $fontName, ([float]($size * $scale)), ([Drawing.FontStyle]::Bold), ([Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat
    $sf.Alignment = [Drawing.StringAlignment]::Center
    $sf.LineAlignment = [Drawing.StringAlignment]::Center
    $rf = New-Object Drawing.RectangleF 0, ([float]($size * 0.03)), $size, $size
    $g.DrawString($text, $font, [Drawing.Brushes]::White, $rf, $sf)

    $bmp.Save($path, [Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose(); $bmp.Dispose(); $font.Dispose(); $brush.Dispose(); $gp.Dispose()
}

foreach ($name in $icons.Keys) {
    $spec = $icons[$name]
    $sizes = if ($name -eq 'logo') { 16, 32, 64, 80, 128 } else { 16, 32, 80 }
    foreach ($s in $sizes) {
        New-Icon $spec[0] $spec[1] $spec[2] $s (Join-Path $out "$name-$s.png")
    }
}
Write-Host "icons -> $out"
