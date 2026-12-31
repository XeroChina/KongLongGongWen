#Requires -Version 5.1
<#
.SYNOPSIS
    离线生成小恐龙公文排版助手深灰单色线性图标集（纯 PowerShell + System.Drawing）。
.DESCRIPTION
    统一深灰 #3C4043、透明背景 PNG、圆角端点/连接、大按钮 32x32（描边 2.0px）、小按钮 16x16（描边 1.5px）。
    所有图标使用同一套 16 单位矢量坐标系绘制，输出到 src/Resources，统一 icon_ 前缀。
#>
[CmdletBinding()]
param(
    [string]$OutputDir = ''
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$script:IconColor = [System.Drawing.Color]::FromArgb(60, 64, 67)
$script:GeneratedCount = 0

if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $scriptDir = $PSScriptRoot
    if ([string]::IsNullOrWhiteSpace($scriptDir)) {
        $scriptDir = Split-Path -Parent $PSCommandPath
    }
    $repoRoot = Split-Path -Parent $scriptDir
    $OutputDir = Join-Path $repoRoot 'src\Resources'
}
if (-not (Test-Path -LiteralPath $OutputDir)) {
    New-Item -Path $OutputDir -ItemType Directory -Force | Out-Null
}
$script:OutputDir = (Resolve-Path -LiteralPath $OutputDir).Path

function Draw-Polyline {
    param($G, $Pen, [single[]]$Coords)
    $count = [int]($Coords.Length / 2)
    $points = New-Object 'System.Drawing.PointF[]' $count
    for ($i = 0; $i -lt $count; $i++) {
        $points[$i] = New-Object System.Drawing.PointF([single]$Coords[$i * 2], [single]$Coords[$i * 2 + 1])
    }
    if ($count -ge 2) {
        $G.DrawLines($Pen, $points)
    }
}

function Draw-Polygon {
    param($G, $Pen, [single[]]$Coords)
    $count = [int]($Coords.Length / 2)
    $points = New-Object 'System.Drawing.PointF[]' $count
    for ($i = 0; $i -lt $count; $i++) {
        $points[$i] = New-Object System.Drawing.PointF([single]$Coords[$i * 2], [single]$Coords[$i * 2 + 1])
    }
    if ($count -ge 3) {
        $G.DrawPolygon($Pen, $points)
    }
}

function Draw-Line {
    param($G, $Pen, [single]$X1, [single]$Y1, [single]$X2, [single]$Y2)
    $G.DrawLine($Pen, $X1, $Y1, $X2, $Y2)
}

function Draw-Rect {
    param($G, $Pen, [single]$X, [single]$Y, [single]$W, [single]$H)
    $G.DrawRectangle($Pen, $X, $Y, $W, $H)
}

function Draw-RoundRect {
    param($G, $Pen, [single]$X, [single]$Y, [single]$W, [single]$H, [single]$R)
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    try {
        $d = $R * 2
        $path.AddArc($X, $Y, $d, $d, 180, 90)
        $path.AddArc($X + $W - $d, $Y, $d, $d, 270, 90)
        $path.AddArc($X + $W - $d, $Y + $H - $d, $d, $d, 0, 90)
        $path.AddArc($X, $Y + $H - $d, $d, $d, 90, 90)
        $path.CloseFigure()
        $G.DrawPath($Pen, $path)
    }
    finally {
        $path.Dispose()
    }
}

function Draw-Ellipse {
    param($G, $Pen, [single]$X, [single]$Y, [single]$W, [single]$H)
    $G.DrawEllipse($Pen, $X, $Y, $W, $H)
}

function Draw-Arc {
    param($G, $Pen, [single]$X, [single]$Y, [single]$W, [single]$H, [single]$Start, [single]$Sweep)
    $G.DrawArc($Pen, $X, $Y, $W, $H, $Start, $Sweep)
}

function Draw-Star {
    param($G, $Pen, [single]$Cx, [single]$Cy, [single]$Outer, [single]$Inner)
    $points = New-Object 'System.Drawing.PointF[]' 10
    for ($i = 0; $i -lt 10; $i++) {
        $radius = if ($i % 2 -eq 0) { $Outer } else { $Inner }
        $angle = -[Math]::PI / 2 + $i * [Math]::PI / 5
        $points[$i] = New-Object System.Drawing.PointF(
            [single]($Cx + $radius * [Math]::Cos($angle)),
            [single]($Cy + $radius * [Math]::Sin($angle)))
    }
    $G.DrawPolygon($Pen, $points)
}

function Fill-Dot {
    param($G, $Brush, [single]$Cx, [single]$Cy, [single]$R)
    $G.FillEllipse($Brush, $Cx - $R, $Cy - $R, $R * 2, $R * 2)
}

function New-Icon {
    param([string]$Name, [int]$Size, [scriptblock]$Draw)
    $bitmap = New-Object System.Drawing.Bitmap($Size, $Size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bitmap)
    try {
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $scale = $Size / 16.0
        $g.ScaleTransform([single]$scale, [single]$scale)
        $strokeWorld = if ($Size -ge 32) { 2.0 / $scale } else { 1.5 / $scale }
        $pen = New-Object System.Drawing.Pen($script:IconColor, [single]$strokeWorld)
        $pen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
        $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
        $pen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
        $brush = New-Object System.Drawing.SolidBrush($script:IconColor)
        try {
            & $Draw $g $pen $brush
            $path = Join-Path $script:OutputDir $Name
            $bitmap.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
            $script:GeneratedCount++
        }
        finally {
            $brush.Dispose()
            $pen.Dispose()
        }
    }
    finally {
        $g.Dispose()
        $bitmap.Dispose()
    }
}

# ============ 7 个大按钮图标 32x32 ============

New-Icon -Name 'icon_auto_format_32.png' -Size 32 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 3 1.5 8.5 13 1.2
    Draw-Line $g $pen 5 5 9.5 5
    Draw-Line $g $pen 5 7.5 9.5 7.5
    Draw-Line $g $pen 5 10 8.5 10
    Draw-Line $g $pen 12.5 1.8 12.5 6.2
    Draw-Line $g $pen 10.3 4 14.7 4
    Draw-Line $g $pen 11 2.5 14 5.5
}

New-Icon -Name 'icon_body_text_32.png' -Size 32 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 2 3 2 13
    Draw-Line $g $pen 4.5 3.5 14 3.5
    Draw-Line $g $pen 4.5 6.5 14 6.5
    Draw-Line $g $pen 6.5 9.5 14 9.5
    Draw-Line $g $pen 6.5 12.5 12 12.5
}

New-Icon -Name 'icon_red_header_32.png' -Size 32 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2.5 1.5 11 13 1.2
    Draw-Star $g $pen 8 3.6 1.7 0.75
    Draw-Line $g $pen 4.5 6.2 11.5 6.2
    Draw-Line $g $pen 4.5 8.8 11.5 8.8
    Draw-Line $g $pen 4.5 11.2 9.5 11.2
}

New-Icon -Name 'icon_table_format_32.png' -Size 32 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2 2.5 12 11 1
    Draw-Line $g $pen 2 6 14 6
    Draw-Line $g $pen 2 9.5 14 9.5
    Draw-Line $g $pen 6 2.5 6 13.5
    Draw-Line $g $pen 10.5 2.5 10.5 13.5
}

New-Icon -Name 'icon_audit_32.png' -Size 32 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2 1.5 8.5 11.5 1
    Draw-Line $g $pen 4 4.5 8.5 4.5
    Draw-Line $g $pen 4 7 8.5 7
    Draw-Line $g $pen 4 9.5 7 9.5
    Draw-Ellipse $g $pen 8.2 8.2 5.2 5.2
    Draw-Line $g $pen 12.4 12.4 14.6 14.6
}

New-Icon -Name 'icon_export_32.png' -Size 32 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(2,9.5, 2,14, 14,14, 14,9.5)
    Draw-Line $g $pen 8 11.5 8 2.2
    Draw-Polyline $g $pen @(5.2,5, 8,2.2, 10.8,5)
}

New-Icon -Name 'icon_settings_32.png' -Size 32 -Draw {
    param($g, $pen, $brush)
    Draw-Ellipse $g $pen 4.6 4.6 6.8 6.8
    Draw-Ellipse $g $pen 6.8 6.8 2.4 2.4
    Draw-Line $g $pen 8 1.5 8 3.7
    Draw-Line $g $pen 8 12.3 8 14.5
    Draw-Line $g $pen 1.5 8 3.7 8
    Draw-Line $g $pen 12.3 8 14.5 8
    Draw-Line $g $pen 3.4 3.4 4.9 4.9
    Draw-Line $g $pen 11.1 11.1 12.6 12.6
    Draw-Line $g $pen 12.6 3.4 11.1 4.9
    Draw-Line $g $pen 4.9 11.1 3.4 12.6
}

# ============ 小按钮图标 16x16 ============

New-Icon -Name 'icon_margin_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2.5 1.5 11 13 1
    Draw-Rect $g $pen 5.2 4.2 5.6 7.6
    Draw-Line $g $pen 5.2 2.8 5.2 3.6
    Draw-Line $g $pen 10.8 2.8 10.8 3.6
    Draw-Line $g $pen 5.2 12.4 5.2 13.2
    Draw-Line $g $pen 10.8 12.4 10.8 13.2
}

New-Icon -Name 'icon_indent_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 5 3.5 14 3.5
    Draw-Line $g $pen 5 7.5 14 7.5
    Draw-Line $g $pen 5 11.5 14 11.5
    Draw-Line $g $pen 1.5 7.5 4.2 7.5
    Draw-Polyline $g $pen @(3,6.2, 4.3,7.5, 3,8.8)
}

New-Icon -Name 'icon_line_spacing_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 2 3.8 14 3.8
    Draw-Line $g $pen 2 12.2 14 12.2
    Draw-Line $g $pen 8 4.8 8 11.2
    Draw-Polyline $g $pen @(6.7,6.1, 8,4.8, 9.3,6.1)
    Draw-Polyline $g $pen @(6.7,9.9, 8,11.2, 9.3,9.9)
}

New-Icon -Name 'icon_title_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 3 3.2 13 3.2
    Draw-Line $g $pen 8 3.2 8 12.5
    Draw-Line $g $pen 5.5 12.5 10.5 12.5
}

New-Icon -Name 'icon_subtitle_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 4.8 3 11.2 3
    Draw-Line $g $pen 8 3 8 7.5
    Draw-Line $g $pen 2.5 10.2 13.5 10.2
    Draw-Line $g $pen 4 13 12 13
}

New-Icon -Name 'icon_inline_heading_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 2 5 8 5
    Draw-Line $g $pen 2 7 8 7
    Draw-Line $g $pen 8 5 14 5
    Draw-Line $g $pen 2 10.2 14 10.2
    Draw-Line $g $pen 2 13 11 13
}

New-Icon -Name 'icon_title1_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(4.5,4, 4.5,11)
    Draw-Line $g $pen 4.5 4 3 5.2
    Draw-Line $g $pen 2.8 11 6.2 11
    Draw-Line $g $pen 8 5 14 5
    Draw-Line $g $pen 8 9 13 9
}

New-Icon -Name 'icon_title2_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(3,4.4, 4.1,3.2, 5.6,3.2, 6.4,4.4, 6,5.8, 3,10.6, 6.6,10.6)
    Draw-Line $g $pen 8.2 5 14 5
    Draw-Line $g $pen 8.2 9 13 9
}

New-Icon -Name 'icon_title3_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(3.2,3.6, 4.6,3, 5.8,3.4, 6.3,4.6, 5.6,5.8, 4.4,6.5, 5.8,7.2, 6.4,8.6, 5.8,10, 4.5,10.6, 3.2,10)
    Draw-Line $g $pen 8.2 5 14 5
    Draw-Line $g $pen 8.2 9 13 9
}

New-Icon -Name 'icon_title4_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(5.6,3, 2.6,8.6, 7,8.6)
    Draw-Line $g $pen 5.6 3 5.6 11.4
    Draw-Line $g $pen 8.4 5 14 5
    Draw-Line $g $pen 8.4 9 13 9
}

New-Icon -Name 'icon_renumber_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Arc $g $pen 2.2 2.2 11.6 11.6 -70 300
    Draw-Polyline $g $pen @(10.8,2.6, 12.8,5.2, 9.4,5.8)
    Draw-Polyline $g $pen @(8,5.5, 8,10.5)
    Draw-Line $g $pen 8 5.5 6.6 6.7
    Draw-Line $g $pen 6.3 10.5 9.7 10.5
}

New-Icon -Name 'icon_style_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 12.2 2.2 7.2 8.6
    Draw-Polyline $g $pen @(7.2,8.6, 5.4,10.2, 4.4,12.2, 3,13.6)
    Draw-Polyline $g $pen @(7.2,8.6, 6.4,11.2, 5.2,12.8)
    Draw-Line $g $pen 4.4 12.2 5.2 12.8
}

New-Icon -Name 'icon_red_line_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 2 11.6 14 11.6
    Draw-Line $g $pen 8 2.4 8 7.6
    Draw-Line $g $pen 5.2 5 10.8 5
    Draw-Line $g $pen 6.4 3.2 9.6 6.8
    Draw-Line $g $pen 9.6 3.2 6.4 6.8
}

New-Icon -Name 'icon_banji_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 3 3.5 13 3.5
    Draw-Line $g $pen 3 6 10.5 6
    Draw-Rect $g $pen 2 9.2 12 4.6
    Draw-Line $g $pen 2 11.5 14 11.5
    Draw-Line $g $pen 6 9.2 6 13.8
}

New-Icon -Name 'icon_page_number_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 3 1.5 10 13 1
    Draw-Line $g $pen 5.5 4.5 10.5 4.5
    Draw-Line $g $pen 5.5 7 10.5 7
    Draw-Line $g $pen 4.5 12 6.2 12
    Draw-Line $g $pen 8 9.6 8 12
    Draw-Line $g $pen 9.8 12 11.5 12
}

New-Icon -Name 'icon_symbol_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Star $g $pen 8 8.2 5.6 2.5
}

New-Icon -Name 'icon_attachment_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(11,3.4, 11,10.4, 9.4,12.4, 7,12.4, 5,10.4, 5,4.6, 6.6,2.6, 8.4,2.6, 9.6,4.4, 9.6,9.6, 8.5,10.6, 7.6,9.6, 7.6,5)
}

New-Icon -Name 'icon_seal_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Ellipse $g $pen 2.8 2.2 10.4 10.4
    Draw-Star $g $pen 8 7.4 3.2 1.4
    Draw-Line $g $pen 4 14 12 14
}

New-Icon -Name 'icon_table_header_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2 2.6 12 10.8 0.8
    Draw-Line $g $pen 2 6.4 14 6.4
    Draw-Line $g $pen 6 6.4 6 13.4
    Draw-Line $g $pen 10 6.4 10 13.4
    Draw-Line $g $pen 4.2 4.5 11.8 4.5
}

New-Icon -Name 'icon_table_fit_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Rect $g $pen 3.2 3 9.6 10
    Draw-Line $g $pen 8 3 8 13
    Draw-Line $g $pen 1.2 8 3.2 8
    Draw-Polyline $g $pen @(2.2,7, 1.2,8, 2.2,9)
    Draw-Line $g $pen 12.8 8 14.8 8
    Draw-Polyline $g $pen @(13.8,7, 14.8,8, 13.8,9)
}

New-Icon -Name 'icon_image_center_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2 3 12 10 1
    Draw-Polyline $g $pen @(3.4,11.2, 6.2,7.4, 8.2,9.4, 10.2,6.4, 12.6,11.2)
    Draw-Ellipse $g $pen 9.6 4.6 1.8 1.8
}

New-Icon -Name 'icon_clean_final_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 13 2.2 8.2 8.2
    Draw-Polyline $g $pen @(8.2,8.2, 4.6,11.4, 3.2,13.8)
    Draw-Line $g $pen 4.6 11.4 8.8 13.2
    Draw-Line $g $pen 6 9.8 6.2 13.4
    Draw-Line $g $pen 7.2 8.8 10.2 11.8
}

New-Icon -Name 'icon_font_change_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(2.2,12, 4.4,4, 6.6,12)
    Draw-Line $g $pen 3.1 9.2 5.7 9.2
    Draw-Line $g $pen 7.8 8 14 8
    Draw-Polyline $g $pen @(12.4,6.4, 14,8, 12.4,9.6)
}

New-Icon -Name 'icon_cleanup_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(2.4,10.6, 8.8,3.4, 13,7.6, 6.8,13.8, 3.4,13.8, 2.4,10.6)
    Draw-Line $g $pen 6.2 7 10.4 11.2
    Draw-Line $g $pen 6.8 13.8 13.6 13.8
}

New-Icon -Name 'icon_batch_pdf_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(4.8,3.8, 4.8,1.8, 12.4,1.8, 12.4,9.8, 10.8,9.8)
    Draw-RoundRect $g $pen 2.4 3.8 8.4 10.4 0.8
    Draw-Line $g $pen 4.4 6.4 8.8 6.4
    Draw-Line $g $pen 4.4 8.6 8.8 8.6
    Draw-Line $g $pen 4.4 10.8 7.2 10.8
}

New-Icon -Name 'icon_batch_merge_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Rect $g $pen 1.4 3.4 4.2 9.2
    Draw-Rect $g $pen 10.4 3.4 4.2 9.2
    Draw-Line $g $pen 6 8 7.8 8
    Draw-Polyline $g $pen @(7,7.1, 7.9,8, 7,8.9)
    Draw-Line $g $pen 10 8 8.2 8
    Draw-Polyline $g $pen @(9,7.1, 8.1,8, 9,8.9)
}

New-Icon -Name 'icon_batch_split_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Rect $g $pen 1.4 4.2 4 7.6
    Draw-Rect $g $pen 10.6 4.2 4 7.6
    Draw-Line $g $pen 7.2 8 5.6 8
    Draw-Polyline $g $pen @(6.4,7.1, 5.5,8, 6.4,8.9)
    Draw-Line $g $pen 8.8 8 10.4 8
    Draw-Polyline $g $pen @(9.6,7.1, 10.5,8, 9.6,8.9)
}

New-Icon -Name 'icon_quick_print_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Rect $g $pen 2.2 6 11.6 5.8
    Draw-Polyline $g $pen @(4.8,6, 4.8,2.2, 11.2,2.2, 11.2,6)
    Draw-Rect $g $pen 4.8 9.4 6.4 4.4
    Draw-Line $g $pen 6.2 11.2 9.8 11.2
    Fill-Dot $g $brush 11.4 7.6 0.55
}

New-Icon -Name 'icon_protect_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 3.2 7 9.6 6.6 1
    Draw-Arc $g $pen 4.8 2.2 6.4 8 180 180
    Draw-Line $g $pen 4.8 6 4.8 7.2
    Draw-Line $g $pen 11.2 6 11.2 7.2
    Draw-Ellipse $g $pen 7.2 9 1.6 1.6
    Draw-Line $g $pen 8 10.4 8 12
}

New-Icon -Name 'icon_encrypt_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Ellipse $g $pen 1.8 5.4 5 5
    Draw-Line $g $pen 6.8 8 14 8
    Draw-Line $g $pen 10.8 8 10.8 10.4
    Draw-Line $g $pen 13 8 13 10
}

New-Icon -Name 'icon_preset_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Line $g $pen 2 4 14 4
    Draw-Line $g $pen 2 8 14 8
    Draw-Line $g $pen 2 12 14 12
    Fill-Dot $g $brush 5 4 1.5
    Fill-Dot $g $brush 10.5 8 1.5
    Fill-Dot $g $brush 6.5 12 1.5
}

New-Icon -Name 'icon_template_repo_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(2,13, 2,4.2, 6,4.2, 7.4,5.8, 14,5.8, 14,13, 2,13)
    Draw-Line $g $pen 5 8 11 8
    Draw-Line $g $pen 5 10.4 9 10.4
}

New-Icon -Name 'icon_script_about_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(5.6,4, 2,8, 5.6,12)
    Draw-Polyline $g $pen @(10.4,4, 14,8, 10.4,12)
    Draw-Line $g $pen 9.2 3 6.8 13
}

New-Icon -Name 'icon_speak_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(2,6, 4.8,6, 7.8,3.4, 7.8,12.6, 4.8,10, 2,10, 2,6)
    Draw-Arc $g $pen 6.6 5 5.6 6 -60 120
    Draw-Arc $g $pen 8.2 3.2 6.4 9.6 -55 110
}

New-Icon -Name 'icon_open_folder_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-Polyline $g $pen @(2,13, 2,4.4, 6,4.4, 7.4,6, 14,6, 14,13, 2,13)
    Draw-Line $g $pen 5 9.2 11 9.2
    Draw-Polyline $g $pen @(9.4,7.8, 11,9.2, 9.4,10.6)
}

New-Icon -Name 'icon_red_header_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2.5 1.5 11 13 1.2
    Draw-Star $g $pen 8 3.6 1.7 0.75
    Draw-Line $g $pen 4.5 6.2 11.5 6.2
    Draw-Line $g $pen 4.5 8.8 11.5 8.8
    Draw-Line $g $pen 4.5 11.2 9.5 11.2
}

New-Icon -Name 'icon_table_format_16.png' -Size 16 -Draw {
    param($g, $pen, $brush)
    Draw-RoundRect $g $pen 2 2.5 12 11 1
    Draw-Line $g $pen 2 6 14 6
    Draw-Line $g $pen 2 9.5 14 9.5
    Draw-Line $g $pen 6 2.5 6 13.5
    Draw-Line $g $pen 10.5 2.5 10.5 13.5
}

Write-Host ("已生成 {0} 个图标 -> {1}" -f $script:GeneratedCount, $script:OutputDir) -ForegroundColor Green
