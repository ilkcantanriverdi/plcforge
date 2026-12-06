# I.T logosunu (IT_logo.png) ve exe ikonunu (IT.ico) cizer. Renk/metin degisirse yeniden calistirin, sonra DERLE.ps1.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
function New-Logo([int]$size) {
    $bmp = New-Object Drawing.Bitmap $size, $size
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    $r = [Math]::Max(2, [int]($size * 0.22)); $d = $r * 2; $s = $size - 1
    $path = New-Object Drawing.Drawing2D.GraphicsPath
    $path.AddArc(0, 0, $d, $d, 180, 90); $path.AddArc($s - $d, 0, $d, $d, 270, 90)
    $path.AddArc($s - $d, $s - $d, $d, $d, 0, 90); $path.AddArc(0, $s - $d, $d, $d, 90, 90); $path.CloseFigure()
    $brush = New-Object Drawing.Drawing2D.LinearGradientBrush (New-Object Drawing.Point 0, 0), (New-Object Drawing.Point $size, $size), ([Drawing.Color]::FromArgb(18, 150, 150)), ([Drawing.Color]::FromArgb(6, 58, 72))
    $g.FillPath($brush, $path)
    # Ince "sinyal" cizgisi: otomasyon/PLC cagrisimi
    if ($size -ge 48) {
        $pen = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(90, 255, 255, 255)), ([float]($size * 0.025))
        $y = $size * 0.80; $x0 = $size * 0.18; $w = $size * 0.64
        $g.DrawLines($pen, [Drawing.PointF[]]@((New-Object Drawing.PointF $x0, $y), (New-Object Drawing.PointF ($x0 + $w * 0.3), $y), (New-Object Drawing.PointF ($x0 + $w * 0.3), ($y - $size * 0.07)), (New-Object Drawing.PointF ($x0 + $w * 0.7), ($y - $size * 0.07)), (New-Object Drawing.PointF ($x0 + $w * 0.7), $y), (New-Object Drawing.PointF ($x0 + $w), $y)))
    }
    $font = New-Object Drawing.Font 'Segoe UI', ([float]($size * 0.40)), ([Drawing.FontStyle]::Bold), ([Drawing.GraphicsUnit]::Pixel)
    $fmt = New-Object Drawing.StringFormat; $fmt.Alignment = 'Center'; $fmt.LineAlignment = 'Center'
    $g.DrawString('I.T', $font, [Drawing.Brushes]::White, (New-Object Drawing.RectangleF 0, ([float](-$size * 0.04)), $size, $size), $fmt)
    $g.Dispose(); return $bmp
}
function Get-PngBytes($bmp) { $m = New-Object IO.MemoryStream; $bmp.Save($m, [Drawing.Imaging.ImageFormat]::Png); $b = $m.ToArray(); $m.Dispose(); return ,$b }
$big = New-Logo 256; $big.Save((Join-Path $PSScriptRoot 'IT_logo.png'), [Drawing.Imaging.ImageFormat]::Png)
# ICO: PNG gomulu coklu boyut
$sizes = 16, 24, 32, 48, 64, 256
$pngs = foreach ($s in $sizes) { ,(Get-PngBytes (New-Logo $s)) }
$out = New-Object IO.MemoryStream; $w = New-Object IO.BinaryWriter $out
$w.Write([UInt16]0); $w.Write([UInt16]1); $w.Write([UInt16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $dim = if ($sizes[$i] -ge 256) { 0 } else { $sizes[$i] }
    $w.Write([byte]$dim); $w.Write([byte]$dim); $w.Write([byte]0); $w.Write([byte]0)
    $w.Write([UInt16]1); $w.Write([UInt16]32); $w.Write([UInt32]$pngs[$i].Length); $w.Write([UInt32]$offset)
    $offset += $pngs[$i].Length
}
foreach ($p in $pngs) { $w.Write($p) }
[IO.File]::WriteAllBytes((Join-Path $PSScriptRoot 'IT.ico'), $out.ToArray())
Write-Host 'Hazir: IT_logo.png, IT.ico'
