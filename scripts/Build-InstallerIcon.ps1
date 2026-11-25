# Render the existing native LIG wordmark as a multi-resolution Windows icon.
# This changes the MSI/Add or Remove Programs asset, not the Office runtime.
[CmdletBinding()]
param([string]$PreviewPath)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$repo = (Resolve-Path "$PSScriptRoot\..").Path
$frames = @()
foreach ($size in @(16,24,32,48,64,128,256)) {
    $bitmap = [Drawing.Bitmap]::new($size,$size,[Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    $background = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(0x16,0x3f,0x70))
    $border = [Drawing.Pen]::new([Drawing.Color]::FromArgb(0x16,0x3f,0x70))
    $font = [Drawing.Font]::new('Segoe UI',12,[Drawing.FontStyle]::Bold,[Drawing.GraphicsUnit]::Pixel)
    $format = [Drawing.StringFormat]::new()
    $stream = [IO.MemoryStream]::new()
    try {
        $graphics.Clear([Drawing.Color]::Transparent)
        $graphics.ScaleTransform([single]($size / 32.0),[single]($size / 32.0))
        $graphics.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $graphics.TextRenderingHint = [Drawing.Text.TextRenderingHint]::AntiAliasGridFit
        $graphics.FillRectangle($background,1,3,30,26)
        $graphics.DrawRectangle($border,1,3,29,25)
        $format.Alignment = [Drawing.StringAlignment]::Center
        $format.LineAlignment = [Drawing.StringAlignment]::Center
        $graphics.DrawString('LIG',$font,[Drawing.Brushes]::White,[Drawing.RectangleF]::new(1,3,30,26),$format)
        $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::Png)
        $frames += [pscustomobject]@{ Size=$size; Bytes=$stream.ToArray() }
        if ($PreviewPath -and $size -eq 256) { $bitmap.Save([IO.Path]::GetFullPath($PreviewPath),[Drawing.Imaging.ImageFormat]::Png) }
    } finally { $stream.Dispose(); $format.Dispose(); $font.Dispose(); $border.Dispose(); $background.Dispose(); $graphics.Dispose(); $bitmap.Dispose() }
}
$file = [IO.File]::Create((Join-Path $repo 'src\Resources\agent-office.ico'))
$writer = [IO.BinaryWriter]::new($file)
try {
    $writer.Write([uint16]0); $writer.Write([uint16]1); $writer.Write([uint16]$frames.Count)
    $offset = 6 + 16 * $frames.Count
    foreach ($frame in $frames) {
        $dimension = if ($frame.Size -eq 256) { 0 } else { $frame.Size }
        $writer.Write([byte]$dimension); $writer.Write([byte]$dimension)
        $writer.Write([byte]0); $writer.Write([byte]0)
        $writer.Write([uint16]1); $writer.Write([uint16]32)
        $writer.Write([uint32]$frame.Bytes.Length); $writer.Write([uint32]$offset)
        $offset += $frame.Bytes.Length
    }
    foreach ($frame in $frames) { $writer.Write([byte[]]$frame.Bytes) }
} finally { $writer.Dispose(); $file.Dispose() }
Write-Host 'Rendered LIG installer icon: 16,24,32,48,64,128,256 pixels.'
