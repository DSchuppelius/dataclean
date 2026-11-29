# Setzt Vorher und Entwurf nebeneinander.
param([string]$Theme, [string]$Name, [string]$Out)
Add-Type -AssemblyName System.Drawing
$dir = (Resolve-Path "$PSScriptRoot\..\..\artifacts\design-entwurf").Path
$a = [System.Drawing.Image]::FromFile("$dir\vorher-$Theme-$Name.png")
$b = [System.Drawing.Image]::FromFile("$dir\entwurf-$Theme-$Name.png")
$gap = 24; $label = 34
$canvas = New-Object System.Drawing.Bitmap(($a.Width + $b.Width + 3 * $gap), ([Math]::Max($a.Height, $b.Height) + $label + 2 * $gap))
$g = [System.Drawing.Graphics]::FromImage($canvas)
$g.Clear([System.Drawing.Color]::FromArgb(70, 72, 76))
$font = New-Object System.Drawing.Font("Segoe UI Semibold", 13)
$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
$g.DrawString("Vorher", $font, [System.Drawing.Brushes]::White, $gap, 10)
$g.DrawString("Entwurf", $font, [System.Drawing.Brushes]::White, (2 * $gap + $a.Width), 10)
$g.DrawImage($a, $gap, ($gap + $label - 10), $a.Width, $a.Height)
$g.DrawImage($b, (2 * $gap + $a.Width), ($gap + $label - 10), $b.Width, $b.Height)
$canvas.Save("$dir\$Out.png", [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $canvas.Dispose(); $a.Dispose(); $b.Dispose()
"$Out.png"
