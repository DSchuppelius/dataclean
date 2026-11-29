# Mittelt das Blau aus dem Logo, als Ausgangswert für die Akzentfarbe.
Add-Type -AssemblyName System.Drawing
$ico = New-Object System.Drawing.Icon("$PSScriptRoot\..\..\djs-ani.ico", 128, 128)
$b = $ico.ToBitmap()
$r = 0; $g = 0; $bl = 0; $n = 0
for ($x = 0; $x -lt $b.Width; $x++) {
    for ($y = 0; $y -lt $b.Height; $y++) {
        $c = $b.GetPixel($x, $y)
        if ($c.A -gt 200 -and $c.GetSaturation() -gt 0.6 -and $c.GetHue() -gt 190 -and $c.GetHue() -lt 240 -and $c.GetBrightness() -gt 0.25) {
            $r += $c.R; $g += $c.G; $bl += $c.B; $n++
        }
    }
}
if ($n) { "Mittelwert Blau: RGB({0},{1},{2}) aus {3} Pixeln" -f [int]($r / $n), [int]($g / $n), [int]($bl / $n), $n } else { "Kein Blau gefunden" }
