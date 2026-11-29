# Vergleicht zwei Bildserien Pixel für Pixel und nennt den Bereich, in dem sie sich unterscheiden.
param([string]$A = "entwurf", [string]$B = "final")
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System.Drawing;
public static class PixelDiff {
    public static string Compare(string a, string b) {
        using (var x = new Bitmap(a)) using (var y = new Bitmap(b)) {
            if (x.Size != y.Size) return "Größe abweichend: " + x.Size + " / " + y.Size;
            int count = 0, left = int.MaxValue, top = int.MaxValue, right = -1, bottom = -1;
            for (int i = 0; i < x.Width; i++) for (int j = 0; j < x.Height; j++) {
                if ((i < 8 || i >= x.Width - 8) && (j < 8 || j >= x.Height - 8)) continue; // Abgerundete Ecken zeigen den Desktop.
                if (x.GetPixel(i, j).ToArgb() != y.GetPixel(i, j).ToArgb()) {
                    count++;
                    if (i < left) left = i; if (i > right) right = i;
                    if (j < top) top = j; if (j > bottom) bottom = j;
                }
            }
            return count == 0 ? "identisch" : count + " Pixel, Bereich x " + left + "-" + right + ", y " + top + "-" + bottom;
        }
    }
}
"@
$dir = (Resolve-Path "$PSScriptRoot\..\..\artifacts\design-entwurf").Path
Get-ChildItem $dir -Filter "$A-*.png" | ForEach-Object {
    $other = Join-Path $dir ($_.Name -replace "^$A-", "$B-")
    if (Test-Path $other) { "{0,-22} {1}" -f ($_.BaseName -replace "^$A-", ""), [PixelDiff]::Compare($_.FullName, $other) }
}
