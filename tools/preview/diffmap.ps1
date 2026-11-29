# Markiert abweichende Pixel rot und listet zusammenhängende Bereiche (Raster 16 px).
param([string]$Name = "dark-1-laeuft", [string]$A = "entwurf", [string]$B = "final")
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
public static class DiffMap {
    public static void Run(string a, string b, string o) {
        using (var x = new Bitmap(a)) using (var y = new Bitmap(b)) using (var m = new Bitmap(x)) {
            int cell = 16, cols = x.Width / cell + 1, rows = x.Height / cell + 1;
            var hits = new int[cols, rows];
            for (int i = 0; i < x.Width; i++) for (int j = 0; j < x.Height; j++) {
                if (x.GetPixel(i, j).ToArgb() != y.GetPixel(i, j).ToArgb()) { hits[i / cell, j / cell]++; m.SetPixel(i, j, Color.Red); }
            }
            m.Save(o, ImageFormat.Png);
            var seen = new bool[cols, rows];
            for (int c = 0; c < cols; c++) for (int r = 0; r < rows; r++) {
                if (hits[c, r] == 0 || seen[c, r]) continue;
                int l = c, t = r, ri = c, bo = r, sum = 0;
                var st = new Stack<Point>(); st.Push(new Point(c, r)); seen[c, r] = true;
                while (st.Count > 0) {
                    var p = st.Pop(); sum += hits[p.X, p.Y];
                    l = Math.Min(l, p.X); ri = Math.Max(ri, p.X); t = Math.Min(t, p.Y); bo = Math.Max(bo, p.Y);
                    for (int dx = -1; dx <= 1; dx++) for (int dy = -1; dy <= 1; dy++) {
                        int nx = p.X + dx, ny = p.Y + dy;
                        if (nx >= 0 && ny >= 0 && nx < cols && ny < rows && hits[nx, ny] > 0 && !seen[nx, ny]) { seen[nx, ny] = true; st.Push(new Point(nx, ny)); }
                    }
                }
                Console.WriteLine("  x {0,4}-{1,4}  y {2,4}-{3,4}  {4,6} Pixel", l * cell, ri * cell + cell - 1, t * cell, bo * cell + cell - 1, sum);
            }
        }
    }
}
"@
$dir = (Resolve-Path "$PSScriptRoot\..\..\artifacts\design-entwurf").Path
"$Name :"
[DiffMap]::Run("$dir\$A-$Name.png", "$dir\$B-$Name.png", "$dir\diff-$Name.png")
