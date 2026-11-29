# Gemeinsame Pfade und der Build für die Skripte in diesem Ordner.
#
# Gebaut und ausgeführt wird unter artifacts\design-entwurf\harness. Der Ordner ist von Git
# ausgenommen, und Preview.exe verweigert Löschtests außerhalb davon.
$repo = (Resolve-Path "$PSScriptRoot\..\..").Path
$shots = Join-Path $repo 'artifacts\design-entwurf'
$work = Join-Path $shots 'harness'
New-Item -ItemType Directory -Force -Path $work | Out-Null

function Resolve-BuildTool([string]$Pattern) {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    $path = if (Test-Path $vswhere) { & $vswhere -latest -requires Microsoft.Component.MSBuild -find $Pattern | Select-Object -First 1 }
    if (-not $path) { throw "Nicht gefunden: $Pattern. Bitte Visual Studio oder die Build Tools installieren." }
    $path
}

# Baut die App in den Arbeitsordner (nicht nach bin\, das eine laufende Instanz sperren kann)
# und daneben das Vorschauprogramm. Liefert $false, wenn etwas nicht gebaut wurde.
function Build-Preview {
    $msbuild = Resolve-BuildTool 'MSBuild\**\Bin\MSBuild.exe'
    $csc = Resolve-BuildTool 'MSBuild\**\Bin\Roslyn\csc.exe'
    & $msbuild "$repo\DataClean.csproj" -nologo -v:m -p:Configuration=Debug "-p:OutDir=$work\app\" -t:Build 2>&1 | Select-String ' error |warning CS'
    if ($LASTEXITCODE -ne 0) { 'App nicht gebaut'; return $false }
    Copy-Item "$work\app\DataClean.exe", "$work\app\DataClean.pdb" $work -Force
    & $csc -nologo -target:winexe "-out:$work\Preview.exe" "-r:$work\DataClean.exe" -r:System.Windows.Forms.dll -r:System.Drawing.dll -r:System.dll -r:System.Core.dll "$PSScriptRoot\Preview.cs" 2>&1 | Select-String 'error'
    if ($LASTEXITCODE -ne 0) { 'Vorschauprogramm nicht gebaut'; return $false }
    $true
}

# Startet Preview.exe mit einer Zeitgrenze und gibt aus, was es meldet.
function Invoke-Preview([string[]]$Arguments, [string]$Name, [int]$TimeoutMs = 40000) {
    $output = Join-Path $work 'o.txt'
    $process = Start-Process -FilePath "$work\Preview.exe" -WorkingDirectory $work -ArgumentList $Arguments -PassThru -RedirectStandardOutput $output
    if (-not $process.WaitForExit($TimeoutMs)) {
        Stop-Process -Id $process.Id -Force
        "$Name HÄNGT"
    } else {
        Get-Content $output -Encoding UTF8 | Where-Object { $_ -ne 'Main endet' }
        if ($process.ExitCode -ne 0) { '  {0}: Exit=0x{1:X8}' -f $Name, $process.ExitCode }
    }
    Remove-Item $output -ErrorAction SilentlyContinue
}
