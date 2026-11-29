# Baut App und Vorschau neu und prüft Start und Schließen in Hand- und Autostart.
# Die Läufe über den Start-Button schreiben in die echte Lauf-Historie; sie wird danach exakt wiederhergestellt.
param([string]$Only, [switch]$FlowsOnly)
. "$PSScriptRoot\common.ps1"
if (-not (Build-Preview)) { return }

# Die Prüfungen vergleichen deutsche Texte.
$env:DATACLEAN_PREVIEW_LANG = $null

$history = "$env:APPDATA\DataClean\history.json"
$backup = "$work\history.backup.json"
$hadHistory = Test-Path $history
if ($hadHistory) { Copy-Item $history $backup -Force }
$before = if ($hadHistory) { (Get-FileHash $history).Hash } else { '' }

try {
    foreach ($scenario in 'manual', 'decline', 'auto') {
        if ($Only -and $Only -ne $scenario) { continue }
        "--- Ablauf: $scenario"
        Invoke-Preview @('flow', $scenario) $scenario 90000
    }
    $cases = @(
        @('auto', 'finish'), @('auto', 'cancel'), @('auto', 'skip'), @('auto', 'confirm-yes'),
        @('manual', 'finish'), @('manual', 'cancel'), @('manual', 'skip'), @('manual', 'confirm-yes'), @('manual', 'confirm-no')
    )
    '--- Schliessen'
    foreach ($case in $cases) {
        if ($FlowsOnly -or ($Only -and $case[1] -ne $Only)) { continue }
        Invoke-Preview @('closing', $case[0], $case[1]) ($case -join '/') 90000
    }
} finally {
    if ($hadHistory) { Copy-Item $backup $history -Force } elseif (Test-Path $history) { Remove-Item $history }
    $after = if (Test-Path $history) { (Get-FileHash $history).Hash } else { '' }
    if ($before -eq $after) { 'Lauf-Historie unverändert' } else { 'FAIL Lauf-Historie verändert' }
}
