# Baut App und Vorschau und erzeugt Screenshots mit dem angegebenen Präfix unter
# artifacts\design-entwurf: beide Farbmodi, das Umschalten im laufenden Fenster und – mit
# -Language – alle Seiten in einer Sprache. -Check lässt zusätzlich einen Lauf über
# Dummy-Dateien im eigenen Testordner laufen.
param([string]$Prefix = 'entwurf', [string]$Language, [switch]$Check)
. "$PSScriptRoot\common.ps1"
if (-not (Build-Preview)) { return }

# Mit -Language erscheinen auch die Serien der Farbmodi in dieser Sprache.
$env:DATACLEAN_PREVIEW_LANG = $Language

foreach ($theme in 'dark', 'light', 'switch') {
    Invoke-Preview @('shots', $theme, $Prefix, "`"$shots`"") $theme
}
if ($Language) {
    Invoke-Preview @('langshots', $Language, $Prefix, "`"$shots`"") "Sprache $Language"
}
if ($Check) {
    Invoke-Preview @('normal') 'normal'
}
$env:DATACLEAN_PREVIEW_LANG = $null
