# DataClean

Windows-Programm, das temporäre Dateien und Caches löscht, von Hand oder automatisch über die
Aufgabenplanung. Ein eigener Menüpunkt findet verwaiste Registry-Einträge.

## Installation

Die Dateien liegen beim [aktuellen Release](https://github.com/DSchuppelius/dataclean/releases/latest):

| Datei                           | Zweck                                                         |
|---------------------------------|---------------------------------------------------------------|
| `DataClean-Setup-<Version>.exe` | Installer, legt das Programm in `%ProgramFiles%\DataClean` ab |
| `DataClean.exe`                 | Programm ohne Installation, läuft ohne weitere Dateien        |
| `DataClean-<Version>.zip`       | Programm mit `DataClean.exe.config` und Lizenz                |

Voraussetzung ist Windows mit .NET Framework 4.8. Die Dateien sind nicht signiert, SmartScreen kann
deshalb beim ersten Start warnen.

## Benutzung

Von Hand gestartet öffnet sich das Fenster im Zustand „Bereit“ und löscht noch nichts. Erst
**Bereinigung starten** beginnt den Lauf. Vor dem Löschen zeigt standardmäßig eine Rückfrage die
erwartete Größe. Mitglieder der Administratorengruppe bekommen beim Programmstart eine UAC-Abfrage,
weil einige Systemordner sonst nicht erreichbar sind.

### Was gelöscht wird

Ohne weitere Einstellungen bereinigt DataClean:

- die Temp-Ordner des Benutzers und von Windows sowie `C:\Temp`
- Internet-Cache und Verlauf (`%LOCALAPPDATA%\Microsoft\Windows\History`)
- Prefetch und die Downloads von Windows Update
- Absturzberichte (`%LOCALAPPDATA%\CrashDumps`) und den Miniaturansichten-Cache des Explorers
- die Caches von Edge, Chrome und Firefox
- den Papierkorb und den DNS-Cache

Windows-, System- und Programmordner sowie das Benutzerprofil sind geschützt. Nur die genannten
Unterordner sind davon ausgenommen.

### Einstellungen

- **Sicherheit:** Vorschau-Modus ohne Löschen, Wiederherstellungspunkt, Verschieben in den Papierkorb
  statt endgültigem Löschen, Ausschlussmuster wie `*.log` oder `**\Cache\**`
- **Mehr bereinigen:** weitere Browser-Caches, DISM-Komponentenbereinigung, Absturz-Dumps,
  Delivery Optimization, Papierkörbe aller Laufwerke, alte Protokolle
- **Ablauf:** nur bereinigen, wenn der Speicher knapp wird, gesperrte Dateien beim nächsten Neustart
  löschen, benannte Profile
- **Ordner:** die Liste der zu bereinigenden Ordner und ein Mindestalter für Dateien
- **Geschützte Ordner:** was nie bereinigt wird, und die Ausnahmen davon
- **Feste Schritte:** Papierkorb und DNS-Cache leeren, `Windows.old` entfernen, Ereignisprotokolle leeren
- **Report:** als HTML oder CSV, auf Wunsch per E-Mail
- **E-Mail:** Mailserver, Absender und Empfänger, mit einer Testmail zum Prüfen
- **Systemprüfung:** ein- und ausschalten, Schwelle für wenig freien Speicher, Meldung im
  Infobereich oder per E-Mail
- **Design:** folgt Windows oder fest hell oder dunkel
- **Sprache:** Deutsch oder Englisch. Ohne Vorgabe folgt sie Windows; alles außer Deutsch ist
  Englisch. Ein Wechsel wirkt sofort, im offenen Fenster.
- **Neue Versionen:** Von Hand gestartet fragt DataClean bei GitHub nach dem neuesten Release und
  zeigt in der Fußzeile einen Hinweis. Installiert wird nichts; die Abfrage lässt sich abschalten.

Die Vorgaben für Ordnerlisten, Mindestalter, feste Schritte, Systemprüfung und Mailserver stehen in
der `DataClean.exe.config`. Was jemand in der Oberfläche ändert, liegt in seinen
Benutzereinstellungen und übersteht ein Update; alles Unveränderte folgt weiter der Datei, die der
Installer bei jedem Update ersetzt. Eine geleerte Liste der zu bereinigenden oder der geschützten
Ordner fällt auf die Vorgabe zurück.

### Automatisch bereinigen

> [!WARNING]
> Ein Start über die Aufgabenplanung oder mit `/autostart` löscht sofort und ohne Rückfrage.

Es gibt zwei Wege:

- **Täglich zu einer festen Uhrzeit:** in den Einstellungen einschalten.
- **Bei jeder Anmeldung:** das Skript `Deployment/Register-DataCleanTask.ps1` aus diesem Repository
  in einer PowerShell mit Administratorrechten ausführen.

  ```powershell
  .\Deployment\Register-DataCleanTask.ps1 -ExePath "C:\Program Files\DataClean\DataClean.exe"
  ```

Nach einem solchen Lauf schließt sich das Fenster nach 7,5 Sekunden. Offen bleibt es bei drohenden
Hardware-Ausfällen (SMART, Datenträgerstatus, Speicherfehler), nach einem unerwarteten Abbruch oder
solange jemand Details oder eine andere Seite geöffnet hat. Wenig freier Speicher und
Datenträgerfehler aus dem Ereignisprotokoll werden gemeldet, halten das Fenster aber nicht offen.

Der Installer legt keine geplanten Aufgaben an. Beim Deinstallieren entfernt er die tägliche
Ausführung aus den Einstellungen; eine mit dem Skript angelegte Aufgabe bleibt stehen.

### Registry

Die Registry-Prüfung läuft nur von Hand über den Menüpunkt **Registry**, nie im automatischen Lauf.
Als Fund gilt ein Eintrag nur, wenn seine Datei auf einem lokalen Laufwerk nachweislich fehlt.

- Vor dem Entfernen entsteht eine `.reg`-Sicherung, die sich über **Sicherung einspielen**
  zurückholen lässt.
- Funde unter „ActiveX und COM“ und „Typbibliotheken“ sind nicht vorausgewählt, weil andere Programme
  davon abhängen können.
- Windows-Dienste und Windows Installer werden bewusst nicht geprüft.
- Ohne Administratorrechte lassen sich nur Einträge des aktuellen Benutzers entfernen.

### Kommandozeile

| Option            | Wirkung                                 |
|-------------------|-----------------------------------------|
| `/autostart`      | Unbeaufsichtigter Lauf ohne UAC-Abfrage |
| `/dry-run`        | Vorschau-Modus, nichts wird gelöscht    |
| `/profile=<Name>` | Benanntes Profil für diesen Lauf        |
| `/report`         | Report nach dem Lauf erzeugen           |
| `/verbose`        | Ausführliches Protokoll                 |
| `/uninstall`      | Geplante Aufgabe entfernen              |
| `/help`, `/?`     | Hilfe anzeigen                          |

### Wo die Daten liegen

| Ort                                        | Inhalt                    |
|--------------------------------------------|---------------------------|
| `%APPDATA%\DataClean`                      | Profile und Lauf-Historie |
| `%LOCALAPPDATA%\DataClean\Logs`            | Protokolle                |
| `%LOCALAPPDATA%\DataClean\RegistryBackups` | Registry-Sicherungen      |

## Entwicklung

Zum Bauen braucht es Visual Studio 2022 oder neuer (oder die Build Tools) mit dem .NET Framework 4.8
Targeting Pack. Die Oberfläche liegt als Submodul unter `bibliotheken/`
([netDesktopClasses](https://github.com/DSchuppelius/netDesktopClasses), dieselbe wie in DataSend) und wird mit geklont:

```powershell
git clone --recurse-submodules https://github.com/DSchuppelius/dataclean
./packaging/build-package.ps1 -RunTests
```

Das baut das Programm, führt die Tests aus und legt ZIP und Exe unter `artifacts/` ab. Mit dem
Schalter `-Installer` entsteht auch der Installer, dafür wird Inno Setup gebraucht. Bei jedem Push
auf `main` und bei jedem Pull Request läuft dasselbe auf GitHub (`.github/workflows/ci.yml`).

Beim Ausprobieren ist `/dry-run` die sichere Wahl: Ein echter Lauf löscht unter anderem den Inhalt
von `%TEMP%`. Um die Oberfläche nur anzusehen, gibt es [tools/preview](tools/preview): Dort öffnet
ein Vorschauprogramm das Fenster, ohne dass ein Lauf startet.

```powershell
./tools/preview/run.ps1 -Prefix test -Language en   # Screenshots unter artifacts/design-entwurf
./tools/preview/run.ps1 -Check                      # dazu ein Lauf über Dummy-Dateien
./tools/preview/closing.ps1                         # Start, Rückfrage und Schließen durchspielen
```

Die Texte stehen im Code auf Deutsch. Die englischen Fassungen liegen in [Lang/en.txt](Lang/en.txt),
je Zeile `deutscher Text ==> englischer Text`; Platzhalter wie `{0}` passen auf zusammengesetzte
Meldungen. Ein neuer Text braucht dort einen Eintrag, sonst bleibt er auch in der englischen
Oberfläche deutsch. Für Beschriftungen aus dem Designer prüft das ein Test; Texte, die erst der Code
setzt, erfasst er nicht.

Ein Release entsteht, sobald ein Versions-Tag wie `v2.0.0` gepusht wird. Details stehen in
[packaging/README.md](packaging/README.md).

## Lizenz

[MIT](LICENSE)
