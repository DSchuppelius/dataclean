using System;
using System.Globalization;
using DataClean.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace DataClean.Tests {
    [TestClass]
    public class LocalizationTests {
        // Die Sprache gilt für den ganzen Prozess; die übrigen Tests erwarten deutsche Texte.
        [TestCleanup]
        public void ResetLanguage() {
            L.Initialize("de");
        }

        [TestMethod]
        public void German_ReturnsTextUnchanged() {
            L.Initialize("de");

            Assert.AreEqual("Abbrechen", L.T("Abbrechen"));
            Assert.AreEqual("Gelöscht: C:\\Temp\\a.tmp", L.Lines("Gelöscht: C:\\Temp\\a.tmp"));
        }

        [TestMethod]
        public void SystemSetting_FollowsWindows_AndEverythingButGermanIsEnglish() {
            Assert.IsFalse(L.ResolveEnglish("System", CultureInfo.GetCultureInfo("de-AT")));
            Assert.IsTrue(L.ResolveEnglish("System", CultureInfo.GetCultureInfo("en-GB")));
            Assert.IsTrue(L.ResolveEnglish("System", CultureInfo.GetCultureInfo("fr-FR")));
            Assert.IsTrue(L.ResolveEnglish("en", CultureInfo.GetCultureInfo("de-DE")));
            Assert.IsFalse(L.ResolveEnglish("de", CultureInfo.GetCultureInfo("en-US")));
        }

        [TestMethod]
        public void English_TranslatesExactText() {
            L.Initialize("en");

            Assert.AreEqual("Cancel", L.T("Abbrechen"));
            Assert.AreEqual("Start cleanup", L.T("Bereinigung starten"));
        }

        [TestMethod]
        public void English_KeepsUnknownTextAndSurroundingWhitespace() {
            L.Initialize("en");

            Assert.AreEqual("C:\\Temp\\Gelöscht", L.T("C:\\Temp\\Gelöscht"));
            Assert.AreEqual(" (+1 more notice)", L.T(" (+1 weiterer Hinweis)"));
            Assert.AreEqual("Value: ", L.T("Wert: "));
        }

        [TestMethod]
        public void English_FillsPlaceholders_AndTranslatesTheirContent() {
            L.Initialize("en");

            Assert.AreEqual("1,5 GB freed", L.T("1,5 GB freigegeben"));
            Assert.AreEqual("Phase 2/5: Empty Recycle Bin", L.T("Phase 2/5: Papierkorb leeren"));
            Assert.AreEqual("System check: [Warning] Disk space: Drive C:\\ has only 3,5% free space left.",
                L.T("Systemprüfung: [Warning] Speicherplatz: Laufwerk C:\\ hat nur noch 3,5% freien Speicher."));
        }

        [TestMethod]
        public void English_PrefersTheMoreSpecificEntry() {
            L.Initialize("en");

            Assert.AreEqual("Deleted: 12 items / 3 MB", L.T("Gelöscht: 12 Elemente / 3 MB"));
            Assert.AreEqual("3 entries removed, 2 failed", L.T("3 Einträge entfernt, 2 fehlgeschlagen"));
            Assert.AreEqual("Old logs (> 30 days)", L.T("Alte Protokolle (> 30 Tage)"));
        }

        [TestMethod]
        public void English_TranslatesLogLineByLine() {
            L.Initialize("en");
            string log = "Gelöscht: C:\\Temp\\a.tmp" + Environment.NewLine
                + "Übersprungen (in Verwendung): C:\\Temp\\b.tmp" + Environment.NewLine;

            Assert.AreEqual("Deleted: C:\\Temp\\a.tmp" + Environment.NewLine
                + "Skipped (in use): C:\\Temp\\b.tmp" + Environment.NewLine, L.Lines(log));
        }

        [TestMethod]
        public void English_TranslatesMultiLineMessage() {
            L.Initialize("en");
            string message = "Die Änderungen wurden noch nicht gespeichert." + Environment.NewLine + Environment.NewLine + "Möchten Sie sie jetzt speichern?";

            Assert.AreEqual("The changes have not been saved yet." + Environment.NewLine + Environment.NewLine + "Do you want to save them now?", L.T(message));
        }

        [TestMethod]
        public void English_TranslatesCommaSeparatedList() {
            L.Initialize("en");

            Assert.AreEqual("Browser caches, Old logs (> 30 days), Prefetch", L.List("Browser-Caches, Alte Protokolle (> 30 Tage), Prefetch"));
        }

        [TestMethod]
        public void English_TranslatesSentenceBySentence() {
            L.Initialize("en");

            Assert.AreEqual("All tasks completed. This window closes automatically.",
                L.T("Alle Aufgaben wurden erledigt. Das Fenster schließt sich automatisch."));
            Assert.AreEqual("3 items skipped (in use, no access or filtered). 5 items could not be deleted.",
                L.T("3 Elemente übersprungen (in Verwendung, kein Zugriff oder Filter). 5 Elemente konnten nicht gelöscht werden."));
            Assert.AreEqual("Drive C:\\ has only 3% free space left. (+2 more notices)",
                L.T("Laufwerk C:\\ hat nur noch 3% freien Speicher. (+2 weitere Hinweise)"));
        }

        [TestMethod]
        public void English_TranslatesAList_OnlyIfEveryPartIsKnown() {
            L.Initialize("en");

            Assert.AreEqual("Clean folders, Empty Recycle Bin, Flush DNS cache", L.T("Verzeichnisse bereinigen, Papierkorb leeren, DNS-Cache leeren"));
            Assert.AreEqual("Additional tasks: Crash dumps, Old logs (> 30 days)", L.T("Zusatzaufgaben: Absturz-Dumps, Alte Protokolle (> 30 Tage)"));
            Assert.AreEqual("Papierkorb leeren, und noch etwas", L.T("Papierkorb leeren, und noch etwas"));
        }

        [TestMethod]
        public void English_TranslatesAStepWithProgress() {
            L.Initialize("en");

            Assert.AreEqual("DISM component cleanup running (may take a while) · 12 % · 00:05",
                L.T("DISM Komponentenbereinigung läuft (kann dauern) · 12 % · 00:05"));
            Assert.AreEqual("Startup (3)", L.T("Autostart (3)"));
        }

        [TestMethod]
        public void BoundLabel_FollowsALanguageChange_AndKeepsFollowingTheCode() {
            L.Initialize("de");
            using (var panel = new System.Windows.Forms.Panel())
            using (var label = new System.Windows.Forms.Label { Text = "Bereit" }) {
                panel.Controls.Add(label);
                L.Bind(panel);
                Assert.AreEqual("Bereit", label.Text);

                L.Initialize("en");
                L.Reapply();
                Assert.AreEqual("Ready", label.Text);

                label.Text = "Bereinigung läuft";
                Assert.AreEqual("Cleanup running", label.Text);

                L.Initialize("de");
                L.Reapply();
                Assert.AreEqual("Bereinigung läuft", label.Text);
            }
        }

        [TestMethod]
        public void BoundControls_AddedLater_AreTranslatedToo() {
            L.Initialize("en");
            using (var panel = new System.Windows.Forms.Panel())
            using (var button = new System.Windows.Forms.Button { Text = "Abbrechen" }) {
                L.Bind(panel);
                panel.Controls.Add(button);

                Assert.AreEqual("Cancel", button.Text);
            }
        }

        [TestMethod]
        public void English_ReportUsesEnglishLabels() {
            L.Initialize("en");
            var data = new ReportData { MachineName = "PC", Tasks = "Absturz-Dumps", DryRun = true };

            string csv = ReportBuilder.BuildCsv(data);

            StringAssert.Contains(csv, "Mode;Preview (dry run)");
            StringAssert.Contains(csv, "Additional tasks;Crash dumps");
        }
    }
}
