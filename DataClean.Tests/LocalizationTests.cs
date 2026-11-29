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
        public void English_ReportUsesEnglishLabels() {
            L.Initialize("en");
            var data = new ReportData { MachineName = "PC", Tasks = "Absturz-Dumps", DryRun = true };

            string csv = ReportBuilder.BuildCsv(data);

            StringAssert.Contains(csv, "Mode;Preview (dry run)");
            StringAssert.Contains(csv, "Additional tasks;Crash dumps");
        }
    }
}
