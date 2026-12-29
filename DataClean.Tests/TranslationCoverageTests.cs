using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using DataClean.Services;
using DesktopClasses.Oberflaeche;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace DataClean.Tests {
    /// <summary>
    /// Fängt Beschriftungen ab, die jemand im Designer ergänzt hat, ohne sie in Lang\en.txt
    /// einzutragen: Sie blieben in der englischen Oberfläche stillschweigend deutsch. Geprüft wird,
    /// was die Fenster beim Erzeugen tragen; Texte, die erst der Code zur Laufzeit setzt, erfasst
    /// der Test nicht.
    /// </summary>
    [TestClass]
    public class TranslationCoverageTests {
        // In beiden Sprachen gleich und deshalb ohne Eintrag: Namen, Adressen, Dateiformate.
        private static readonly HashSet<string> SameInBothLanguages = new HashSet<string>(StringComparer.Ordinal) {
            "DataClean",
            "Daniel Jörg Schuppelius",
            "Daniel Jörg Schuppelius - Informationstechnische Unternehmensdienstleistungen",
            "schuppelius.org",
            "info@schuppelius.org",
            "HTML",
            "CSV",
            "Deutsch",
            "English"
        };

        [TestCleanup]
        public void ResetLanguage() {
            L.Initialize("de");
        }

        [TestMethod]
        public void EveryDesignerTextHasAnEnglishEntry() {
            var missing = new SortedSet<string>(StringComparer.Ordinal);
            Exception failure = null;

            // Fenster brauchen einen STA-Thread. Angezeigt wird keines, es läuft also auch nichts an.
            var thread = new Thread(() => {
                try {
                    L.Initialize("en");
                    using (var main = new DeleteForm())
                    using (var history = new HistoryForm()) {
                        Collect(main, missing);
                        Collect(history, missing);
                    }
                } catch (Exception ex) {
                    failure = ex;
                }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();

            Assert.IsNull(failure, failure?.ToString());
            Assert.AreEqual(0, missing.Count, "Ohne Eintrag in Lang\\en.txt: " + string.Join(" | ", missing));
        }

        private static void Collect(Control control, ISet<string> missing) {
            foreach (string text in TextsOf(control)) {
                if (!string.IsNullOrWhiteSpace(text) && text.Any(char.IsLetter)
                    && !SameInBothLanguages.Contains(text) && !L.HasEntry(text)) {
                    missing.Add(text);
                }
            }
            foreach (Control child in control.Controls) {
                Collect(child, missing);
            }
        }

        private static IEnumerable<string> TextsOf(Control control) {
            if (control is Label || control is ButtonBase || control is Form || control is IconLabel) {
                yield return control.Text;
            }
            if (control is FuturisticForm window) {
                yield return window.CaptionSubtitle;
            }
            if (control is CardPanel card) {
                yield return card.Title;
            }
            if (control is StatCard stat) {
                yield return stat.Caption;
            }
            // Nur feste Auswahllisten; in ein Kombinationsfeld mit Eingabe gehören Namen des Benutzers.
            if (control is ComboBox combo && combo.DropDownStyle == ComboBoxStyle.DropDownList) {
                foreach (object item in combo.Items) {
                    yield return item as string;
                }
            }
            if (control is ListView list) {
                foreach (ColumnHeader column in list.Columns) {
                    yield return column.Text;
                }
            }
        }
    }
}
