using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;

namespace DataClean.Services {
    /// <summary>
    /// Sprache der Oberfläche. Die Texte stehen im Code auf Deutsch; für Englisch werden sie an
    /// den Stellen übersetzt, an denen sie auf den Bildschirm kommen. Die Übersetzungen liegen in
    /// <c>Lang\en.txt</c> (je Zeile deutscher Text, " ==> ", englischer Text; ein Zeilenumbruch im
    /// Text steht dort als <c>&lt;br&gt;</c>). Einträge mit Platzhaltern wie <c>{0}</c> passen auf
    /// zusammengesetzte Meldungen; was in den Platzhaltern steht, wird seinerseits übersetzt.
    /// Ohne Eintrag bleibt ein Text deutsch.
    /// </summary>
    public static class L {
        private const int CacheLimit = 5000;
        private const string Separator = " ==> ";
        private const string ResourceName = "DataClean.Lang.en.txt";

        private sealed class Template {
            public string Prefix;
            public string Suffix;
            public Regex Pattern;
            public string English;
        }

        private static readonly Regex Placeholder = new Regex(@"\{(\d+)\}", RegexOptions.CultureInvariant);

        // Ein Satzende, dem ein neuer Satz (oder eine Klammer) folgt.
        private static readonly Regex SentenceBreak = new Regex(@"(?<=[.!?]) (?=[A-ZÄÖÜ0-9(])", RegexOptions.CultureInvariant);

        private static Dictionary<string, string> exact = new Dictionary<string, string>(StringComparer.Ordinal);
        private static List<Template> templates = new List<Template>();
        private static readonly ConcurrentDictionary<string, string> Cache = new ConcurrentDictionary<string, string>(StringComparer.Ordinal);

        /// <summary>True, wenn die Oberfläche englisch ist. Ohne <see cref="Initialize"/> ist sie deutsch.</summary>
        public static bool English { get; private set; }

        /// <summary>Schreibweise von Zahlen passend zur Sprache der Oberfläche.</summary>
        public static CultureInfo Culture {
            get { return CultureInfo.GetCultureInfo(English ? "en-US" : "de-DE"); }
        }

        /// <param name="setting">"de", "en" oder alles andere für die Sprache von Windows.</param>
        public static void Initialize(string setting) {
            Initialize(setting, CultureInfo.CurrentUICulture);
        }

        /// <summary>Wie <see cref="Initialize(string)"/>, mit vorgegebener Sprache von Windows.</summary>
        public static void Initialize(string setting, CultureInfo systemCulture) {
            English = ResolveEnglish(setting, systemCulture);
            Cache.Clear();
            if (English && exact.Count == 0) {
                Load();
            }
        }

        /// <summary>Alles außer Deutsch ist Englisch: Wer kein Deutsch liest, versteht eher Englisch.</summary>
        public static bool ResolveEnglish(string setting, CultureInfo systemCulture) {
            if (string.Equals(setting, "en", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
            if (string.Equals(setting, "de", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }
            return systemCulture != null && systemCulture.TwoLetterISOLanguageName != "de";
        }

        /// <summary>Übersetzt einen Text der Oberfläche; im deutschen Betrieb kommt er unverändert zurück.</summary>
        public static string T(string text) {
            if (!English || string.IsNullOrEmpty(text)) {
                return text ?? string.Empty;
            }
            if (Cache.TryGetValue(text, out string cached)) {
                return cached;
            }
            string result = Translate(text, 0);
            if (Cache.Count > CacheLimit) {
                Cache.Clear();
            }
            Cache[text] = result;
            return result;
        }

        /// <summary>
        /// Übersetzt Protokollzeilen. Sie kommen in großer Zahl und nie zweimal, deshalb ohne
        /// Zwischenspeicher – er würde nur die Beschriftungen der Oberfläche verdrängen.
        /// </summary>
        public static string Lines(string text) {
            if (!English || string.IsNullOrEmpty(text)) {
                return text ?? string.Empty;
            }
            return Translate(text, 0);
        }

        /// <summary>Übersetzt eine mit Komma getrennte Aufzählung Glied für Glied, etwa die Zusatzaufgaben eines Laufs.</summary>
        public static string List(string text) {
            if (!English || string.IsNullOrEmpty(text)) {
                return text ?? string.Empty;
            }
            return string.Join(", ", text.Split(new[] { ", " }, StringSplitOptions.None).Select(T));
        }

        /// <summary>
        /// True, wenn es für den Text eine englische Fassung gibt – auch eine gleichlautende.
        /// Für den Test, der fehlende Einträge aufspürt; gilt nur bei englischer Oberfläche.
        /// </summary>
        public static bool HasEntry(string text) {
            string trimmed = (text ?? string.Empty).Trim();
            return exact.ContainsKey(trimmed)
                || templates.Any(template => trimmed.StartsWith(template.Prefix, StringComparison.Ordinal)
                    && trimmed.EndsWith(template.Suffix, StringComparison.Ordinal)
                    && template.Pattern.IsMatch(trimmed));
        }

        private static string Translate(string text, int depth) {
            if (exact.TryGetValue(text, out string direct)) {
                return direct;
            }

            // Rand aus Leerraum abtrennen, damit "  Text" und "Text\r\n" denselben Eintrag treffen.
            string trimmed = text.Trim();
            if (trimmed.Length == 0) {
                return text;
            }
            if (trimmed.Length != text.Length) {
                int start = text.IndexOf(trimmed, StringComparison.Ordinal);
                return text.Substring(0, start) + Translate(trimmed, depth) + text.Substring(start + trimmed.Length);
            }

            if (depth < 4) {
                foreach (Template template in templates) {
                    // Der feste Text am Anfang und Ende entscheidet schnell; erst dann lohnt das Muster.
                    if (!text.StartsWith(template.Prefix, StringComparison.Ordinal) || !text.EndsWith(template.Suffix, StringComparison.Ordinal)) {
                        continue;
                    }
                    Match match = template.Pattern.Match(text);
                    if (!match.Success) {
                        continue;
                    }
                    return Placeholder.Replace(template.English, hole => {
                        Group group = match.Groups["a" + hole.Groups[1].Value];
                        return group.Success ? Translate(group.Value, depth + 1) : hole.Value;
                    });
                }
            }

            // Mehrzeilige Texte, etwa eine Meldung mit angehängter Liste: Zeile für Zeile.
            if (text.IndexOf('\n') >= 0) {
                string[] lines = text.Split('\n');
                for (int i = 0; i < lines.Length; i++) {
                    bool carriageReturn = lines[i].EndsWith("\r", StringComparison.Ordinal);
                    string line = carriageReturn ? lines[i].Substring(0, lines[i].Length - 1) : lines[i];
                    lines[i] = (line.Length == 0 ? line : Translate(line, depth + 1)) + (carriageReturn ? "\r" : string.Empty);
                }
                return string.Join("\n", lines);
            }

            if (depth < 4) {
                // Mehrere Sätze hintereinander, etwa ein Ergebnis mit angehängtem Hinweis: Satz für Satz.
                string[] sentences = SentenceBreak.Split(text);
                if (sentences.Length > 1) {
                    return string.Join(" ", sentences.Select(sentence => Translate(sentence, depth + 1)));
                }

                // Eine Aufzählung wie "Papierkorb leeren, DNS-Cache leeren" – aber nur, wenn jedes Glied
                // einen Eintrag hat. Ein gewöhnlicher Satz mit Komma bleibt so unangetastet.
                if (text.IndexOf(", ", StringComparison.Ordinal) > 0) {
                    string[] parts = text.Split(new[] { ", " }, StringSplitOptions.None);
                    if (parts.All(HasEntry)) {
                        return string.Join(", ", parts.Select(part => Translate(part, depth + 1)));
                    }
                }
            }
            return text;
        }

        private static void Load() {
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(ResourceName)) {
                if (stream == null) {
                    return;
                }
                using (var reader = new StreamReader(stream, Encoding.UTF8)) {
                    Load(reader);
                }
            }
        }

        private static void Load(TextReader reader) {
            var loadedExact = new Dictionary<string, string>(StringComparer.Ordinal);
            var loadedTemplates = new List<KeyValuePair<int, Template>>();

            string line;
            while ((line = reader.ReadLine()) != null) {
                int separator = line.IndexOf(Separator, StringComparison.Ordinal);
                if (separator <= 0 || line.StartsWith("#", StringComparison.Ordinal)) {
                    continue;
                }
                string german = Unescape(line.Substring(0, separator));
                string english = Unescape(line.Substring(separator + Separator.Length));
                MatchCollection holes = Placeholder.Matches(german);
                if (holes.Count == 0) {
                    loadedExact[german] = english;
                    continue;
                }

                // Aus "Ziel {0}: {1}" wird ein Muster, das die Werte der Platzhalter herausgreift.
                // Ein Platzhalter reicht nie über eine Zeile hinaus, sonst verschluckte der erste
                // Eintrag eines Protokolls alle folgenden Zeilen.
                string pattern = Regex.Replace(Regex.Escape(german), @"\\\{(\d+)}", "(?<a$1>.+?)");
                Match last = holes[holes.Count - 1];
                var template = new Template {
                    Prefix = german.Substring(0, holes[0].Index),
                    Suffix = german.Substring(last.Index + last.Length),
                    Pattern = new Regex("^" + pattern + "$", RegexOptions.CultureInvariant),
                    English = english
                };
                loadedTemplates.Add(new KeyValuePair<int, Template>(Placeholder.Replace(german, string.Empty).Length, template));
            }

            exact = loadedExact;
            // Die Einträge mit dem meisten festen Text zuerst: Sie sind die genauesten.
            templates = loadedTemplates.OrderByDescending(t => t.Key).Select(t => t.Value).ToList();
        }

        // Zeilenumbrüche stehen in der Datei als <br>; ein \n ginge mit Pfaden wie C:\neu durcheinander.
        private static string Unescape(string value) {
            return value.Replace("<br>", "\r\n");
        }

        // Was der Code einer Beschriftung zuletzt gegeben hat – der deutsche Text. Angezeigt wird
        // seine Übersetzung; mit ihm lässt sich die Sprache im offenen Fenster wechseln.
        private sealed class Source {
            public string German;
        }

        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<System.Windows.Forms.Control, Source> Sources
            = new System.Runtime.CompilerServices.ConditionalWeakTable<System.Windows.Forms.Control, Source>();
        private static readonly List<WeakReference<System.Windows.Forms.Control>> Bound = new List<WeakReference<System.Windows.Forms.Control>>();

        [ThreadStatic]
        private static bool applying;

        /// <summary>Nach einem Sprachwechsel: für alles, was seinen Text nicht über <see cref="Bind"/> bekommt.</summary>
        public static event EventHandler Changed;

        /// <summary>
        /// Übersetzt die Beschriftungen unter einem Fenster und hält sie übersetzt, wenn der Code
        /// sie später ändert. Eingabefelder bleiben unberührt – ihr Inhalt gehört dem Benutzer.
        /// Gebunden wird auch bei deutscher Oberfläche, damit sie sich später umstellen lässt.
        /// </summary>
        public static void Bind(System.Windows.Forms.Control root) {
            if (Sources.TryGetValue(root, out Source known)) {
                return;
            }
            Sources.Add(root, new Source { German = root.Text });

            if (root is System.Windows.Forms.Label || root is System.Windows.Forms.ButtonBase) {
                lock (Bound) {
                    Bound.Add(new WeakReference<System.Windows.Forms.Control>(root));
                }
                root.TextChanged += (s, e) => {
                    var control = (System.Windows.Forms.Control)s;
                    if (!applying && Sources.TryGetValue(control, out Source source)) {
                        source.German = control.Text;
                        Apply(control, source);
                    }
                };
                Apply(root, Sources.GetOrCreateValue(root));
            }
            foreach (System.Windows.Forms.Control child in root.Controls) {
                Bind(child);
            }
            root.ControlAdded += (s, e) => {
                if (e.Control != null) {
                    Bind(e.Control);
                }
            };
        }

        /// <summary>
        /// Stellt alle gebundenen Beschriftungen auf die jetzt gewählte Sprache um und meldet den
        /// Wechsel. Gehört auf den Thread der Oberfläche; gezeichnete Texte folgen beim Neuzeichnen.
        /// </summary>
        public static void Reapply() {
            List<System.Windows.Forms.Control> alive = new List<System.Windows.Forms.Control>();
            lock (Bound) {
                Bound.RemoveAll(reference => !reference.TryGetTarget(out System.Windows.Forms.Control control) || control.IsDisposed);
                foreach (WeakReference<System.Windows.Forms.Control> reference in Bound) {
                    if (reference.TryGetTarget(out System.Windows.Forms.Control control)) {
                        alive.Add(control);
                    }
                }
            }
            foreach (System.Windows.Forms.Control control in alive) {
                if (Sources.TryGetValue(control, out Source source)) {
                    Apply(control, source);
                }
            }
            Changed?.Invoke(null, EventArgs.Empty);
        }

        private static void Apply(System.Windows.Forms.Control control, Source source) {
            string translated = T(source.German);
            if (string.Equals(translated, control.Text, StringComparison.Ordinal)) {
                return;
            }
            // Das Setzen löst TextChanged aus; der übersetzte Text darf nicht als neuer deutscher gelten.
            applying = true;
            try {
                control.Text = translated;
            } finally {
                applying = false;
            }
        }
    }
}