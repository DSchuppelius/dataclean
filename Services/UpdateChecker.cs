using System;
using System.Net.Http;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace DataClean.Services {
    /// <summary>
    /// Fragt GitHub nach dem neuesten Release. Übertragen wird dabei nichts außer der Anfrage selbst;
    /// heruntergeladen oder installiert wird nichts, die Oberfläche zeigt nur einen Hinweis.
    /// </summary>
    public static class UpdateChecker {
        private const string LatestReleaseApi = "https://api.github.com/repos/DSchuppelius/dataclean/releases/latest";

        /// <summary>Die Seite, die der Hinweis öffnet. Fest hinterlegt, nicht aus der Antwort übernommen.</summary>
        public const string ReleasePage = "https://github.com/DSchuppelius/dataclean/releases/latest";

        private static readonly Regex TagName = new Regex("\"tag_name\"\\s*:\\s*\"v?(\\d+\\.\\d+\\.\\d+)\"", RegexOptions.CultureInvariant);

        public static Version CurrentVersion {
            get { return Assembly.GetExecutingAssembly().GetName().Version; }
        }

        /// <summary>Liest die Version aus der Antwort von GitHub; null, wenn sie keine enthält.</summary>
        public static Version ParseLatestVersion(string json) {
            Match match = TagName.Match(json ?? string.Empty);
            return match.Success && Version.TryParse(match.Groups[1].Value, out Version version) ? version : null;
        }

        /// <summary>Verglichen werden die ersten drei Stellen; die vierte zählt bei Releases nicht.</summary>
        public static bool IsNewer(Version latest, Version current) {
            if (latest == null || current == null) {
                return false;
            }
            return new Version(latest.Major, latest.Minor, Math.Max(0, latest.Build))
                > new Version(current.Major, current.Minor, Math.Max(0, current.Build));
        }

        /// <summary>
        /// Liefert die neuere Version oder null. Ohne Netz, bei einem Fehler von GitHub oder einer
        /// unerwarteten Antwort ebenfalls null: Ein fehlender Hinweis ist kein Grund für eine Meldung.
        /// </summary>
        public static async Task<Version> FindNewerVersionAsync() {
            try {
                using (var client = new HttpClient { Timeout = TimeSpan.FromSeconds(10) }) {
                    client.DefaultRequestHeaders.UserAgent.ParseAdd("DataClean");
                    client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
                    string json = await client.GetStringAsync(LatestReleaseApi).ConfigureAwait(false);
                    Version latest = ParseLatestVersion(json);
                    return IsNewer(latest, CurrentVersion) ? latest : null;
                }
            } catch (Exception ex) when (ex is HttpRequestException || ex is TaskCanceledException || ex is InvalidOperationException) {
                Logger.Info($"Versionsprüfung nicht möglich: {ex.Message}", "Update");
                return null;
            }
        }
    }
}
