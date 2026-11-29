using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace DataClean.Services {
    /// <summary>
    /// Die Einstellungen, die ursprünglich nur in der DataClean.exe.config standen und sich jetzt
    /// auch in der Oberfläche ändern lassen: Ordnerlisten, Mindestalter, die fest eingestellten
    /// Schritte eines Laufs, Systemprüfung und Mailserver.
    /// </summary>
    public sealed class LocalSettings {
        public string CleanDirectories { get; set; }

        /// <summary>Ordner, die nie bereinigt werden – samt allem darunter.</summary>
        public string ProtectedDirectories { get; set; }

        /// <summary>Ausnahmen vom Schutz: Diese Ordner dürfen bereinigt werden, obwohl sie in einem geschützten liegen.</summary>
        public string AllowedSubdirectories { get; set; }

        public bool EmptyTrash { get; set; }
        public bool FlushDnsCache { get; set; }
        public bool RemoveWindowsOld { get; set; }
        public bool ClearEventLogs { get; set; }
        public int MinFileAgeDays { get; set; }
        public bool HealthCheckEnabled { get; set; }
        public int MinFreeDiskPercent { get; set; }
        public bool NotifyByTray { get; set; }
        public bool NotifyByEmail { get; set; }
        public string SmtpHost { get; set; }
        public int SmtpPort { get; set; }
        public bool SmtpEnableSsl { get; set; }
        public string NotifyFromAddress { get; set; }
        public string NotifyToAddress { get; set; }

        /// <summary>
        /// Legt die Abweichungen von <paramref name="config"/> als Zeilen "Name=Wert" ab. Was der
        /// Konfigurationsdatei entspricht, wird nicht festgehalten: Ändert sie jemand später, gilt
        /// der neue Wert dort weiter für alle, die ihn in der Oberfläche nie angefasst haben.
        /// </summary>
        public string ToOverrides(LocalSettings config) {
            var text = new StringBuilder();
            Dictionary<string, string> own = ToValues();
            foreach (KeyValuePair<string, string> pair in config.ToValues()) {
                if (!string.Equals(own[pair.Key], pair.Value, StringComparison.Ordinal)) {
                    text.Append(pair.Key).Append('=').Append(own[pair.Key]).Append("\r\n");
                }
            }
            return text.ToString();
        }

        /// <summary>Die Werte der Konfigurationsdatei, überlagert von den gespeicherten Abweichungen.</summary>
        public static LocalSettings FromOverrides(LocalSettings config, string overrides) {
            Dictionary<string, string> values = config.ToValues();
            foreach (string line in (overrides ?? string.Empty).Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
                int separator = line.IndexOf('=');
                if (separator > 0 && values.ContainsKey(line.Substring(0, separator))) {
                    values[line.Substring(0, separator)] = line.Substring(separator + 1);
                }
            }

            // Ein unlesbarer Wert fällt auf die Konfigurationsdatei zurück, statt den Start zu verhindern.
            // Eine leere Ordnerliste ebenso: Sie brächte sonst bei jedem Lauf eine Fehlermeldung. Und
            // eine leere Liste geschützter Ordner hieße, dass gar nichts mehr geschützt ist.
            return new LocalSettings {
                CleanDirectories = string.IsNullOrWhiteSpace(values["cleanDirectories"]) ? config.CleanDirectories : values["cleanDirectories"],
                ProtectedDirectories = string.IsNullOrWhiteSpace(values["protectedDirectories"]) ? config.ProtectedDirectories : values["protectedDirectories"],
                AllowedSubdirectories = values["allowedSubdirectories"],
                EmptyTrash = ParseBool(values["emptyTrash"], config.EmptyTrash),
                FlushDnsCache = ParseBool(values["flushDnsCache"], config.FlushDnsCache),
                RemoveWindowsOld = ParseBool(values["removeWindowsOld"], config.RemoveWindowsOld),
                ClearEventLogs = ParseBool(values["clearEventLogs"], config.ClearEventLogs),
                MinFileAgeDays = ParseInt(values["minFileAgeDays"], config.MinFileAgeDays),
                HealthCheckEnabled = ParseBool(values["healthCheckEnabled"], config.HealthCheckEnabled),
                MinFreeDiskPercent = ParseInt(values["minFreeDiskPercent"], config.MinFreeDiskPercent),
                NotifyByTray = ParseBool(values["notifyByTray"], config.NotifyByTray),
                NotifyByEmail = ParseBool(values["notifyByEmail"], config.NotifyByEmail),
                SmtpHost = values["smtpHost"],
                SmtpPort = ParseInt(values["smtpPort"], config.SmtpPort),
                SmtpEnableSsl = ParseBool(values["smtpEnableSsl"], config.SmtpEnableSsl),
                NotifyFromAddress = values["notifyFromAddress"],
                NotifyToAddress = values["notifyToAddress"]
            };
        }

        /// <summary>Aus "a;b" werden Zeilen für das Eingabefeld und umgekehrt.</summary>
        public static string DirectoriesToLines(string directories) {
            return string.Join("\r\n", SplitDirectories(directories, ';'));
        }

        public static string LinesToDirectories(string lines) {
            return string.Join(";", SplitDirectories(lines, '\r', '\n', ';'));
        }

        private static IEnumerable<string> SplitDirectories(string text, params char[] separators) {
            return (text ?? string.Empty).Split(separators, StringSplitOptions.RemoveEmptyEntries)
                .Select(entry => entry.Trim())
                .Where(entry => entry.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase);
        }

        // Die Namen sind die der Einstellungen in der Konfigurationsdatei.
        private Dictionary<string, string> ToValues() {
            return new Dictionary<string, string>(StringComparer.Ordinal) {
                { "cleanDirectories", OneLine(CleanDirectories) },
                { "protectedDirectories", OneLine(ProtectedDirectories) },
                { "allowedSubdirectories", OneLine(AllowedSubdirectories) },
                { "emptyTrash", EmptyTrash ? "True" : "False" },
                { "flushDnsCache", FlushDnsCache ? "True" : "False" },
                { "removeWindowsOld", RemoveWindowsOld ? "True" : "False" },
                { "clearEventLogs", ClearEventLogs ? "True" : "False" },
                { "minFileAgeDays", MinFileAgeDays.ToString(CultureInfo.InvariantCulture) },
                { "healthCheckEnabled", HealthCheckEnabled ? "True" : "False" },
                { "minFreeDiskPercent", MinFreeDiskPercent.ToString(CultureInfo.InvariantCulture) },
                { "notifyByTray", NotifyByTray ? "True" : "False" },
                { "notifyByEmail", NotifyByEmail ? "True" : "False" },
                { "smtpHost", OneLine(SmtpHost) },
                { "smtpPort", SmtpPort.ToString(CultureInfo.InvariantCulture) },
                { "smtpEnableSsl", SmtpEnableSsl ? "True" : "False" },
                { "notifyFromAddress", OneLine(NotifyFromAddress) },
                { "notifyToAddress", OneLine(NotifyToAddress) }
            };
        }

        private static string OneLine(string value) {
            return (value ?? string.Empty).Replace("\r", string.Empty).Replace("\n", string.Empty).Trim();
        }

        private static int ParseInt(string value, int fallback) {
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : fallback;
        }

        private static bool ParseBool(string value, bool fallback) {
            return bool.TryParse(value, out bool parsed) ? parsed : fallback;
        }
    }

    /// <summary>Liest und schreibt <see cref="LocalSettings"/> über die Benutzereinstellungen.</summary>
    public static class EffectiveSettings {
        /// <summary>Die Werte aus der DataClean.exe.config, ohne Änderungen aus der Oberfläche.</summary>
        public static LocalSettings FromConfig() {
            var s = Properties.Settings.Default;
            return new LocalSettings {
                CleanDirectories = s.cleanDirectories,
                ProtectedDirectories = s.protectedDirectories,
                AllowedSubdirectories = s.allowedSubdirectories,
                EmptyTrash = s.emptyTrash,
                FlushDnsCache = s.flushDnsCache,
                RemoveWindowsOld = s.removeWindowsOld,
                ClearEventLogs = s.clearEventLogs,
                MinFileAgeDays = s.minFileAgeDays,
                HealthCheckEnabled = s.healthCheckEnabled,
                MinFreeDiskPercent = s.minFreeDiskPercent,
                NotifyByTray = s.notifyByTray,
                NotifyByEmail = s.notifyByEmail,
                SmtpHost = s.smtpHost,
                SmtpPort = s.smtpPort,
                SmtpEnableSsl = s.smtpEnableSsl,
                NotifyFromAddress = s.notifyFromAddress,
                NotifyToAddress = s.notifyToAddress
            };
        }

        /// <summary>Die Werte, mit denen ein Lauf arbeitet.</summary>
        public static LocalSettings Load() {
            return LocalSettings.FromOverrides(FromConfig(), Properties.Settings.Default.overrides);
        }

        /// <summary>Übernimmt die Werte in die Benutzereinstellungen; gespeichert wird mit deren Save().</summary>
        public static void Store(LocalSettings settings) {
            Properties.Settings.Default.overrides = settings.ToOverrides(FromConfig());
        }
    }
}
