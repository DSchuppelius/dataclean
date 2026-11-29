using System.Net;
using System.Net.Mail;

namespace DataClean.Services {
    /// <summary>Zugang zum Mailserver und die beiden Adressen einer Benachrichtigung.</summary>
    public sealed class MailSettings {
        public string Host { get; set; }
        public int Port { get; set; }
        public bool EnableSsl { get; set; }
        public string From { get; set; }
        public string To { get; set; }
        public string User { get; set; }
        public string Password { get; set; }

        /// <summary>Ohne Server, Absender und Empfänger lässt sich nichts senden.</summary>
        public bool IsComplete {
            get {
                return !string.IsNullOrWhiteSpace(Host) && !string.IsNullOrWhiteSpace(From) && !string.IsNullOrWhiteSpace(To);
            }
        }

        /// <summary>Die gespeicherten Einstellungen; das Kennwort liegt dort per DPAPI verschlüsselt.</summary>
        public static MailSettings FromSettings() {
            LocalSettings local = EffectiveSettings.Load();
            var s = Properties.Settings.Default;
            return new MailSettings {
                Host = local.SmtpHost,
                Port = local.SmtpPort,
                EnableSsl = local.SmtpEnableSsl,
                From = local.NotifyFromAddress,
                To = local.NotifyToAddress,
                User = s.smtpUser,
                Password = SecureSettings.Decrypt(s.smtpPasswordEncrypted)
            };
        }
    }

    public static class MailNotifier {
        /// <summary>Sendet eine Nachricht. Fehler des Mailservers kommen als Ausnahme beim Aufrufer an.</summary>
        public static void Send(MailSettings settings, string subject, string body) {
            using (var message = new MailMessage(settings.From.Trim(), settings.To.Trim()) { Subject = subject, Body = body })
            using (var client = new SmtpClient(settings.Host.Trim(), settings.Port) { EnableSsl = settings.EnableSsl }) {
                if (!string.IsNullOrWhiteSpace(settings.User)) {
                    client.Credentials = new NetworkCredential(settings.User.Trim(), settings.Password ?? string.Empty);
                }
                client.Send(message);
            }
        }
    }
}
