using DataClean.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace DataClean.Tests {
    [TestClass]
    public class LocalSettingsTests {
        private static LocalSettings Config() {
            return new LocalSettings {
                CleanDirectories = "%TEMP%;C:\\Temp",
                ProtectedDirectories = "%WINDOWS%;%USERPROFILE%",
                AllowedSubdirectories = "%TEMP%",
                EmptyTrash = true,
                FlushDnsCache = true,
                RemoveWindowsOld = false,
                ClearEventLogs = false,
                MinFileAgeDays = 0,
                HealthCheckEnabled = true,
                MinFreeDiskPercent = 5,
                NotifyByTray = true,
                NotifyByEmail = false,
                SmtpHost = string.Empty,
                SmtpPort = 25,
                SmtpEnableSsl = false,
                NotifyFromAddress = string.Empty,
                NotifyToAddress = "support@example.org"
            };
        }

        [TestMethod]
        public void UnchangedSettings_StoreNothing() {
            Assert.AreEqual(string.Empty, Config().ToOverrides(Config()));
        }

        [TestMethod]
        public void ChangedValues_SurviveTheRoundTrip() {
            LocalSettings changed = Config();
            changed.CleanDirectories = "%TEMP%;D:\\Scratch";
            changed.MinFileAgeDays = 7;
            changed.HealthCheckEnabled = false;
            changed.SmtpHost = "mail.example.org";
            changed.SmtpPort = 587;
            changed.SmtpEnableSsl = true;

            LocalSettings loaded = LocalSettings.FromOverrides(Config(), changed.ToOverrides(Config()));

            Assert.AreEqual("%TEMP%;D:\\Scratch", loaded.CleanDirectories);
            Assert.AreEqual(7, loaded.MinFileAgeDays);
            Assert.IsFalse(loaded.HealthCheckEnabled);
            Assert.AreEqual("mail.example.org", loaded.SmtpHost);
            Assert.AreEqual(587, loaded.SmtpPort);
            Assert.IsTrue(loaded.SmtpEnableSsl);
            Assert.AreEqual("support@example.org", loaded.NotifyToAddress);
        }

        [TestMethod]
        public void UntouchedValues_FollowALaterChangeOfTheConfigFile() {
            LocalSettings changed = Config();
            changed.MinFileAgeDays = 7;
            string overrides = changed.ToOverrides(Config());

            LocalSettings newConfig = Config();
            newConfig.NotifyToAddress = "neu@example.org";
            LocalSettings loaded = LocalSettings.FromOverrides(newConfig, overrides);

            Assert.AreEqual(7, loaded.MinFileAgeDays);
            Assert.AreEqual("neu@example.org", loaded.NotifyToAddress);
        }

        [TestMethod]
        public void EmptyFolderList_FallsBackToTheConfigFile() {
            LocalSettings changed = Config();
            changed.CleanDirectories = string.Empty;

            LocalSettings loaded = LocalSettings.FromOverrides(Config(), changed.ToOverrides(Config()));

            Assert.AreEqual("%TEMP%;C:\\Temp", loaded.CleanDirectories);
        }

        [TestMethod]
        public void EmptyProtectionList_FallsBackToTheConfigFile_ButExceptionsMayBeEmpty() {
            LocalSettings changed = Config();
            changed.ProtectedDirectories = string.Empty;
            changed.AllowedSubdirectories = string.Empty;
            changed.RemoveWindowsOld = true;

            LocalSettings loaded = LocalSettings.FromOverrides(Config(), changed.ToOverrides(Config()));

            Assert.AreEqual("%WINDOWS%;%USERPROFILE%", loaded.ProtectedDirectories, "Ohne Liste wäre nichts mehr geschützt.");
            Assert.AreEqual(string.Empty, loaded.AllowedSubdirectories);
            Assert.IsTrue(loaded.RemoveWindowsOld);
        }

        [TestMethod]
        public void UnreadableOverrides_FallBackToTheConfigFile() {
            LocalSettings loaded = LocalSettings.FromOverrides(Config(), "smtpPort=abc\r\nhealthCheckEnabled=vielleicht\r\nunbekannt=1\r\nohne Trennzeichen");

            Assert.AreEqual(25, loaded.SmtpPort);
            Assert.IsTrue(loaded.HealthCheckEnabled);
        }

        [TestMethod]
        public void FolderList_ConvertsBetweenLinesAndSemicolons() {
            Assert.AreEqual("%TEMP%\r\nC:\\Temp", LocalSettings.DirectoriesToLines("%TEMP%; C:\\Temp ;;"));
            Assert.AreEqual("%TEMP%;C:\\Temp", LocalSettings.LinesToDirectories("%TEMP%\r\n\r\n  C:\\Temp\r\nc:\\temp\r\n"));
        }
    }

    [TestClass]
    public class UpdateCheckerTests {
        [TestMethod]
        public void ParseLatestVersion_ReadsTheTag() {
            Assert.AreEqual(new System.Version(2, 1, 0), UpdateChecker.ParseLatestVersion("{\"url\":\"x\",\"tag_name\":\"v2.1.0\",\"name\":\"DataClean 2.1.0\"}"));
            Assert.AreEqual(new System.Version(3, 0, 12), UpdateChecker.ParseLatestVersion("{ \"tag_name\" : \"3.0.12\" }"));
        }

        [TestMethod]
        public void ParseLatestVersion_WithoutTag_ReturnsNull() {
            Assert.IsNull(UpdateChecker.ParseLatestVersion("{\"message\":\"Not Found\"}"));
            Assert.IsNull(UpdateChecker.ParseLatestVersion(null));
        }

        [TestMethod]
        public void IsNewer_ComparesTheFirstThreeParts() {
            var current = new System.Version(2, 1, 0, 0);

            Assert.IsTrue(UpdateChecker.IsNewer(new System.Version(2, 1, 1), current));
            Assert.IsTrue(UpdateChecker.IsNewer(new System.Version(2, 10, 0), current));
            Assert.IsFalse(UpdateChecker.IsNewer(new System.Version(2, 1, 0), current));
            Assert.IsFalse(UpdateChecker.IsNewer(new System.Version(2, 0, 9), current));
            Assert.IsFalse(UpdateChecker.IsNewer(null, current));
        }
    }
}
