using System;
using System.IO;
using System.Threading.Tasks;
using DataClean.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace DataClean.Tests {
    [TestClass]
    public class ItemDeleterTests {
        private string sandbox;

        [TestInitialize]
        public void CreateSandbox() {
            sandbox = Path.Combine(Path.GetTempPath(), "DataCleanTests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(sandbox);
        }

        [TestCleanup]
        public void RemoveSandbox() {
            if (!Directory.Exists(sandbox)) {
                return;
            }
            foreach (string file in Directory.GetFiles(sandbox, "*", SearchOption.AllDirectories)) {
                File.SetAttributes(file, FileAttributes.Normal);
            }
            Directory.Delete(sandbox, true);
        }

        private FileInfo CreateFile(string name) {
            string path = Path.Combine(sandbox, name);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, "x");
            return new FileInfo(path);
        }

        [TestMethod]
        public async Task File_IsDeleted() {
            FileInfo file = CreateFile("a.tmp");

            DeleteResult result = await new ItemDeleter().DeleteAsync(file);

            Assert.AreEqual(DeleteOutcome.Deleted, result.Outcome);
            Assert.IsTrue(result.Removed);
            Assert.IsFalse(File.Exists(file.FullName));
        }

        [TestMethod]
        public async Task ReadOnlyFile_IsDeleted() {
            FileInfo file = CreateFile("readonly.tmp");
            File.SetAttributes(file.FullName, FileAttributes.ReadOnly);

            DeleteResult result = await new ItemDeleter().DeleteAsync(file);

            Assert.AreEqual(DeleteOutcome.Deleted, result.Outcome);
            Assert.IsFalse(File.Exists(file.FullName));
        }

        [TestMethod]
        public async Task DryRun_KeepsFile_ButCountsAsRemoved() {
            FileInfo file = CreateFile("a.tmp");

            DeleteResult result = await new ItemDeleter { DryRun = true }.DeleteAsync(file);

            Assert.AreEqual(DeleteOutcome.Preview, result.Outcome);
            Assert.IsTrue(result.Removed);
            Assert.IsTrue(File.Exists(file.FullName));
        }

        [TestMethod]
        public async Task ExcludedFile_IsKept_EvenInDryRun() {
            FileInfo file = CreateFile("wichtig.keep");
            var deleter = new ItemDeleter { DryRun = true, Exclude = new ExcludeRuleMatcher(new[] { "*.keep" }) };

            DeleteResult result = await deleter.DeleteAsync(file);

            Assert.AreEqual(DeleteOutcome.Excluded, result.Outcome);
            Assert.IsFalse(result.Removed);
        }

        [TestMethod]
        public async Task FileInRemovedDirectory_IsNotAnError() {
            // Der übergeordnete Ordner ist schon weg, etwa durch einen parallelen Löschvorgang.
            var file = new FileInfo(Path.Combine(sandbox, "entfernt", "weg.tmp"));

            DeleteResult result = await new ItemDeleter().DeleteAsync(file);

            Assert.AreEqual(DeleteOutcome.AlreadyGone, result.Outcome);
        }

        [TestMethod]
        public async Task LockedFile_IsReportedAsInUse_AndKept() {
            FileInfo file = CreateFile("gesperrt.tmp");
            using (new FileStream(file.FullName, FileMode.Open, FileAccess.Read, FileShare.None)) {
                DeleteResult result = await new ItemDeleter().DeleteAsync(file);

                Assert.AreEqual(DeleteOutcome.InUse, result.Outcome);
                Assert.IsInstanceOfType(result.Error, typeof(IOException));
                Assert.IsFalse(result.ScheduledForReboot);
            }
            Assert.IsTrue(File.Exists(file.FullName));
        }

        [TestMethod]
        public async Task LockedFile_IsScheduledForReboot_WhenEnabled() {
            FileInfo file = CreateFile("gesperrt.tmp");
            string scheduled = null;
            var deleter = new ItemDeleter {
                SchedulePendingDeletes = true,
                ScheduleOnReboot = path => { scheduled = path; return true; }
            };

            using (new FileStream(file.FullName, FileMode.Open, FileAccess.Read, FileShare.None)) {
                DeleteResult result = await deleter.DeleteAsync(file);

                Assert.IsTrue(result.ScheduledForReboot);
            }
            Assert.AreEqual(file.FullName, scheduled);
        }

        [TestMethod]
        public async Task EmptyDirectory_IsDeleted() {
            DirectoryInfo directory = Directory.CreateDirectory(Path.Combine(sandbox, "leer"));

            DeleteResult result = await new ItemDeleter().DeleteAsync(directory);

            Assert.AreEqual(DeleteOutcome.Deleted, result.Outcome);
            Assert.IsFalse(Directory.Exists(directory.FullName));
        }

        [TestMethod]
        public async Task DirectoryWithContent_IsKept() {
            FileInfo file = CreateFile(@"voll\rest.tmp");

            DeleteResult result = await new ItemDeleter().DeleteAsync(file.Directory);

            Assert.AreEqual(DeleteOutcome.NotEmpty, result.Outcome);
            Assert.IsTrue(File.Exists(file.FullName));
        }

        [TestMethod]
        public async Task DirectoryWithContent_IsDeleted_WhenRecursive() {
            FileInfo file = CreateFile(@"baum\unter\rest.tmp");
            var root = new DirectoryInfo(Path.Combine(sandbox, "baum"));

            DeleteResult result = await new ItemDeleter().DeleteAsync(root, recursive: true);

            Assert.AreEqual(DeleteOutcome.Deleted, result.Outcome);
            Assert.IsFalse(Directory.Exists(root.FullName));
        }

        [TestMethod]
        public async Task RecycleBin_IsUsedInsteadOfDeleting() {
            FileInfo file = CreateFile("a.tmp");
            string moved = null;
            var deleter = new ItemDeleter { ToRecycleBin = true, MoveToRecycleBin = path => { moved = path; return true; } };

            DeleteResult result = await deleter.DeleteAsync(file);

            Assert.AreEqual(DeleteOutcome.Deleted, result.Outcome);
            Assert.AreEqual(file.FullName, moved);
            Assert.IsTrue(File.Exists(file.FullName), "Gelöscht hätte nur der (hier ersetzte) Papierkorb.");
        }

        [TestMethod]
        public async Task RecycleBin_Refusing_IsAFailure() {
            FileInfo file = CreateFile("a.tmp");
            var deleter = new ItemDeleter { ToRecycleBin = true, MoveToRecycleBin = path => false };

            DeleteResult result = await deleter.DeleteAsync(file);

            Assert.AreEqual(DeleteOutcome.Failed, result.Outcome);
            Assert.IsNull(result.Error);
        }

        [TestMethod]
        public async Task RecycleBin_LeavesDirectoryWithContentAlone() {
            FileInfo file = CreateFile(@"voll\rest.tmp");
            bool called = false;
            var deleter = new ItemDeleter { ToRecycleBin = true, MoveToRecycleBin = path => { called = true; return true; } };

            DeleteResult result = await deleter.DeleteAsync(file.Directory);

            Assert.AreEqual(DeleteOutcome.NotEmpty, result.Outcome);
            Assert.IsFalse(called);
        }
    }
}
