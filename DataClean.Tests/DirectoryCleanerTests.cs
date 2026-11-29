using System;
using System.Collections.Concurrent;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using DataClean.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace DataClean.Tests {
    [TestClass]
    public class DirectoryCleanerTests {
        private string sandbox;
        private ConcurrentBag<CleanedItem> processed;
        private int counted;

        [TestInitialize]
        public void CreateSandbox() {
            sandbox = Path.Combine(Path.GetTempPath(), "DataCleanTests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(sandbox);
            processed = new ConcurrentBag<CleanedItem>();
            counted = -1;
        }

        [TestCleanup]
        public void RemoveSandbox() {
            if (Directory.Exists(sandbox)) {
                Directory.Delete(sandbox, true);
            }
        }

        private string CreateFile(string name, DateTime? lastWrite = null) {
            string path = Path.Combine(sandbox, name);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllBytes(path, new byte[100]);
            if (lastWrite.HasValue) {
                File.SetLastWriteTime(path, lastWrite.Value);
                File.SetLastAccessTime(path, lastWrite.Value);
            }
            return path;
        }

        private DirectoryCleaner Cleaner() {
            return new DirectoryCleaner {
                Counted = total => counted = total,
                Processed = item => processed.Add(item)
            };
        }

        private int Count(DeleteOutcome outcome) {
            return processed.Count(item => item.Outcome == outcome);
        }

        [TestMethod]
        public async Task Tree_IsEmptied_AndTheRootStays() {
            for (int i = 0; i < 12; i++) {
                CreateFile($"datei{i}.tmp");
            }
            CreateFile(@"a\b\tief.tmp");
            CreateFile(@"a\flach.tmp");

            await Cleaner().CleanAsync(new DirectoryInfo(sandbox), CancellationToken.None);

            Assert.IsTrue(Directory.Exists(sandbox));
            Assert.AreEqual(0, Directory.GetFileSystemEntries(sandbox).Length);
            Assert.AreEqual(16, counted, "14 Dateien und 2 Unterordner");
            Assert.AreEqual(16, processed.Count, "Jedes Element wird genau einmal gemeldet.");
            Assert.AreEqual(16, Count(DeleteOutcome.Deleted));
            Assert.AreEqual(1400, processed.Sum(item => item.Size), "Ordner zählen nicht zur Größe.");
        }

        [TestMethod]
        public async Task YoungFile_IsKept_TogetherWithItsFolder() {
            DateTime now = new DateTime(2026, 11, 29, 12, 0, 0);
            string young = CreateFile(@"neu\heute.tmp", now.AddHours(-1));
            string old = CreateFile(@"alt\damals.tmp", now.AddDays(-30));
            DirectoryCleaner cleaner = Cleaner();
            cleaner.MinFileAgeDays = 7;
            cleaner.Now = () => now;

            await cleaner.CleanAsync(new DirectoryInfo(sandbox), CancellationToken.None);

            Assert.IsTrue(File.Exists(young));
            Assert.IsFalse(File.Exists(old));
            Assert.IsFalse(Directory.Exists(Path.GetDirectoryName(old)));
            Assert.AreEqual(1, Count(DeleteOutcome.TooYoung));
            Assert.AreEqual(1, Count(DeleteOutcome.NotEmpty), "Der Ordner mit der jungen Datei bleibt stehen.");
            Assert.AreEqual(2, Count(DeleteOutcome.Deleted));
        }

        [TestMethod]
        public async Task ExcludedFile_IsKept() {
            string keep = CreateFile("wichtig.keep");
            string remove = CreateFile("unwichtig.tmp");
            DirectoryCleaner cleaner = Cleaner();
            cleaner.Deleter = new ItemDeleter { Exclude = new ExcludeRuleMatcher(new[] { "*.keep" }) };

            await cleaner.CleanAsync(new DirectoryInfo(sandbox), CancellationToken.None);

            Assert.IsTrue(File.Exists(keep));
            Assert.IsFalse(File.Exists(remove));
            Assert.AreEqual(1, Count(DeleteOutcome.Excluded));
        }

        [TestMethod]
        public async Task DryRun_DeletesNothing_ButReportsEverything() {
            CreateFile("a.tmp");
            CreateFile(@"unter\b.tmp");
            DirectoryCleaner cleaner = Cleaner();
            cleaner.Deleter = new ItemDeleter { DryRun = true };

            await cleaner.CleanAsync(new DirectoryInfo(sandbox), CancellationToken.None);

            Assert.AreEqual(2, Directory.GetFiles(sandbox, "*", SearchOption.AllDirectories).Length);
            Assert.AreEqual(3, Count(DeleteOutcome.Preview));
            Assert.IsTrue(processed.All(item => item.Removed));
        }

        [TestMethod]
        public async Task Cancellation_StopsBeforeDeleting() {
            for (int i = 0; i < 5; i++) {
                CreateFile($"datei{i}.tmp");
            }
            using (var cancellation = new CancellationTokenSource()) {
                cancellation.Cancel();

                await Assert.ThrowsExactlyAsync<OperationCanceledException>(
                    () => Cleaner().CleanAsync(new DirectoryInfo(sandbox), cancellation.Token));
            }
            Assert.AreEqual(5, Directory.GetFiles(sandbox).Length);
        }

        [TestMethod]
        public async Task Pause_IsAskedBeforeEachItem() {
            CreateFile("a.tmp");
            CreateFile("b.tmp");
            CreateFile("c.tmp");
            int asked = 0;
            DirectoryCleaner cleaner = Cleaner();
            cleaner.WaitIfPaused = token => { Interlocked.Increment(ref asked); return Task.CompletedTask; };

            await cleaner.CleanAsync(new DirectoryInfo(sandbox), CancellationToken.None);

            Assert.AreEqual(3, asked);
        }

        [TestMethod]
        public async Task DeleteAsync_RemovesAWholeTree_WhenRecursive() {
            CreateFile(@"baum\unter\rest.tmp");
            var tree = new DirectoryInfo(Path.Combine(sandbox, "baum"));

            CleanedItem cleaned = await new DirectoryCleaner { MinFileAgeDays = 365 }.DeleteAsync(tree, recursive: true);

            Assert.AreEqual(DeleteOutcome.Deleted, cleaned.Outcome);
            Assert.IsFalse(Directory.Exists(tree.FullName), "Der Altersfilter gilt hier nicht: Das Ziel ist ausdrücklich gewählt.");
        }
    }
}
