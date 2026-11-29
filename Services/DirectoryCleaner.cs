using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace DataClean.Services {
    /// <summary>Was aus einer Datei oder einem Ordner beim Bereinigen wurde.</summary>
    public sealed class CleanedItem {
        public FileSystemInfo Item { get; set; }
        public DeleteOutcome Outcome { get; set; }

        /// <summary>Größe der Datei; bei Ordnern 0, weil ihre Dateien einzeln gezählt werden.</summary>
        public long Size { get; set; }

        public Exception Error { get; set; }
        public bool ScheduledForReboot { get; set; }

        /// <summary>True, wenn das Element als entfernt zählt – in der Vorschau also auch ohne Löschen.</summary>
        public bool Removed {
            get { return Outcome == DeleteOutcome.Deleted || Outcome == DeleteOutcome.Preview; }
        }
    }

    /// <summary>
    /// Leert einen Ordnerbaum: erst die Dateien (nebeneinander), dann die leer gewordenen Unterordner
    /// von unten nach oben. Der Startordner selbst bleibt stehen. Zählen, Protokollieren und Anzeigen
    /// übernimmt der Aufrufer über die Rückrufe; sie können aus mehreren Threads zugleich kommen.
    /// </summary>
    public sealed class DirectoryCleaner {
        public ItemDeleter Deleter { get; set; } = new ItemDeleter();

        /// <summary>Dateien, die jünger sind, bleiben liegen. 0 schaltet den Filter ab.</summary>
        public int MinFileAgeDays { get; set; }

        public Func<DateTime> Now { get; set; } = () => DateTime.Now;

        /// <summary>An die CPU gekoppelt, aber begrenzt, um das Dateisystem nicht zu überlasten.</summary>
        public int MaxParallel { get; set; } = Math.Min(Environment.ProcessorCount * 2, 8);

        /// <summary>Hält vor jedem Element an, solange der Lauf pausiert ist.</summary>
        public Func<CancellationToken, Task> WaitIfPaused { get; set; } = token => Task.CompletedTask;

        /// <summary>Ein Unterordner ließ sich nicht lesen und wird ausgelassen.</summary>
        public Action<DirectoryInfo> Unreadable { get; set; }

        /// <summary>Der Baum ist eingelesen: So viele Elemente folgen über <see cref="Processed"/>.</summary>
        public Action<int> Counted { get; set; }

        /// <summary>Genau einmal je Datei und Unterordner, mit dem Ergebnis.</summary>
        public Action<CleanedItem> Processed { get; set; }

        public async Task CleanAsync(DirectoryInfo root, CancellationToken cancellationToken) {
            List<DirectoryInfo> readable = DirectoryWalker.Walk(root, Unreadable).ToList();
            List<FileInfo> files = readable.SelectMany(DirectoryWalker.EnumerateFiles).ToList();

            // Tiefste Ordner zuerst, damit untergeordnete vor den übergeordneten gelöscht werden.
            List<DirectoryInfo> directories = readable
                .Where(directory => !ReferenceEquals(directory, root))
                .OrderByDescending(directory => directory.FullName.Count(c => c == Path.DirectorySeparatorChar))
                .ToList();

            Counted?.Invoke(files.Count + directories.Count);

            await DeleteFilesAsync(files, cancellationToken).ConfigureAwait(false);
            foreach (DirectoryInfo directory in directories) {
                await ProcessAsync(directory, cancellationToken).ConfigureAwait(false);
            }
        }

        /// <summary>
        /// Löscht ein einzelnes Element ohne Altersfilter und ohne Rückruf – für Ziele, die der
        /// Aufrufer selbst ausgewählt hat, etwa eine bestimmte Datei oder einen ganzen Baum.
        /// </summary>
        public async Task<CleanedItem> DeleteAsync(FileSystemInfo item, bool recursive = false) {
            long size = item is FileInfo file ? LengthOf(file) : 0;
            DeleteResult result = await Deleter.DeleteAsync(item, recursive).ConfigureAwait(false);
            return new CleanedItem {
                Item = item,
                Outcome = result.Outcome,
                Size = size,
                Error = result.Error,
                ScheduledForReboot = result.ScheduledForReboot
            };
        }

        private async Task DeleteFilesAsync(IReadOnlyList<FileInfo> files, CancellationToken cancellationToken) {
            // Bei sehr wenigen Dateien lohnt das Nebeneinander nicht.
            if (files.Count < 2 || MaxParallel <= 1) {
                foreach (FileInfo file in files) {
                    await ProcessAsync(file, cancellationToken).ConfigureAwait(false);
                }
                return;
            }

            using (var throttler = new SemaphoreSlim(MaxParallel)) {
                var tasks = new List<Task>(files.Count);
                foreach (FileInfo file in files) {
                    await WaitIfPaused(cancellationToken).ConfigureAwait(false);
                    cancellationToken.ThrowIfCancellationRequested();
                    await throttler.WaitAsync(cancellationToken).ConfigureAwait(false);

                    FileInfo current = file;
                    tasks.Add(Task.Run(async () => {
                        try {
                            await ProcessAsync(current, cancellationToken, waitIfPaused: false).ConfigureAwait(false);
                        } finally {
                            throttler.Release();
                        }
                    }, cancellationToken));
                }
                await Task.WhenAll(tasks).ConfigureAwait(false);
            }
        }

        private async Task ProcessAsync(FileSystemInfo item, CancellationToken cancellationToken, bool waitIfPaused = true) {
            if (waitIfPaused) {
                await WaitIfPaused(cancellationToken).ConfigureAwait(false);
            }
            cancellationToken.ThrowIfCancellationRequested();

            CleanedItem cleaned = IsTooYoung(item)
                ? new CleanedItem { Item = item, Outcome = DeleteOutcome.TooYoung, Size = item is FileInfo young ? LengthOf(young) : 0 }
                : await DeleteAsync(item).ConfigureAwait(false);
            Processed?.Invoke(cleaned);
        }

        // Der Altersfilter gilt nur für Dateien; leere Ordner werden weiterhin entfernt.
        private bool IsTooYoung(FileSystemInfo item) {
            if (MinFileAgeDays <= 0 || !(item is FileInfo file)) {
                return false;
            }
            try {
                // Die Zeitstempel stammen aus der Enumeration, es ist kein weiterer Zugriff nötig.
                return FileAgeFilter.ShouldSkip(file.LastWriteTime, file.LastAccessTime, MinFileAgeDays, Now());
            } catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) {
                return false;
            }
        }

        private static long LengthOf(FileInfo file) {
            try {
                return file.Length;
            } catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) {
                return 0;
            }
        }
    }
}
