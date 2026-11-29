using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace DataClean.Services {
    public enum DeleteOutcome {
        /// <summary>Gelöscht oder in den Papierkorb verschoben.</summary>
        Deleted,
        /// <summary>Vorschau-Modus: Es wäre gelöscht worden.</summary>
        Preview,
        /// <summary>Ein Ausschlussmuster passt.</summary>
        Excluded,
        /// <summary>Jünger als das Mindestalter; das entscheidet <see cref="DirectoryCleaner"/>.</summary>
        TooYoung,
        /// <summary>Ein Ordner, in dem noch etwas liegt; er bleibt stehen.</summary>
        NotEmpty,
        /// <summary>Schon weg, etwa durch das Löschen des übergeordneten Ordners.</summary>
        AlreadyGone,
        /// <summary>Von einem Programm gesperrt.</summary>
        InUse,
        /// <summary>Keine Berechtigung.</summary>
        NoAccess,
        /// <summary>Unerwarteter Fehler; Einzelheiten stehen in <see cref="DeleteResult.Error"/>.</summary>
        Failed
    }

    public sealed class DeleteResult {
        public DeleteOutcome Outcome { get; set; }

        /// <summary>Die letzte Ausnahme; null, wenn das Verschieben in den Papierkorb ohne Ausnahme scheiterte.</summary>
        public Exception Error { get; set; }

        /// <summary>Die gesperrte Datei wird beim nächsten Neustart gelöscht.</summary>
        public bool ScheduledForReboot { get; set; }

        /// <summary>True, wenn das Element als entfernt zählt – in der Vorschau also auch ohne Löschen.</summary>
        public bool Removed {
            get { return Outcome == DeleteOutcome.Deleted || Outcome == DeleteOutcome.Preview; }
        }
    }

    /// <summary>
    /// Löscht eine einzelne Datei oder einen einzelnen Ordner und meldet, was daraus wurde. Zählen,
    /// Protokollieren und Anzeigen bleiben beim Aufrufer.
    /// </summary>
    public sealed class ItemDeleter {
        private const int MaxAttempts = 3;

        public bool DryRun { get; set; }
        public bool ToRecycleBin { get; set; }
        public bool SchedulePendingDeletes { get; set; }
        public ExcludeRuleMatcher Exclude { get; set; }

        /// <summary>Verschiebt in den Papierkorb; austauschbar, damit Tests den echten nicht füllen.</summary>
        public Func<string, bool> MoveToRecycleBin { get; set; } = MoveToRecycleBinNative;

        /// <summary>Merkt eine Datei zum Löschen beim Neustart vor; austauschbar für Tests.</summary>
        public Func<string, bool> ScheduleOnReboot { get; set; } = PendingDeleteService.ScheduleDeleteOnReboot;

        /// <summary>
        /// Ordner werden nur gelöscht, wenn sie leer sind: Was darin übrig blieb (gesperrt, ausgeschlossen,
        /// zu jung), bleibt erhalten. Nur wer einen ganzen Baum entfernen will, setzt <paramref name="recursive"/>.
        /// </summary>
        public async Task<DeleteResult> DeleteAsync(FileSystemInfo item, bool recursive = false) {
            string path = item.FullName;
            bool isFile = item is FileInfo;
            Exception lastException = null;

            if (Exclude != null && Exclude.IsExcluded(path)) {
                return new DeleteResult { Outcome = DeleteOutcome.Excluded };
            }
            if (DryRun) {
                return new DeleteResult { Outcome = DeleteOutcome.Preview };
            }

            for (int attempt = 1; attempt <= MaxAttempts; attempt++) {
                try {
                    if (!isFile && !recursive && Directory.EnumerateFileSystemEntries(path).Any()) {
                        return new DeleteResult { Outcome = DeleteOutcome.NotEmpty };
                    }

                    // Optional in den Papierkorb verschieben (umkehrbar) statt endgültig löschen.
                    if (ToRecycleBin) {
                        if (!MoveToRecycleBin(path)) {
                            break;
                        }
                        return new DeleteResult { Outcome = DeleteOutcome.Deleted };
                    }

                    // Direkt löschen, ohne vorher Attribute zu lesen: Das ist der häufigste Fall und
                    // spart mehrere Zugriffe auf die Metadaten je Element.
                    if (isFile) {
                        File.Delete(path);
                    } else {
                        Directory.Delete(path, recursive);
                    }
                    return new DeleteResult { Outcome = DeleteOutcome.Deleted };
                } catch (Exception ex) when (ex is FileNotFoundException || ex is DirectoryNotFoundException) {
                    return new DeleteResult { Outcome = DeleteOutcome.AlreadyGone };
                } catch (UnauthorizedAccessException ex) {
                    lastException = ex;
                    // Häufigste Ursache: das Attribut "schreibgeschützt". Einmal entfernen und erneut versuchen.
                    if (!TryRemoveReadOnly(item)) {
                        break; // War nicht gesetzt: ein echtes Rechteproblem, ein neuer Versuch ist zwecklos.
                    }
                } catch (IOException ex) {
                    lastException = ex;
                    if (attempt < MaxAttempts) {
                        await Task.Delay(100 * attempt).ConfigureAwait(false);
                    }
                } catch (Exception ex) when (ex is System.Security.SecurityException || ex is ArgumentException || ex is NotSupportedException) {
                    // Ungewöhnlicher Pfad: als Fehler dieses Elements werten, der Lauf geht weiter.
                    lastException = ex;
                    break;
                }
            }

            // Gesperrte oder nicht zugängliche Elemente sind beim Bereinigen erwartbar und kein Fehler.
            // Auch laufende Programme melden beim Löschen "Zugriff verweigert" statt "in Verwendung".
            if (lastException is IOException || lastException is UnauthorizedAccessException) {
                return new DeleteResult {
                    Outcome = lastException is IOException ? DeleteOutcome.InUse : DeleteOutcome.NoAccess,
                    Error = lastException,
                    ScheduledForReboot = SchedulePendingDeletes && isFile && ScheduleOnReboot(path)
                };
            }
            return new DeleteResult { Outcome = DeleteOutcome.Failed, Error = lastException };
        }

        private static bool TryRemoveReadOnly(FileSystemInfo item) {
            try {
                item.Refresh();
                if (item.Attributes.HasFlag(FileAttributes.ReadOnly)) {
                    item.Attributes &= ~FileAttributes.ReadOnly;
                    return true;
                }
            } catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException) {
                // Der nächste Löschversuch meldet den Fehler.
            }
            return false;
        }

        private static bool MoveToRecycleBinNative(string path) {
            var operation = new NativeMethods.SHFILEOPSTRUCT {
                wFunc = NativeMethods.FO_DELETE,
                // pFrom muss mit einem zusätzlichen Nullzeichen enden (doppelt null).
                pFrom = path + '\0' + '\0',
                fFlags = (ushort)(NativeMethods.FOF_ALLOWUNDO | NativeMethods.FOF_NOCONFIRMATION | NativeMethods.FOF_NOERRORUI | NativeMethods.FOF_SILENT)
            };
            int result = NativeMethods.SHFileOperation(ref operation);
            return result == 0 && operation.fAnyOperationsAborted == 0;
        }
    }
}
