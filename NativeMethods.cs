using System;
using System.Runtime.InteropServices;

namespace DataClean {
    /// <summary>
    /// Gebündelte native Win32-API-Aufrufe (P/Invoke) für die Anwendung.
    /// Entspricht der CA1060-Empfehlung, P/Invoke-Deklarationen zentral zu halten.
    /// </summary>
    internal static class NativeMethods {
        // Elternprozess ermitteln, um den Start durch die Aufgabenplanung zu erkennen.
        [StructLayout(LayoutKind.Sequential)]
        internal struct PROCESS_BASIC_INFORMATION {
            public IntPtr ExitStatus;
            public IntPtr PebBaseAddress;
            public IntPtr AffinityMask;
            public IntPtr BasePriority;
            public IntPtr UniqueProcessId;
            public IntPtr InheritedFromUniqueProcessId;
        }

        [DllImport("ntdll.dll")]
        internal static extern int NtQueryInformationProcess(IntPtr processHandle, int informationClass,
            ref PROCESS_BASIC_INFORMATION information, int informationLength, out int returnLength);

        // Papierkorb leeren (shell32.dll)
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        internal static extern int SHEmptyRecycleBin(IntPtr hwnd, string pszRootPath, uint dwFlags);

        // SHFileOperation zum Verschieben in den Papierkorb
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        internal struct SHFILEOPSTRUCT {
            public IntPtr hwnd;
            public uint wFunc;
            public string pFrom;
            public string pTo;
            public ushort fFlags;
            public int fAnyOperationsAborted;
            public IntPtr hNameMappings;
            public string lpszProgressTitle;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        internal static extern int SHFileOperation(ref SHFILEOPSTRUCT lpFileOp);

        internal const uint FO_DELETE = 0x0003;
        internal const ushort FOF_ALLOWUNDO = 0x0040;
        internal const ushort FOF_NOCONFIRMATION = 0x0010;
        internal const ushort FOF_NOERRORUI = 0x0400;
        internal const ushort FOF_SILENT = 0x0004;

        // Flags für die SHEmptyRecycleBin-Funktion
        internal const uint SHERB_NOCONFIRMATION = 0x00000001;  // Kein Bestätigungsdialog
        internal const uint SHERB_NOPROGRESSUI = 0x00000002;    // Keine Fortschrittsanzeige
        internal const uint SHERB_NOSOUND = 0x00000004;         // Kein Sound nach dem Löschen
    }
}
