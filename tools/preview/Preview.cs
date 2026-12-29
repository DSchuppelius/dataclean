// Screenshots mit Beispieldaten. OnShown ist ohne base überschrieben, DeleteForm_Shown (der Start
// der echten Bereinigung) läuft also nie. Der Modus "normal" löscht nur Dummy-Dateien im eigenen Ordner.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using DataClean;

// Die Titelzeile zeigt den Produktnamen des gestarteten Programms.
[assembly: AssemblyProduct("DataClean")]

static class R {
    public const BindingFlags Any = BindingFlags.Instance | BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public;
    public static void Set(object o, string name, object value) { typeof(DeleteForm).GetField(name, Any).SetValue(o, value); }
    public static object Get(object o, string name) { return typeof(DeleteForm).GetField(name, Any).GetValue(o); }
    public static object Call(object o, string name, params object[] args) {
        MethodInfo m = typeof(DeleteForm).GetMethods(Any).First(x => x.Name == name && x.GetParameters().Length == args.Length);
        return m.Invoke(o, args);
    }
    public static object GetSetting(string name) {
        Type t = typeof(DeleteForm).Assembly.GetType("DataClean.Properties.Settings");
        object def = t.GetProperty("Default", BindingFlags.Static | BindingFlags.Public).GetValue(null, null);
        return t.GetProperty("Item").GetValue(def, new object[] { name });
    }
    public static void SetSetting(string name, object value) {
        Type t = typeof(DeleteForm).Assembly.GetType("DataClean.Properties.Settings");
        object def = t.GetProperty("Default", BindingFlags.Static | BindingFlags.Public).GetValue(null, null);
        t.GetProperty("Item").SetValue(def, value, new object[] { name });
    }
}

class SafePreview : DeleteForm {
    public Action Ready;
    public SafePreview(bool unattended) : base(unattended) { TopMost = true; }
    protected override void OnShown(EventArgs e) { if (Ready != null) Ready(); }
}

static class Program {
    static int rc;
    static void Check(string name, bool ok) { Console.WriteLine((ok ? "OK   " : "FAIL ") + name); if (!ok) rc = 1; }

    // Der echte Mauszeiger darf den Vergleich nicht beeinflussen.
    static void ClearHover(Control parent) {
        foreach (Control c in parent.Controls) {
            FieldInfo hover = c.GetType().GetField("hovering", R.Any);
            if (hover != null && hover.FieldType == typeof(bool)) { hover.SetValue(c, false); c.Invalidate(); }
            ClearHover(c);
        }
    }

    static void Capture(Form f, string path) {
        f.Activate();
        ClearHover(f);
        f.Update();
        Application.DoEvents();
        Rectangle b = f.Bounds;
        using (var bmp = new Bitmap(b.Width, b.Height, PixelFormat.Format32bppArgb))
        using (var g = Graphics.FromImage(bmp)) {
            g.CopyFromScreen(b.Location, Point.Empty, b.Size);
            bmp.Save(path, ImageFormat.Png);
        }
    }

    static void TasksOff(DeleteForm f) {
        foreach (string off in new[] { "emptyTrash", "removeWindowsOld", "flushDnsCache", "clearEventLogs", "healthCheckEnabled", "dryRun",
                                       "createRestorePoint", "deleteToRecycleBin", "cleanBrowserCaches", "dismComponentCleanup", "cleanMinidumps",
                                       "cleanPrefetch", "cleanDeliveryOptimization", "cleanOldLogs", "emptyAllRecycleBins", "confirmBeforeDelete",
                                       "generateReport", "emailReport", "skipIfEnoughFreeSpace", "schedulePendingDeletes" }) {
            R.Set(f, off, false);
        }
        R.Set(f, "minFileAgeDays", 0);
        R.Set(f, "runHistoryRecorded", true); // Echte Lauf-Historie nicht verändern.
        R.Set(f, "excludeMatcher", new DataClean.Services.ExcludeRuleMatcher(new string[0]));
    }

    [STAThread]
    static int Main(string[] args) {
        DataClean.Services.Logger.MinimumLevel = DataClean.Services.LogLevel.None;
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        R.SetSetting("notifyByTray", false);
        R.SetSetting("notifyByEmail", false);
        // Kein Netzzugriff und keine in der Oberfläche geänderten Ordner: Es gilt nur, was der Test vorgibt.
        R.SetSetting("checkForUpdates", false);
        R.SetSetting("overrides", "notifyByTray=False\r\nnotifyByEmail=False");
        // Für Screenshots in einer anderen Sprache; ohne Vorgabe deutsch, damit die Prüfungen auf Texte stimmen.
        DataClean.Services.L.Initialize(Environment.GetEnvironmentVariable("DATACLEAN_PREVIEW_LANG") ?? "de");
        if (args[0] == "langshots") return LangShots(args[1], args[2], args[3]);
        if (args[0] == "shots") return Shots(args[1], args[2], args[3]);
        if (args[0] == "normal") return Normal();
        if (args[0] == "closing") return Closing(args[1] == "auto", args[2], args.Length > 3 ? args[3] : null);
        if (args[0] == "flow") return Flow(args[1]);
        if (args[0] == "theme") return ThemeCheck();
        if (args[0] == "regshots") return RegShots(args[1], args[2], args[3]);
        if (args[0] == "regflow") return RegFlow(args[1], args[2]);
        if (args[0] == "regtip") return RegTip(args[1]);
        return 2;
    }

    // Stellt die Einstellungen nur im Speicher um: Einziges Ziel ist der Testordner, alle Zusatzaufgaben
    // sind aus. Ein falscher Name wirft, bevor etwas passiert. Gespeichert wird nichts.
    static void SafeSettings(string sandbox, bool confirm) {
        foreach (string off in new[] { "emptyTrash", "removeWindowsOld", "flushDnsCache", "clearEventLogs", "healthCheckEnabled", "dryRun",
                                       "createRestorePoint", "deleteToRecycleBin", "cleanBrowserCaches", "dismComponentCleanup", "cleanMinidumps",
                                       "cleanPrefetch", "cleanDeliveryOptimization", "cleanOldLogs", "emptyAllRecycleBins",
                                       "generateReport", "emailReport", "skipIfEnoughFreeSpace", "schedulePendingDeletes" }) {
            R.SetSetting(off, false);
        }
        R.SetSetting("minFileAgeDays", 0);
        R.SetSetting("excludePatterns", string.Empty);
        R.SetSetting("confirmBeforeDelete", confirm);
        R.SetSetting("cleanDirectories", sandbox);
        R.SetSetting("allowedSubdirectories", sandbox); // %USERPROFILE% ist geschützt; nur der Testordner wird freigegeben.
        if ((string)R.GetSetting("cleanDirectories") != sandbox) throw new InvalidOperationException("Ziel ist nicht der Testordner");
    }

    static void RaiseSaved(Form f) {
        object page = R.Get(f, "settingsPage");
        var saved = (EventHandler)page.GetType().GetField("Saved", R.Any).GetValue(page);
        saved(page, EventArgs.Empty);
    }

    static async Task<bool> WaitFor(Func<bool> condition, int seconds) {
        DateTime end = DateTime.Now.AddSeconds(seconds);
        while (DateTime.Now < end) {
            if (condition()) return true;
            await Task.Delay(100);
        }
        return condition();
    }

    // Der echte Weg über DeleteForm_Shown und den Start-Button. Szenarien: manual, decline, auto.
    static int Flow(string scenario) {
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        if (!baseDir.Contains(@"\artifacts\design-entwurf\")) throw new InvalidOperationException("Falscher Ordner");
        string shots = Path.GetDirectoryName(baseDir.TrimEnd('\\'));
        string sandbox = Path.Combine(baseDir, "sandbox-flow");
        Directory.CreateDirectory(Path.Combine(sandbox, "unter"));
        for (int i = 0; i < 5; i++) File.WriteAllBytes(Path.Combine(sandbox, "unter", "datei" + i + ".tmp"), new byte[1024]);
        Func<int> left = () => Directory.GetFiles(sandbox, "*", SearchOption.AllDirectories).Length;

        bool auto = scenario == "auto";
        SafeSettings(sandbox, scenario != "manual");
        var f = new SafePreview(auto);
        var start = (Button)R.Get(f, "startButton");
        var finish = (Button)R.Get(f, "finishButton");
        var cancel = (Button)R.Get(f, "cancelButton");
        var title = (Label)R.Get(f, "headerTitleLabel");
        var hero = (Label)R.Get(f, "heroLabel");
        var timer = (System.Windows.Forms.Timer)R.Get(f, "dashboardTimer");
        Func<bool> finished = () => finish.Visible && !cancel.Visible;
        DialogResult answer = DialogResult.No;
        int dialogs = 0;
        bool startSeen = false;
        DateTime began = DateTime.Now;

        var poll = new System.Windows.Forms.Timer { Interval = 100 };
        poll.Tick += (s, e) => {
            if (start.Visible) startSeen = true;
            Form dialog = Application.OpenForms.Cast<Form>().FirstOrDefault(x => x != f && x.Modal);
            if (dialog != null) { dialogs++; dialog.DialogResult = answer; }
        };

        f.Ready = async () => {
            try {
                poll.Start();
                if (auto) {
                    R.Call(f, "DeleteForm_Shown", null, null);
                    return;
                }

                // Beim Öffnen passiert nichts, auch nicht nach einer Weile.
                var dirs = (List<DirectoryInfo>)R.Get(f, "cleaningDirectories");
                if (dirs.Count != 1 || dirs[0].FullName != sandbox) throw new InvalidOperationException("Ziel ist nicht der Testordner");
                R.Call(f, "DeleteForm_Shown", null, null);
                await Task.Delay(2000);
                Check("Offen: nichts geloescht", left() == 5);
                Check("Offen: wartet auf Start", title.Text == "Bereit" && start.Visible && finish.Visible && !cancel.Visible && !timer.Enabled);
                Check("Offen: zeigt das Ziel (" + hero.Text + ")", hero.Text == "1 Verzeichnis ausgewählt");
                Check("Offen: Start ganz rechts", start.Left > finish.Left);
                Capture(f, Path.Combine(shots, "flow-1-bereit.png"));

                MethodInfo show = typeof(DeleteForm).GetMethods(R.Any).First(m => m.Name == "ShowPage");
                Type pageType = typeof(DeleteForm).GetNestedType("Page", BindingFlags.NonPublic);
                show.Invoke(f, new[] { System.Enum.Parse(pageType, "Settings") });
                await Task.Delay(500);
                Check("Einstellungen erreichbar, nichts geloescht", ((Control)R.Get(f, "settingsPage")).Visible && left() == 5);
                show.Invoke(f, new[] { System.Enum.Parse(pageType, "Cleanup") });
                await Task.Delay(300);
                Capture(f, Path.Combine(shots, "flow-2-geplant.png"));
                show.Invoke(f, new[] { System.Enum.Parse(pageType, "Overview") });
                await Task.Delay(200);

                if (scenario == "decline") {
                    start.PerformClick();
                    Check("Nein: zurueck auf Bereit", await WaitFor(() => dialogs > 0 && start.Visible && title.Text == "Bereit", 10));
                    Check("Nein: nichts geloescht, Rueckfrage kam", left() == 5 && dialogs == 1 && !timer.Enabled);
                    answer = DialogResult.Yes;
                    start.PerformClick();
                    Check("Ja: Lauf fertig", await WaitFor(() => dialogs == 2 && finished(), 20));
                    Check("Ja: geloescht", left() == 0);
                } else {
                    // Geänderte Einstellung gilt für den Start: Vorschau löscht nichts.
                    R.SetSetting("dryRun", true);
                    RaiseSaved(f);
                    Check("Vorschau: Anzeige folgt der Einstellung", title.Text == "Vorschau bereit" && start.Text == "Vorschau starten");
                    start.PerformClick();
                    Check("Vorschau: Lauf fertig", await WaitFor(() => finished() && start.Visible, 20));
                    Check("Vorschau: Titel (" + title.Text + ")", title.Text == "Vorschau abgeschlossen");
                    Check("Vorschau: nichts geloescht", left() == 5);
                    int previewCount = (int)R.Get(f, "deletedItemCount");
                    DateTime firstStart = (DateTime)R.Get(f, "runStartTime");
                    Check("Vorschau: Rueckfrage entfaellt, zaehlt (" + previewCount + ")", dialogs == 0 && previewCount >= 5);

                    // Zweiter Lauf mit neuen Einstellungen: Ausschluss greift, Zähler beginnen bei null.
                    R.SetSetting("dryRun", false);
                    R.SetSetting("excludePatterns", "datei0.tmp");
                    RaiseSaved(f);
                    Check("Ergebnis bleibt nach dem Speichern stehen", title.Text == "Vorschau abgeschlossen");
                    Check("Button heisst Erneut starten", start.Text == "Erneut starten");
                    start.PerformClick();
                    await Task.Delay(300);
                    Check("Zweiter Lauf: fertig", await WaitFor(() => finished() && start.Visible, 20));
                    Check("Zweiter Lauf: Titel (" + title.Text + ")", title.Text == "Bereinigung abgeschlossen");
                    Check("Zweiter Lauf: nur Ausschluss bleibt", left() == 1 && File.Exists(Path.Combine(sandbox, "unter", "datei0.tmp")));
                    int deleted = (int)R.Get(f, "deletedItemCount");
                    Check("Zweiter Lauf: Zaehler addieren sich nicht (" + deleted + ")", deleted == 4);
                    Check("Zweiter Lauf: Laufzeit neu", (DateTime)R.Get(f, "runStartTime") > firstStart);
                    Check("Zweiter Lauf: Beenden ganz rechts", finish.Left > start.Left);
                    Capture(f, Path.Combine(shots, "flow-3-fertig.png"));
                }

                await Task.Delay(9000);
                Check("Bleibt offen", f.Visible && !f.IsDisposed);
                finish.PerformClick();
            } catch (Exception ex) {
                Check("Ablauf: " + ex.Message, false);
                Application.Exit();
            }
        };
        Application.Run(f);
        poll.Stop();
        if (auto) {
            double total = (DateTime.Now - began).TotalSeconds;
            Check("Autostart: schliesst selbst (" + total.ToString("0.0") + " s)", total > 6.5 && total < 12);
            Check("Autostart: geloescht", left() == 0);
            Check("Autostart: keine Rueckfrage, kein Start-Button", dialogs == 0 && !startSeen);
        }
        Directory.Delete(sandbox, true);
        Console.WriteLine("Main endet");
        return rc;
    }

    // Prüft das Schließen in beiden Startarten mit Dummy-Dateien im eigenen Ordner.
    // Szenarien: finish, cancel, skip, confirm-yes, confirm-no.
    static int Closing(bool auto, string scenario, string shotPath) {
        const double WaitAfterFinish = 11d; // Deutlich länger als die 7,5 s des automatischen Schließens.
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        if (!baseDir.Contains(@"\artifacts\design-entwurf\")) throw new InvalidOperationException("Falscher Ordner");
        string sandbox = Path.Combine(baseDir, "sandbox-closing");
        Directory.CreateDirectory(Path.Combine(sandbox, "unter"));
        for (int i = 0; i < 5; i++) File.WriteAllBytes(Path.Combine(sandbox, "unter", "datei" + i + ".tmp"), new byte[1024]);

        SafeSettings(sandbox, scenario.StartsWith("confirm"));
        var f = new SafePreview(auto);

        var finish = (Button)R.Get(f, "finishButton");
        var status = (Label)R.Get(f, "label1");
        var title = (Label)R.Get(f, "headerTitleLabel");
        DateTime started = DateTime.Now;
        DateTime? finishedAt = null;
        string finalStatus = null, finalTitle = null;
        bool openAfterWait = false, dialogSeen = false;
        f.Ready = () => {
            // Erst hier: OnLoad liest die Einstellungen neu ein und setzt den Laufzustand zurück.
            TasksOff(f);
            if (scenario == "skip") {
                R.Set(f, "skipIfEnoughFreeSpace", true);
                R.Set(f, "minFreeDiskPercent", 1); // 0 schaltet die Prüfung ab.
            }
            if (scenario.StartsWith("confirm")) R.Set(f, "confirmBeforeDelete", true);
            R.Set(f, "cleaningDirectories", new List<DirectoryInfo> { new DirectoryInfo(sandbox) });

            var cts = new CancellationTokenSource();
            R.Set(f, "cleanupCts", cts);
            R.Call(f, "PrepareDashboardForRun");
            if (scenario == "cancel") cts.Cancel();
            MethodInfo run = typeof(DeleteForm).GetMethod("CleanDirectories", BindingFlags.Instance | BindingFlags.NonPublic);
            Task.Run(() => (Task)run.Invoke(f, new object[] { cts.Token }));

            var poll = new System.Windows.Forms.Timer { Interval = 100 };
            poll.Tick += (s, e) => {
                Form dialog = Application.OpenForms.Cast<Form>().FirstOrDefault(x => x != f);
                if (dialog != null) {
                    dialogSeen = true;
                    dialog.DialogResult = scenario == "confirm-no" ? DialogResult.No : DialogResult.Yes;
                    return;
                }
                if (finishedAt == null && finish.Visible) finishedAt = DateTime.Now;
                if (finishedAt != null) { finalStatus = status.Text; finalTitle = title.Text; }
                if (finishedAt != null && (DateTime.Now - finishedAt.Value).TotalSeconds > WaitAfterFinish) {
                    poll.Stop();
                    openAfterWait = true;
                    if (shotPath != null) Capture(f, shotPath);
                    finish.PerformClick(); // Der Benutzer beendet die Anwendung selbst.
                }
            };
            poll.Start();
        };
        Application.Run(f);

        double total = (DateTime.Now - started).TotalSeconds;
        int left = Directory.GetFiles(sandbox, "*", SearchOption.AllDirectories).Length;
        string label = (auto ? "Autostart" : "Handstart") + "/" + scenario + ": ";
        Console.WriteLine(label + total.ToString("0.0") + " s, Status: " + finalStatus);
        if (scenario == "confirm-no") {
            Check(label + "Rueckfrage gezeigt", dialogSeen);
            Check(label + "nach Nein offen und bereit (" + finalTitle + ")", openAfterWait && finalTitle == "Bereit");
            Check(label + "nichts geloescht", left == 5);
        } else {
            Check(label + (auto ? "schliesst selbst" : "bleibt offen, bis der Benutzer beendet"), openAfterWait == !auto);
            if (scenario.StartsWith("confirm")) Check(label + (auto ? "keine Rueckfrage" : "Rueckfrage gezeigt"), dialogSeen == !auto);
            if (scenario == "skip" || scenario == "cancel") Check(label + "nichts geloescht", left == 5);
            else Check(label + "Dateien geloescht", left == 0);
            if (scenario == "finish" || scenario == "confirm-yes") {
                bool announces = finalStatus != null && finalStatus.Contains("schließt sich");
                Check(label + (auto ? "kuendigt das Schliessen an" : "kuendigt kein Schliessen an"), announces == auto);
            }
        }
        Directory.Delete(sandbox, true);
        Console.WriteLine("Main endet");
        return rc;
    }

    [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

    static bool ThemeIsDark() {
        return (bool)typeof(DeleteForm).Assembly.GetType("DesktopClasses.Oberflaeche.AppTheme").GetProperty("IsDark", BindingFlags.Static | BindingFlags.Public).GetValue(null, null);
    }
    static Color ThemeColor(string name) {
        return (Color)typeof(DeleteForm).Assembly.GetType("DesktopClasses.Oberflaeche.AppTheme").GetProperty(name, BindingFlags.Static | BindingFlags.Public).GetValue(null, null);
    }

    // Dieselbe Nachricht, die Windows beim Wechsel des App-Modus sendet, aber nur an das
    // Ereignisfenster dieses Prozesses. Die Windows-Einstellung selbst bleibt unberührt.
    static void SendSystemThemeMessage() {
        Type t = typeof(Microsoft.Win32.SystemEvents);
        object events = t.GetField("systemEvents", BindingFlags.Static | BindingFlags.NonPublic).GetValue(null);
        IntPtr hwnd = (IntPtr)t.GetField("windowHandle", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(events);
        SendMessage(hwnd, 0x001A, IntPtr.Zero, "ImmersiveColorSet");
    }

    static async Task SwitchTo(string mode, bool expectDark) {
        R.SetSetting("themeOverride", mode);
        SendSystemThemeMessage();
        for (int i = 0; i < 60 && ThemeIsDark() != expectDark; i++) await Task.Delay(50);
        await Task.Delay(150);
    }

    static int ThemeCheck() {
        var f = new SafePreview(false);
        f.Ready = async () => {
            try {
                object raw = Microsoft.Win32.Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme", null);
                Console.WriteLine("Windows AppsUseLightTheme = " + raw + ", themeOverride = " + R.GetSetting("themeOverride"));
                Check("System folgt Windows", ThemeIsDark() == (raw is int && (int)raw == 0));

                var status = (Label)R.Get(f, "label1");
                var title = (Label)R.Get(f, "headerTitleLabel");
                Color oldError = (Color)R.Get(f, "themeError");
                Color oldSuccess = (Color)R.Get(f, "themeSuccess");
                status.ForeColor = oldError;
                title.ForeColor = oldSuccess;

                var history = new HistoryForm { StartPosition = FormStartPosition.CenterScreen, TopMost = true };
                history.Show();
                await Task.Delay(300);

                await SwitchTo("Light", false);
                Check("Wechsel per Windows-Nachricht auf hell", !ThemeIsDark());
                Check("Hauptfenster neu eingefaerbt", f.BackColor == ThemeColor("Background"));
                Check("offenes Zweitfenster neu eingefaerbt", history.BackColor == ThemeColor("Background"));
                Check("Fehlerfarbe der Statuszeile bleibt Fehlerfarbe", status.ForeColor == ThemeColor("Error") && status.ForeColor != oldError);
                Check("Erfolgsfarbe der Ueberschrift bleibt Erfolgsfarbe", title.ForeColor == ThemeColor("Success") && title.ForeColor != oldSuccess);

                history.Close();
                await Task.Delay(100);

                await SwitchTo("Dark", true);
                Check("nach Schliessen des Zweitfensters weiter dunkel umschaltbar", ThemeIsDark() && f.BackColor == ThemeColor("Background"));
                Check("Fehlerfarbe zurueck im dunklen Modus", status.ForeColor == oldError);

                Color before = f.BackColor;
                SendSystemThemeMessage();
                await Task.Delay(300);
                Check("Nachricht ohne Aenderung laesst alles, wie es ist", ThemeIsDark() && f.BackColor == before && status.ForeColor == oldError);
            } catch (Exception ex) {
                Console.WriteLine("AUSNAHME: " + ex);
                rc = 1;
            }
            Application.Exit();
        };
        Application.Run(f);
        Console.WriteLine("Main endet");
        return rc;
    }

    // ---- Registry-Seite ----
    static object PageField(RegistryPage page, string name) { return typeof(RegistryPage).GetField(name, R.Any).GetValue(page); }
    static void PageSet(RegistryPage page, string name, object value) { typeof(RegistryPage).GetField(name, R.Any).SetValue(page, value); }
    static void PageClick(RegistryPage page, string method) { typeof(RegistryPage).GetMethod(method, R.Any).Invoke(page, new object[] { null, EventArgs.Empty }); }

    static async Task WaitIdle(RegistryPage page) {
        await Task.Delay(50);
        for (int i = 0; i < 600 && (bool)PageField(page, "busy"); i++) await Task.Delay(50);
        await Task.Delay(150);
    }

    static void ShowRegistryPage(DeleteForm f) {
        MethodInfo show = typeof(DeleteForm).GetMethods(R.Any).First(m => m.Name == "ShowPage");
        Type pageType = typeof(DeleteForm).GetNestedType("Page", BindingFlags.NonPublic);
        show.Invoke(f, new[] { System.Enum.Parse(pageType, "Registry") });
    }

    // Liest die echte Registry, entfernt aber nichts: Der Entfernen-Knopf wird hier nie betätigt.
    static int RegShots(string theme, string prefix, string dir) {
        if (theme == "light") R.SetSetting("themeOverride", "Light");
        var f = new SafePreview(false);
        Action<string> shot = name => Capture(f, Path.Combine(dir, prefix + "-" + theme + "-" + name + ".png"));
        f.Ready = async () => {
            TasksOff(f);
            ShowRegistryPage(f);
            await Task.Delay(500);
            shot("1-start");
            var page = (RegistryPage)R.Get(f, "registryPage");
            PageClick(page, "ScanButton_Click");
            await WaitIdle(page);
            shot("2-funde");
            ((CheckBox)PageField(page, "chkComClasses")).Checked = true;
            ((CheckBox)PageField(page, "chkTypeLibraries")).Checked = true;
            PageClick(page, "ScanButton_Click");
            await WaitIdle(page);
            shot("3-vorsicht");
            Application.Exit();
        };
        Application.Run(f);
        return rc;
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    static void ClickAt(Control control, int x, int y) {
        IntPtr pos = (IntPtr)((y << 16) | (x & 0xFFFF));
        SendMessage(control.Handle, 0x0201, (IntPtr)1, pos);
        SendMessage(control.Handle, 0x0202, IntPtr.Zero, pos);
        Application.DoEvents();
    }

    static Button FindButton(Control parent, string text) {
        foreach (Control c in parent.Controls) {
            if (c is Button b && b.Text == text) return b;
            Button inner = FindButton(c, text);
            if (inner != null) return inner;
        }
        return null;
    }

    // Beantwortet den nächsten Dialog, sobald er offen ist, und hält ihn vorher im Bild fest.
    static void AnswerNextDialog(Form owner, string answer, string screenshot) {
        var timer = new System.Windows.Forms.Timer { Interval = 500 };
        timer.Tick += (s, e) => {
            Form d = Application.OpenForms.Cast<Form>().FirstOrDefault(x => x != owner && x.Modal);
            if (d == null) return;
            timer.Stop();
            if (screenshot != null) Capture(d, screenshot);
            FindButton(d, answer).PerformClick();
        };
        timer.Start();
    }

    static string[] RealRunValues() {
        using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run")) {
            return key == null ? new string[0] : key.GetValueNames().OrderBy(n => n).ToArray();
        }
    }

    // Kompletter Durchlauf per Klick, aber nur auf einem Testschlüssel unter HKCU.
    static int RegFlow(string prefix, string dir) {
        string sandboxKey = @"Software\DataClean.Preview\" + Guid.NewGuid().ToString("N");
        string work = Path.Combine(Path.GetTempPath(), "DataClean.Preview", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(work);
        string existing = Path.Combine(work, "vorhanden.exe");
        File.WriteAllText(existing, string.Empty);
        string missingA = Path.Combine(work, "fehlt-a.exe");
        string missingB = Path.Combine(work, "fehlt-b.exe");
        string runKey = sandboxKey + @"\LocalMachine\SOFTWARE\Microsoft\Windows\CurrentVersion\Run";
        string uninstallKey = sandboxKey + @"\LocalMachine\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AltesProgramm";
        using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(runKey)) {
            key.SetValue("Gueltig", "\"" + existing + "\"");
            key.SetValue("VerwaistA", "\"" + missingA + "\" /x");
            key.SetValue("VerwaistB", missingB);
        }
        using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(uninstallKey)) {
            key.SetValue("DisplayName", "Altes Programm");
            key.SetValue("UninstallString", "\"" + missingA + "\"");
        }
        string[] realBefore = RealRunValues();

        var f = new SafePreview(false);
        f.Ready = async () => {
            try {
                TasksOff(f);
                var page = (RegistryPage)R.Get(f, "registryPage");
                string backups = Path.Combine(work, "Sicherungen");
                object sandbox = DataClean.Services.RegistryScope.Sandbox(sandboxKey);
                PageSet(page, "scope", sandbox);
                PageSet(page, "backupDirectory", backups);
                if (!ReferenceEquals(PageField(page, "scope"), sandbox)) throw new InvalidOperationException("Testschluessel nicht gesetzt");

                ShowRegistryPage(f);
                await Task.Delay(400);
                var list = (ListView)PageField(page, "issuesList");
                var remove = (Button)PageField(page, "removeButton");
                var heading = (Label)PageField(page, "lblHeading");
                var subheading = (Label)PageField(page, "lblSubheading");
                Check("vor der Pruefung nichts zu entfernen", !remove.Enabled);

                PageClick(page, "ScanButton_Click");
                await WaitIdle(page);
                Console.WriteLine("Titel: " + heading.Text);
                Check("drei Funde", list.Items.Count == 3);
                Check("Knopf nennt die Auswahl", remove.Text == "3 Einträge entfernen");
                Check("gueltiger Eintrag fehlt in der Liste", list.Items.Cast<ListViewItem>().All(r => r.Text != "Gueltig"));

                Rectangle first = list.GetItemRect(0);
                ClickAt(list, 12, first.Y + first.Height / 2);
                await Task.Delay(100);
                Check("Klick auf das Kaestchen waehlt ab", !list.Items[0].Checked);
                ClickAt(list, 250, first.Y + first.Height / 2);
                await Task.Delay(100);
                Check("Klick neben das Kaestchen aendert nichts", !list.Items[0].Checked);
                Check("Knopf zaehlt mit", remove.Text == "2 Einträge entfernen");

                string dialogShot = Path.Combine(dir, prefix + "-dialog.png");
                AnswerNextDialog(f, "Nein", dialogShot);
                PageClick(page, "RemoveButton_Click");
                await WaitIdle(page);
                Check("Nein entfernt nichts", list.Items.Count == 3 && !Directory.Exists(backups));

                string keptName = (string)list.Items[0].Text;
                AnswerNextDialog(f, "Ja", null);
                PageClick(page, "RemoveButton_Click");
                await WaitIdle(page);
                Console.WriteLine("Titel: " + heading.Text + " | " + subheading.Text);
                Check("zwei entfernt, abgewaehlter bleibt", list.Items.Count == 1 && list.Items[0].Text == keptName);
                Check("Sicherung angelegt", Directory.Exists(backups) && Directory.GetFiles(backups, "*.reg").Length == 1);
                Capture(f, Path.Combine(dir, prefix + "-entfernt.png"));

                AnswerNextDialog(f, "Ja", null);
                PageClick(page, "RestoreButton_Click");
                await WaitIdle(page);
                Console.WriteLine("Titel: " + heading.Text);
                using (var run = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(runKey))
                using (var old = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(uninstallKey)) {
                    Check("Sicherung bringt alles zurueck", run.GetValueNames().Length == 3 && old != null && (string)old.GetValue("DisplayName") == "Altes Programm");
                }

                page.PreviewOnly = true;
                Check("Vorschau-Modus bietet kein Entfernen an", !remove.Visible);
                page.PreviewOnly = false;

                Check("echter Autostart-Schluessel unveraendert", realBefore.SequenceEqual(RealRunValues()));
            } catch (Exception ex) {
                Console.WriteLine("AUSNAHME: " + ex);
                rc = 1;
            }
            Application.Exit();
        };
        Application.Run(f);
        Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(@"Software\DataClean.Preview", false);
        Directory.Delete(work, true);
        Console.WriteLine("Main endet");
        return rc;
    }

    // ---- Tooltip der Registry-Liste ----
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    static extern IntPtr GetWindow(IntPtr hWnd, uint cmd);
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    static extern bool IsWindowVisible(IntPtr hWnd);
    [System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint = "GetWindowLong")]
    static extern int GetExStyle(IntPtr hWnd, int index);

    // Fährt wie ein Benutzer mit der Maus über eine Zeile und prüft, ob der Tooltip über dem Fenster liegt.
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);

    static int RegTip(string shotPath) {
        string sandboxKey = @"Software\DataClean.Preview\" + Guid.NewGuid().ToString("N");
        string missing = Path.Combine(Path.GetTempPath(), "DataClean.Preview", Guid.NewGuid().ToString("N"), "fehlt.exe");
        Directory.CreateDirectory(Path.GetDirectoryName(missing));
        using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(sandboxKey + @"\LocalMachine\SOFTWARE\Microsoft\Windows\CurrentVersion\Run")) {
            key.SetValue("Testeintrag", "\"" + missing + "\"");
        }

        var f = new SafePreview(false);
        f.Ready = async () => {
            Point oldCursor = Cursor.Position;
            try {
                TasksOff(f);
                var page = (RegistryPage)R.Get(f, "registryPage");
                PageSet(page, "scope", DataClean.Services.RegistryScope.Sandbox(sandboxKey));
                PageSet(page, "backupDirectory", Path.Combine(Path.GetDirectoryName(missing), "Sicherungen"));
                ShowRegistryPage(f);
                await Task.Delay(300);
                PageClick(page, "ScanButton_Click");
                await WaitIdle(page);

                var list = (ListView)PageField(page, "issuesList");
                Check("ein Fund in der Liste", list.Items.Count == 1);
                IntPtr tip = SendMessage(list.Handle, 0x104E, IntPtr.Zero, IntPtr.Zero);
                Console.WriteLine("Tooltip-Fenster vorhanden: " + (tip != IntPtr.Zero));

                f.Activate();
                await Task.Delay(200);
                Rectangle row = list.GetItemRect(0);
                Point hover = list.PointToScreen(new Point(row.X + 120, row.Y + row.Height / 2));
                Cursor.Position = hover;
                // Ein echter Klick in die Zeile macht das Fenster aktiv; Tooltips erscheinen nur dann.
                mouse_event(2, 0, 0, 0, UIntPtr.Zero);
                mouse_event(4, 0, 0, 0, UIntPtr.Zero);
                await Task.Delay(200);
                Cursor.Position = new Point(hover.X + 12, hover.Y);
                await Task.Delay(50);
                Cursor.Position = new Point(hover.X + 14, hover.Y);
                bool visible = false;
                for (int i = 0; i < 80 && !visible; i++) {
                    await Task.Delay(50);
                    tip = SendMessage(list.Handle, 0x104E, IntPtr.Zero, IntPtr.Zero);
                    visible = tip != IntPtr.Zero && IsWindowVisible(tip);
                }
                Check("Tooltip erscheint beim Ueberfahren", visible);
                Console.WriteLine("Tooltip immer im Vordergrund: " + ((GetExStyle(tip, -20) & 0x8) != 0));

                bool formBelowTip = false;
                for (IntPtr h = tip; h != IntPtr.Zero; h = GetWindow(h, 2)) {
                    if (h == f.Handle) { formBelowTip = true; break; }
                }
                Check("Tooltip liegt ueber dem Hauptfenster", formBelowTip);

                await Task.Delay(150);
                Rectangle b = f.Bounds;
                using (var bmp = new Bitmap(b.Width, b.Height, PixelFormat.Format32bppArgb))
                using (var g = Graphics.FromImage(bmp)) {
                    g.CopyFromScreen(b.Location, Point.Empty, b.Size);
                    bmp.Save(shotPath, ImageFormat.Png);
                }
            } catch (Exception ex) {
                Console.WriteLine("AUSNAHME: " + ex);
                rc = 1;
            } finally {
                Cursor.Position = oldCursor;
            }
            Application.Exit();
        };
        Application.Run(f);
        Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(@"Software\DataClean.Preview", false);
        Directory.Delete(Path.GetDirectoryName(missing), true);
        Console.WriteLine("Main endet");
        return rc;
    }

    // Immer dieselben Beispieldaten, damit Vorher und Nachher vergleichbar sind.
    static int Shots(string theme, string prefix, string dir) {
        if (theme == "light") R.SetSetting("themeOverride", "Light");
        var f = new SafePreview(false);
        Action<string> shot = name => Capture(f, Path.Combine(dir, prefix + "-" + theme + "-" + name + ".png"));
        f.Ready = async () => {
            TasksOff(f);
            var dirs = new List<DirectoryInfo>();
            foreach (string d in new[] { "Temp", "INetCache", "Verlauf", @"Windows\Temp", "Prefetch", "SoftwareDistribution", "CrashDumps", "Thumbnails", "Edge-Cache", "Chrome-Cache", "Firefox-Cache", "Sonstiges" }) {
                dirs.Add(new DirectoryInfo(Path.Combine(@"C:\Users\Beispiel\AppData\Local", d)));
            }
            R.Set(f, "cleaningDirectories", dirs);
            R.Set(f, "cleanupCts", new CancellationTokenSource());
            R.Call(f, "PrepareDashboardForRun");
            R.Set(f, "totalPhases", 1);
            R.Set(f, "currentPhase", 1);
            R.Set(f, "directoriesDone", 8);
            R.Set(f, "directoriesTotal", 12);
            var bar = (DesktopClasses.Oberflaeche.NeonProgressBar)R.Get(f, "progressBar1");
            bar.Maximum = 100; bar.Value = 44;
            ((Label)R.Get(f, "phaseLabel")).Text = "Phase 1/3: Verzeichnisse bereinigen";
            ((Label)R.Get(f, "directoryValueLabel")).Text = @"C:\Users\Beispiel\AppData\Local\Temp";
            R.Set(f, "freedBytes", 742L * 1024 * 1024);
            R.Set(f, "deletedItemCount", 2418);
            R.Set(f, "skippedItemCount", 12);
            MethodInfo record = typeof(DeleteForm).GetMethods(R.Any).First(m => m.Name == "RecordActivity" && m.GetParameters().Length == 3);
            Type statusType = typeof(DeleteForm).GetNestedType("ActivityStatus", BindingFlags.NonPublic);
            string tmp = @"C:\Users\Beispiel\AppData\Local\Temp\";
            var rows = new[] {
                Tuple.Create("Skipped", tmp + "session.tmp", 18L * 1024 * 1024),
                Tuple.Create("Deleted", tmp + @"Setup\cache.tmp", 7L * 1024 * 1024),
                Tuple.Create("Skipped", tmp + "preview.tmp", 32L * 1024 * 1024),
                Tuple.Create("Deleted", tmp + "session-2.tmp", 12L * 1024 * 1024),
                Tuple.Create("Deleted", tmp + "cache.tmp", 84L * 1024 * 1024)
            };
            foreach (var row in rows) record.Invoke(f, new object[] { System.Enum.Parse(statusType, row.Item1), row.Item2, row.Item3 });
            R.Call(f, "RefreshDashboard");

            if (theme == "switch") {
                await Task.Delay(300);
                await SwitchTo("Light", false);
            }
            await Task.Delay(500);
            shot("1-laeuft");

            R.Call(f, "DetailsLink_LinkClicked", null, null);
            await Task.Delay(500);
            shot("2-details");
            R.Call(f, "DetailsLink_LinkClicked", null, null);

            R.Set(f, "totalPhases", 3);
            R.Set(f, "currentPhase", 3);
            ((Label)R.Get(f, "phaseLabel")).Text = "Phase 3/3: DISM Komponentenbereinigung";
            R.Call(f, "BeginBusyStep", "DISM Komponentenbereinigung läuft (kann dauern)", "Windows-Komponentenspeicher");
            await Task.Delay(900);
            shot("2b-dism");
            R.Call(f, "EndBusyStep");
            R.Set(f, "totalPhases", 1);
            R.Set(f, "currentPhase", 1);

            bar.Value = 100;
            R.Set(f, "directoriesDone", 12);
            R.Set(f, "overallFraction", 1d);
            R.Call(f, "SetOverallProgress", 1d);
            ((Label)R.Get(f, "phaseLabel")).Text = string.Empty;
            R.Call(f, "ShowFinishedState", "Bereinigung abgeschlossen");
            R.Call(f, "UpdateStatusLabel", R.Get(f, "label1"), "Das Fenster schließt sich automatisch.", (Color?)R.Get(f, "themeStatusText"));
            await Task.Delay(500);
            shot("3-fertig");

            MethodInfo show = typeof(DeleteForm).GetMethods(R.Any).First(m => m.Name == "ShowPage");
            Type pageType = typeof(DeleteForm).GetNestedType("Page", BindingFlags.NonPublic);
            show.Invoke(f, new[] { System.Enum.Parse(pageType, "Settings") });
            await Task.Delay(700);
            shot("4-einstellungen");
            show.Invoke(f, new[] { System.Enum.Parse(pageType, "Cleanup") });
            await Task.Delay(400);
            shot("5-bereinigung");

            var dialogTimer = new System.Windows.Forms.Timer { Interval = 700 };
            dialogTimer.Tick += (s2, e2) => {
                dialogTimer.Stop();
                Form d = Application.OpenForms.Cast<Form>().First(x => x != f);
                Capture(d, Path.Combine(dir, prefix + "-" + theme + "-6-rueckfrage.png"));
                ((Button)d.AcceptButton).PerformClick();
            };
            dialogTimer.Start();
            DesktopClasses.Oberflaeche.AppDialog.Show(f, "Es werden ca. 1,24 GB in 7 Verzeichnis(sen) bereinigt.\r\n\r\nMöchten Sie fortfahren?", "Bereinigung bestätigen", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            var history = new HistoryForm { StartPosition = FormStartPosition.CenterScreen, TopMost = true };
            history.Show();
            await Task.Delay(700);
            Capture(history, Path.Combine(dir, prefix + "-" + theme + "-7-historie.png"));
            history.Close();
            Application.Exit();
        };
        Application.Run(f);
        Console.WriteLine("Main endet");
        return rc;
    }

    // Alle Seiten in einer Sprache ("de" oder "en"), die Einstellungen zusätzlich bis ans Ende gerollt.
    static int LangShots(string language, string prefix, string dir) {
        DataClean.Services.L.Initialize(language);
        var f = new SafePreview(false);
        MethodInfo show = typeof(DeleteForm).GetMethods(R.Any).First(m => m.Name == "ShowPage");
        Type pageType = show.GetParameters()[0].ParameterType;
        f.Ready = async () => {
            foreach (string page in new[] { "Overview", "Cleanup", "Registry", "Log", "Settings" }) {
                show.Invoke(f, new[] { System.Enum.Parse(pageType, page) });
                await Task.Delay(600);
                Capture(f, Path.Combine(dir, prefix + "-" + language + "-" + page.ToLowerInvariant() + ".png"));
            }
            // Der Hinweis auf eine neue Version, ohne dafür ins Netz zu gehen.
            show.Invoke(f, new[] { System.Enum.Parse(pageType, "Overview") });
            ((Control)R.Get(f, "footerDivider3")).Visible = true;
            var update = (Label)R.Get(f, "updateLink");
            update.Text = "Version 9.9.0 ist verfügbar";
            update.Visible = true;
            await Task.Delay(600);
            Capture(f, Path.Combine(dir, prefix + "-" + language + "-update.png"));
            show.Invoke(f, new[] { System.Enum.Parse(pageType, "Settings") });
            object settings = R.Get(f, "settingsPage");
            var scroll = (ScrollableControl)settings.GetType().GetField("settingsScroll", R.Any).GetValue(settings);
            for (int part = 2; part <= 4; part++) {
                scroll.AutoScrollPosition = new Point(0, (part - 1) * 400);
                await Task.Delay(600);
                Capture(f, Path.Combine(dir, prefix + "-" + language + "-settings-" + part + ".png"));
            }

            // Sprachwechsel im offenen Fenster, wie ihn das Speichern der Einstellungen auslöst.
            string other = language == "en" ? "de" : "en";
            DataClean.Services.L.Initialize(other);
            DataClean.Services.L.Reapply();
            foreach (string page in new[] { "Settings", "Registry", "Overview" }) {
                show.Invoke(f, new[] { System.Enum.Parse(pageType, page) });
                await Task.Delay(600);
                Capture(f, Path.Combine(dir, prefix + "-" + language + "-nach-" + other + "-" + page.ToLowerInvariant() + ".png"));
            }
            Environment.Exit(0);
        };
        Application.Run(f);
        return 0;
    }

    // Echter Lauf mit Dummy-Dateien: Löschen und automatisches Schließen dürfen sich nicht ändern.
    static int Normal() {
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        if (!baseDir.Contains(@"\artifacts\design-entwurf\")) throw new InvalidOperationException("Falscher Ordner");
        string sandbox = Path.Combine(baseDir, "sandbox");
        Directory.CreateDirectory(Path.Combine(sandbox, "unter"));
        for (int i = 0; i < 20; i++) File.WriteAllBytes(Path.Combine(sandbox, "unter", "datei" + i + ".tmp"), new byte[1024]);

        var f = new SafePreview(true);
        TasksOff(f);
        R.Set(f, "confirmBeforeDelete", true);
        R.Set(f, "cleaningDirectories", new List<DirectoryInfo> { new DirectoryInfo(sandbox) });
        DateTime started = DateTime.Now;
        f.Ready = () => {
            var cts = new CancellationTokenSource();
            R.Set(f, "cleanupCts", cts);
            R.Call(f, "PrepareDashboardForRun");
            MethodInfo run = typeof(DeleteForm).GetMethod("CleanDirectories", BindingFlags.Instance | BindingFlags.NonPublic);
            Task.Run(() => (Task)run.Invoke(f, new object[] { cts.Token }));
        };
        Application.Run(f);
        double total = (DateTime.Now - started).TotalSeconds;
        Check("Schliesst automatisch (" + total.ToString("0.0") + " s)", total > 6.5 && total < 12);
        Check("Dateien geloescht", Directory.GetFiles(sandbox, "*", SearchOption.AllDirectories).Length == 0);
        Directory.Delete(sandbox, true);
        Console.WriteLine("Main endet");
        return rc;
    }
}
