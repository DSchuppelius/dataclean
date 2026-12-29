namespace DataClean {
    partial class SettingsPage {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing) {
            if (disposing && (components != null)) {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Vom Komponenten-Designer generierter Code

        private void InitializeComponent() {
            this.lblHeading = new System.Windows.Forms.Label();
            this.lblSubheading = new System.Windows.Forms.Label();
            this.settingsScroll = new DesktopClasses.Oberflaeche.ScrollHostPanel();
            this.settingsLayout = new System.Windows.Forms.TableLayoutPanel();
            this.grpProfile = new DesktopClasses.Oberflaeche.CardPanel();
            this.cmbProfile = new DesktopClasses.Oberflaeche.ThemedComboBox();
            this.btnLoadProfile = new DesktopClasses.Oberflaeche.ThemedButton();
            this.btnSaveProfile = new DesktopClasses.Oberflaeche.ThemedButton();
            this.btnDeleteProfile = new DesktopClasses.Oberflaeche.ThemedButton();
            this.grpCleanup = new DesktopClasses.Oberflaeche.CardPanel();
            this.chkDryRun = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkCreateRestorePoint = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkDeleteToRecycleBin = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkConfirmBeforeDelete = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkCleanBrowserCaches = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkDismComponentCleanup = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkCleanMinidumps = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkCleanPrefetch = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkCleanDeliveryOptimization = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkEmptyAllRecycleBins = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkCleanOldLogs = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.numOldLogAgeDays = new DesktopClasses.Oberflaeche.ThemedNumericUpDown();
            this.lblOldLogAgeDays = new System.Windows.Forms.Label();
            this.grpReport = new DesktopClasses.Oberflaeche.CardPanel();
            this.chkGenerateReport = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.lblReportPath = new System.Windows.Forms.Label();
            this.txtReportPath = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.btnBrowseReportPath = new DesktopClasses.Oberflaeche.ThemedButton();
            this.lblReportFormat = new System.Windows.Forms.Label();
            this.cmbReportFormat = new DesktopClasses.Oberflaeche.ThemedComboBox();
            this.chkEmailReport = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.lblSmtpUser = new System.Windows.Forms.Label();
            this.txtSmtpUser = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.lblSmtpPassword = new System.Windows.Forms.Label();
            this.txtSmtpPassword = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.grpExclude = new DesktopClasses.Oberflaeche.CardPanel();
            this.txtExcludePatterns = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.lblExcludeHint = new System.Windows.Forms.Label();
            this.grpSchedule = new DesktopClasses.Oberflaeche.CardPanel();
            this.chkScheduleEnabled = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.lblScheduleTime = new System.Windows.Forms.Label();
            this.dtpScheduleTime = new DesktopClasses.Oberflaeche.ThemedTimePicker();
            this.chkSkipIfEnoughFreeSpace = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.grpGeneral = new DesktopClasses.Oberflaeche.CardPanel();
            this.chkVerboseLogging = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkSchedulePendingDeletes = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.lblTheme = new System.Windows.Forms.Label();
            this.cmbTheme = new DesktopClasses.Oberflaeche.ThemedComboBox();
            this.lblLanguage = new System.Windows.Forms.Label();
            this.cmbLanguage = new DesktopClasses.Oberflaeche.ThemedComboBox();
            this.chkCheckForUpdates = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkEmptyTrash = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkFlushDnsCache = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkRemoveWindowsOld = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkClearEventLogs = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.grpProtect = new DesktopClasses.Oberflaeche.CardPanel();
            this.lblProtected = new System.Windows.Forms.Label();
            this.txtProtectedDirectories = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.lblAllowed = new System.Windows.Forms.Label();
            this.txtAllowedSubdirectories = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.lblProtectHint = new System.Windows.Forms.Label();
            this.grpFolders = new DesktopClasses.Oberflaeche.CardPanel();
            this.txtCleanDirectories = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.lblFoldersHint = new System.Windows.Forms.Label();
            this.btnAddFolder = new DesktopClasses.Oberflaeche.ThemedButton();
            this.btnDefaultFolders = new DesktopClasses.Oberflaeche.ThemedButton();
            this.lblMinFileAge = new System.Windows.Forms.Label();
            this.numMinFileAgeDays = new DesktopClasses.Oberflaeche.ThemedNumericUpDown();
            this.lblMinFileAgeUnit = new System.Windows.Forms.Label();
            this.grpMail = new DesktopClasses.Oberflaeche.CardPanel();
            this.lblSmtpHost = new System.Windows.Forms.Label();
            this.txtSmtpHost = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.lblSmtpPort = new System.Windows.Forms.Label();
            this.numSmtpPort = new DesktopClasses.Oberflaeche.ThemedNumericUpDown();
            this.lblMailFrom = new System.Windows.Forms.Label();
            this.txtMailFrom = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.lblMailTo = new System.Windows.Forms.Label();
            this.txtMailTo = new DesktopClasses.Oberflaeche.ThemedTextBox();
            this.chkSmtpSsl = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.btnTestMail = new DesktopClasses.Oberflaeche.ThemedButton();
            this.grpHealth = new DesktopClasses.Oberflaeche.CardPanel();
            this.chkHealthCheck = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.lblMinFreeDisk = new System.Windows.Forms.Label();
            this.numMinFreeDiskPercent = new DesktopClasses.Oberflaeche.ThemedNumericUpDown();
            this.lblMinFreeDiskUnit = new System.Windows.Forms.Label();
            this.chkNotifyTray = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.chkNotifyEmail = new DesktopClasses.Oberflaeche.ThemedCheckBox();
            this.saveStatus = new DesktopClasses.Oberflaeche.IconLabel();
            this.btnSave = new DesktopClasses.Oberflaeche.ThemedButton();
            this.btnRevert = new DesktopClasses.Oberflaeche.ThemedButton();
            ((System.ComponentModel.ISupportInitialize)(this.numOldLogAgeDays)).BeginInit();
            this.settingsScroll.SuspendLayout();
            this.settingsLayout.SuspendLayout();
            this.grpProfile.SuspendLayout();
            this.grpCleanup.SuspendLayout();
            this.grpReport.SuspendLayout();
            this.grpExclude.SuspendLayout();
            this.grpSchedule.SuspendLayout();
            this.grpGeneral.SuspendLayout();
            this.grpFolders.SuspendLayout();
            this.grpMail.SuspendLayout();
            this.grpHealth.SuspendLayout();
            this.grpProtect.SuspendLayout();
            this.SuspendLayout();
            //
            // lblHeading
            //
            this.lblHeading.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.lblHeading.Font = new System.Drawing.Font("Segoe UI Semibold", 18F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHeading.Location = new System.Drawing.Point(20, 11);
            this.lblHeading.Name = "lblHeading";
            this.lblHeading.Size = new System.Drawing.Size(767, 44);
            this.lblHeading.TabIndex = 0;
            this.lblHeading.Text = "Einstellungen";
            //
            // lblSubheading
            //
            this.lblSubheading.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.lblSubheading.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblSubheading.Location = new System.Drawing.Point(22, 54);
            this.lblSubheading.Name = "lblSubheading";
            this.lblSubheading.Size = new System.Drawing.Size(765, 26);
            this.lblSubheading.TabIndex = 1;
            this.lblSubheading.Tag = "subtle";
            this.lblSubheading.Text = "Änderungen gelten ab dem nächsten Lauf.";
            //
            // settingsScroll
            //
            this.settingsScroll.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)
            | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.settingsScroll.AutoScroll = true;
            this.settingsScroll.Controls.Add(this.settingsLayout);
            this.settingsScroll.Location = new System.Drawing.Point(0, 93);
            this.settingsScroll.Name = "settingsScroll";
            this.settingsScroll.Padding = new System.Windows.Forms.Padding(4, 0, 0, 0);
            this.settingsScroll.Size = new System.Drawing.Size(794, 476);
            this.settingsScroll.TabIndex = 2;
            //
            // settingsLayout
            //
            this.settingsLayout.ColumnCount = 2;
            this.settingsLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 50F));
            this.settingsLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 50F));
            this.settingsLayout.Controls.Add(this.grpProfile, 0, 0);
            this.settingsLayout.Controls.Add(this.grpCleanup, 0, 1);
            this.settingsLayout.Controls.Add(this.grpFolders, 0, 2);
            this.settingsLayout.Controls.Add(this.grpExclude, 1, 2);
            this.settingsLayout.Controls.Add(this.grpProtect, 0, 3);
            this.settingsLayout.Controls.Add(this.grpReport, 0, 4);
            this.settingsLayout.Controls.Add(this.grpMail, 1, 4);
            this.settingsLayout.Controls.Add(this.grpSchedule, 0, 5);
            this.settingsLayout.Controls.Add(this.grpGeneral, 0, 6);
            this.settingsLayout.Controls.Add(this.grpHealth, 1, 6);
            this.settingsLayout.Dock = System.Windows.Forms.DockStyle.Top;
            this.settingsLayout.Location = new System.Drawing.Point(4, 0);
            this.settingsLayout.Margin = new System.Windows.Forms.Padding(0);
            this.settingsLayout.Name = "settingsLayout";
            this.settingsLayout.RowCount = 7;
            this.settingsLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 64F));
            this.settingsLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 234F));
            this.settingsLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 252F));
            this.settingsLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 204F));
            this.settingsLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 152F));
            this.settingsLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 152F));
            this.settingsLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 164F));
            this.settingsLayout.SetColumnSpan(this.grpProfile, 2);
            this.settingsLayout.SetColumnSpan(this.grpCleanup, 2);
            this.settingsLayout.SetColumnSpan(this.grpProtect, 2);
            this.settingsLayout.SetRowSpan(this.grpMail, 2);
            this.settingsLayout.Size = new System.Drawing.Size(790, 1222);
            this.settingsLayout.TabIndex = 0;
            //
            // grpProfile
            //
            this.grpProfile.Controls.Add(this.cmbProfile);
            this.grpProfile.Controls.Add(this.btnLoadProfile);
            this.grpProfile.Controls.Add(this.btnSaveProfile);
            this.grpProfile.Controls.Add(this.btnDeleteProfile);
            this.grpProfile.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpProfile.Location = new System.Drawing.Point(0, 0);
            this.grpProfile.Margin = new System.Windows.Forms.Padding(0, 0, 0, 12);
            this.grpProfile.Name = "grpProfile";
            this.grpProfile.Size = new System.Drawing.Size(763, 52);
            this.grpProfile.TabIndex = 0;
            this.grpProfile.Title = "Profil";
            //
            // cmbProfile
            //
            this.cmbProfile.FormattingEnabled = true;
            this.cmbProfile.Location = new System.Drawing.Point(82, 13);
            this.cmbProfile.Name = "cmbProfile";
            this.cmbProfile.Size = new System.Drawing.Size(270, 26);
            this.cmbProfile.TabIndex = 0;
            //
            // btnLoadProfile
            //
            this.btnLoadProfile.Location = new System.Drawing.Point(364, 12);
            this.btnLoadProfile.Name = "btnLoadProfile";
            this.btnLoadProfile.Size = new System.Drawing.Size(96, 28);
            this.btnLoadProfile.TabIndex = 1;
            this.btnLoadProfile.Text = "Laden";
            this.btnLoadProfile.Click += new System.EventHandler(this.btnLoadProfile_Click);
            //
            // btnSaveProfile
            //
            this.btnSaveProfile.Location = new System.Drawing.Point(468, 12);
            this.btnSaveProfile.Name = "btnSaveProfile";
            this.btnSaveProfile.Size = new System.Drawing.Size(96, 28);
            this.btnSaveProfile.TabIndex = 2;
            this.btnSaveProfile.Text = "Speichern";
            this.btnSaveProfile.Click += new System.EventHandler(this.btnSaveProfile_Click);
            //
            // btnDeleteProfile
            //
            this.btnDeleteProfile.Kind = DesktopClasses.Oberflaeche.ButtonKind.Danger;
            this.btnDeleteProfile.Location = new System.Drawing.Point(572, 12);
            this.btnDeleteProfile.Name = "btnDeleteProfile";
            this.btnDeleteProfile.Size = new System.Drawing.Size(96, 28);
            this.btnDeleteProfile.TabIndex = 3;
            this.btnDeleteProfile.Text = "Löschen";
            this.btnDeleteProfile.Click += new System.EventHandler(this.btnDeleteProfile_Click);
            //
            // grpCleanup
            //
            this.grpCleanup.Controls.Add(this.chkDryRun);
            this.grpCleanup.Controls.Add(this.chkCreateRestorePoint);
            this.grpCleanup.Controls.Add(this.chkDeleteToRecycleBin);
            this.grpCleanup.Controls.Add(this.chkConfirmBeforeDelete);
            this.grpCleanup.Controls.Add(this.chkCleanBrowserCaches);
            this.grpCleanup.Controls.Add(this.chkDismComponentCleanup);
            this.grpCleanup.Controls.Add(this.chkCleanMinidumps);
            this.grpCleanup.Controls.Add(this.chkCleanPrefetch);
            this.grpCleanup.Controls.Add(this.chkCleanDeliveryOptimization);
            this.grpCleanup.Controls.Add(this.chkEmptyAllRecycleBins);
            this.grpCleanup.Controls.Add(this.chkCleanOldLogs);
            this.grpCleanup.Controls.Add(this.numOldLogAgeDays);
            this.grpCleanup.Controls.Add(this.lblOldLogAgeDays);
            this.grpCleanup.Controls.Add(this.chkEmptyTrash);
            this.grpCleanup.Controls.Add(this.chkFlushDnsCache);
            this.grpCleanup.Controls.Add(this.chkRemoveWindowsOld);
            this.grpCleanup.Controls.Add(this.chkClearEventLogs);
            this.grpCleanup.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpCleanup.Location = new System.Drawing.Point(0, 64);
            this.grpCleanup.Margin = new System.Windows.Forms.Padding(0, 0, 0, 12);
            this.grpCleanup.Name = "grpCleanup";
            this.grpCleanup.Size = new System.Drawing.Size(763, 222);
            this.grpCleanup.TabIndex = 1;
            this.grpCleanup.Title = "Bereinigungsoptionen";
            //
            // chkDryRun
            //
            this.chkDryRun.AutoSize = true;
            this.chkDryRun.Location = new System.Drawing.Point(20, 46);
            this.chkDryRun.Name = "chkDryRun";
            this.chkDryRun.Size = new System.Drawing.Size(240, 22);
            this.chkDryRun.TabIndex = 0;
            this.chkDryRun.Text = "Vorschau-Modus (nichts wird gelöscht)";
            //
            // chkCreateRestorePoint
            //
            this.chkCreateRestorePoint.AutoSize = true;
            this.chkCreateRestorePoint.Location = new System.Drawing.Point(20, 74);
            this.chkCreateRestorePoint.Name = "chkCreateRestorePoint";
            this.chkCreateRestorePoint.Size = new System.Drawing.Size(240, 22);
            this.chkCreateRestorePoint.TabIndex = 1;
            this.chkCreateRestorePoint.Text = "Systemwiederherstellungspunkt anlegen";
            //
            // chkDeleteToRecycleBin
            //
            this.chkDeleteToRecycleBin.AutoSize = true;
            this.chkDeleteToRecycleBin.Location = new System.Drawing.Point(20, 102);
            this.chkDeleteToRecycleBin.Name = "chkDeleteToRecycleBin";
            this.chkDeleteToRecycleBin.Size = new System.Drawing.Size(190, 22);
            this.chkDeleteToRecycleBin.TabIndex = 2;
            this.chkDeleteToRecycleBin.Text = "In den Papierkorb verschieben";
            //
            // chkConfirmBeforeDelete
            //
            this.chkConfirmBeforeDelete.AutoSize = true;
            this.chkConfirmBeforeDelete.Location = new System.Drawing.Point(20, 130);
            this.chkConfirmBeforeDelete.Name = "chkConfirmBeforeDelete";
            this.chkConfirmBeforeDelete.Size = new System.Drawing.Size(240, 22);
            this.chkConfirmBeforeDelete.TabIndex = 3;
            this.chkConfirmBeforeDelete.Text = "Vor dem Löschen nachfragen (Vorschau)";
            //
            // chkCleanBrowserCaches
            //
            this.chkCleanBrowserCaches.AutoSize = true;
            this.chkCleanBrowserCaches.Location = new System.Drawing.Point(272, 46);
            this.chkCleanBrowserCaches.Name = "chkCleanBrowserCaches";
            this.chkCleanBrowserCaches.Size = new System.Drawing.Size(150, 22);
            this.chkCleanBrowserCaches.TabIndex = 4;
            this.chkCleanBrowserCaches.Text = "Browser-Caches leeren";
            //
            // chkDismComponentCleanup
            //
            this.chkDismComponentCleanup.AutoSize = true;
            this.chkDismComponentCleanup.Location = new System.Drawing.Point(272, 74);
            this.chkDismComponentCleanup.Name = "chkDismComponentCleanup";
            this.chkDismComponentCleanup.Size = new System.Drawing.Size(200, 22);
            this.chkDismComponentCleanup.TabIndex = 5;
            this.chkDismComponentCleanup.Text = "DISM Komponentenbereinigung";
            //
            // chkCleanMinidumps
            //
            this.chkCleanMinidumps.AutoSize = true;
            this.chkCleanMinidumps.Location = new System.Drawing.Point(272, 102);
            this.chkCleanMinidumps.Name = "chkCleanMinidumps";
            this.chkCleanMinidumps.Size = new System.Drawing.Size(165, 22);
            this.chkCleanMinidumps.TabIndex = 6;
            this.chkCleanMinidumps.Text = "Absturz-Dumps entfernen";
            //
            // chkCleanPrefetch
            //
            this.chkCleanPrefetch.AutoSize = true;
            this.chkCleanPrefetch.Location = new System.Drawing.Point(272, 130);
            this.chkCleanPrefetch.Name = "chkCleanPrefetch";
            this.chkCleanPrefetch.Size = new System.Drawing.Size(130, 22);
            this.chkCleanPrefetch.TabIndex = 7;
            this.chkCleanPrefetch.Text = "Prefetch bereinigen";
            //
            // chkCleanDeliveryOptimization
            //
            this.chkCleanDeliveryOptimization.AutoSize = true;
            this.chkCleanDeliveryOptimization.Location = new System.Drawing.Point(500, 46);
            this.chkCleanDeliveryOptimization.Name = "chkCleanDeliveryOptimization";
            this.chkCleanDeliveryOptimization.Size = new System.Drawing.Size(180, 22);
            this.chkCleanDeliveryOptimization.TabIndex = 8;
            this.chkCleanDeliveryOptimization.Text = "Delivery Optimization leeren";
            //
            // chkEmptyAllRecycleBins
            //
            this.chkEmptyAllRecycleBins.AutoSize = true;
            this.chkEmptyAllRecycleBins.Location = new System.Drawing.Point(500, 74);
            this.chkEmptyAllRecycleBins.Name = "chkEmptyAllRecycleBins";
            this.chkEmptyAllRecycleBins.Size = new System.Drawing.Size(205, 22);
            this.chkEmptyAllRecycleBins.TabIndex = 9;
            this.chkEmptyAllRecycleBins.Text = "Papierkorb aller Laufwerke leeren";
            //
            // chkCleanOldLogs
            //
            this.chkCleanOldLogs.AutoSize = true;
            this.chkCleanOldLogs.Location = new System.Drawing.Point(500, 102);
            this.chkCleanOldLogs.Name = "chkCleanOldLogs";
            this.chkCleanOldLogs.Size = new System.Drawing.Size(180, 22);
            this.chkCleanOldLogs.TabIndex = 10;
            this.chkCleanOldLogs.Text = "Alte Protokolle entfernen ab";
            //
            // numOldLogAgeDays
            //
            this.numOldLogAgeDays.Location = new System.Drawing.Point(524, 129);
            this.numOldLogAgeDays.Maximum = new decimal(new int[] {
            3650,
            0,
            0,
            0});
            this.numOldLogAgeDays.Name = "numOldLogAgeDays";
            this.numOldLogAgeDays.Size = new System.Drawing.Size(80, 23);
            this.numOldLogAgeDays.TabIndex = 11;
            this.numOldLogAgeDays.Value = new decimal(new int[] {
            30,
            0,
            0,
            0});
            //
            // lblOldLogAgeDays
            //
            this.lblOldLogAgeDays.AutoSize = true;
            this.lblOldLogAgeDays.Location = new System.Drawing.Point(610, 133);
            this.lblOldLogAgeDays.Name = "lblOldLogAgeDays";
            this.lblOldLogAgeDays.Size = new System.Drawing.Size(32, 15);
            this.lblOldLogAgeDays.TabIndex = 12;
            this.lblOldLogAgeDays.Text = "Tage";
            //
            // chkEmptyTrash
            //
            this.chkEmptyTrash.AutoSize = true;
            this.chkEmptyTrash.Location = new System.Drawing.Point(20, 158);
            this.chkEmptyTrash.Name = "chkEmptyTrash";
            this.chkEmptyTrash.Size = new System.Drawing.Size(130, 22);
            this.chkEmptyTrash.TabIndex = 13;
            this.chkEmptyTrash.Text = "Papierkorb leeren";
            //
            // chkFlushDnsCache
            //
            this.chkFlushDnsCache.AutoSize = true;
            this.chkFlushDnsCache.Location = new System.Drawing.Point(272, 158);
            this.chkFlushDnsCache.Name = "chkFlushDnsCache";
            this.chkFlushDnsCache.Size = new System.Drawing.Size(130, 22);
            this.chkFlushDnsCache.TabIndex = 14;
            this.chkFlushDnsCache.Text = "DNS-Cache leeren";
            //
            // chkRemoveWindowsOld
            //
            this.chkRemoveWindowsOld.AutoSize = true;
            this.chkRemoveWindowsOld.Location = new System.Drawing.Point(500, 158);
            this.chkRemoveWindowsOld.Name = "chkRemoveWindowsOld";
            this.chkRemoveWindowsOld.Size = new System.Drawing.Size(160, 22);
            this.chkRemoveWindowsOld.TabIndex = 15;
            this.chkRemoveWindowsOld.Text = "Windows.old entfernen";
            //
            // chkClearEventLogs
            //
            this.chkClearEventLogs.AutoSize = true;
            this.chkClearEventLogs.Location = new System.Drawing.Point(20, 186);
            this.chkClearEventLogs.Name = "chkClearEventLogs";
            this.chkClearEventLogs.Size = new System.Drawing.Size(130, 22);
            this.chkClearEventLogs.TabIndex = 16;
            this.chkClearEventLogs.Text = "Event-Logs leeren";
            //
            // grpProtect
            //
            this.grpProtect.Controls.Add(this.lblProtected);
            this.grpProtect.Controls.Add(this.txtProtectedDirectories);
            this.grpProtect.Controls.Add(this.lblAllowed);
            this.grpProtect.Controls.Add(this.txtAllowedSubdirectories);
            this.grpProtect.Controls.Add(this.lblProtectHint);
            this.grpProtect.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpProtect.Location = new System.Drawing.Point(0, 550);
            this.grpProtect.Margin = new System.Windows.Forms.Padding(0, 0, 0, 12);
            this.grpProtect.Name = "grpProtect";
            this.grpProtect.Size = new System.Drawing.Size(763, 192);
            this.grpProtect.TabIndex = 9;
            this.grpProtect.Title = "Geschützte Ordner";
            //
            // lblProtected
            //
            this.lblProtected.AutoSize = true;
            this.lblProtected.Location = new System.Drawing.Point(17, 46);
            this.lblProtected.Name = "lblProtected";
            this.lblProtected.Size = new System.Drawing.Size(86, 15);
            this.lblProtected.TabIndex = 0;
            this.lblProtected.Text = "Nie bereinigen:";
            //
            // txtProtectedDirectories
            //
            this.txtProtectedDirectories.AcceptsReturn = true;
            this.txtProtectedDirectories.Location = new System.Drawing.Point(20, 66);
            this.txtProtectedDirectories.Multiline = true;
            this.txtProtectedDirectories.Name = "txtProtectedDirectories";
            this.txtProtectedDirectories.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txtProtectedDirectories.Size = new System.Drawing.Size(336, 98);
            this.txtProtectedDirectories.TabIndex = 1;
            this.txtProtectedDirectories.WordWrap = false;
            //
            // lblAllowed
            //
            this.lblAllowed.AutoSize = true;
            this.lblAllowed.Location = new System.Drawing.Point(404, 46);
            this.lblAllowed.Name = "lblAllowed";
            this.lblAllowed.Size = new System.Drawing.Size(180, 15);
            this.lblAllowed.TabIndex = 2;
            this.lblAllowed.Text = "Ausnahmen, die bereinigt werden dürfen:";
            //
            // txtAllowedSubdirectories
            //
            this.txtAllowedSubdirectories.AcceptsReturn = true;
            this.txtAllowedSubdirectories.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtAllowedSubdirectories.Location = new System.Drawing.Point(407, 66);
            this.txtAllowedSubdirectories.Multiline = true;
            this.txtAllowedSubdirectories.Name = "txtAllowedSubdirectories";
            this.txtAllowedSubdirectories.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txtAllowedSubdirectories.Size = new System.Drawing.Size(336, 98);
            this.txtAllowedSubdirectories.TabIndex = 3;
            this.txtAllowedSubdirectories.WordWrap = false;
            //
            // lblProtectHint
            //
            this.lblProtectHint.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.lblProtectHint.AutoEllipsis = true;
            this.lblProtectHint.Location = new System.Drawing.Point(17, 166);
            this.lblProtectHint.Name = "lblProtectHint";
            this.lblProtectHint.Size = new System.Drawing.Size(726, 18);
            this.lblProtectHint.TabIndex = 4;
            this.lblProtectHint.Tag = "subtle";
            this.lblProtectHint.Text = "Ein Ordner pro Zeile. Geschützte Ordner und alles darunter werden nie bereinigt, außer den Ausnahmen.";
            this.lblProtectHint.UseMnemonic = false;
            //
            // grpReport
            //
            this.grpReport.Controls.Add(this.chkGenerateReport);
            this.grpReport.Controls.Add(this.lblReportPath);
            this.grpReport.Controls.Add(this.txtReportPath);
            this.grpReport.Controls.Add(this.btnBrowseReportPath);
            this.grpReport.Controls.Add(this.lblReportFormat);
            this.grpReport.Controls.Add(this.cmbReportFormat);
            this.grpReport.Controls.Add(this.chkEmailReport);
            this.grpReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpReport.Location = new System.Drawing.Point(0, 494);
            this.grpReport.Margin = new System.Windows.Forms.Padding(0, 0, 6, 12);
            this.grpReport.Name = "grpReport";
            this.grpReport.Size = new System.Drawing.Size(375, 140);
            this.grpReport.TabIndex = 2;
            this.grpReport.Title = "Report";
            //
            // chkGenerateReport
            //
            this.chkGenerateReport.AutoSize = true;
            this.chkGenerateReport.Location = new System.Drawing.Point(20, 46);
            this.chkGenerateReport.Name = "chkGenerateReport";
            this.chkGenerateReport.Size = new System.Drawing.Size(130, 22);
            this.chkGenerateReport.TabIndex = 0;
            this.chkGenerateReport.Text = "Report generieren";
            //
            // lblReportPath
            //
            this.lblReportPath.AutoSize = true;
            this.lblReportPath.Location = new System.Drawing.Point(17, 79);
            this.lblReportPath.Name = "lblReportPath";
            this.lblReportPath.Size = new System.Drawing.Size(64, 15);
            this.lblReportPath.TabIndex = 1;
            this.lblReportPath.Text = "Zielordner:";
            //
            // txtReportPath
            //
            this.txtReportPath.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtReportPath.Location = new System.Drawing.Point(124, 75);
            this.txtReportPath.Name = "txtReportPath";
            this.txtReportPath.Size = new System.Drawing.Size(189, 23);
            this.txtReportPath.TabIndex = 2;
            //
            // btnBrowseReportPath
            //
            this.btnBrowseReportPath.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnBrowseReportPath.Icon = DesktopClasses.Oberflaeche.IconKind.Folder;
            this.btnBrowseReportPath.Location = new System.Drawing.Point(319, 74);
            this.btnBrowseReportPath.Name = "btnBrowseReportPath";
            this.btnBrowseReportPath.Size = new System.Drawing.Size(36, 25);
            this.btnBrowseReportPath.TabIndex = 3;
            this.btnBrowseReportPath.Click += new System.EventHandler(this.btnBrowseReportPath_Click);
            //
            // lblReportFormat
            //
            this.lblReportFormat.AutoSize = true;
            this.lblReportFormat.Location = new System.Drawing.Point(17, 112);
            this.lblReportFormat.Name = "lblReportFormat";
            this.lblReportFormat.Size = new System.Drawing.Size(48, 15);
            this.lblReportFormat.TabIndex = 4;
            this.lblReportFormat.Text = "Format:";
            //
            // cmbReportFormat
            //
            this.cmbReportFormat.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbReportFormat.FormattingEnabled = true;
            this.cmbReportFormat.Items.AddRange(new object[] {
            "HTML",
            "CSV"});
            this.cmbReportFormat.Location = new System.Drawing.Point(124, 107);
            this.cmbReportFormat.Name = "cmbReportFormat";
            this.cmbReportFormat.Size = new System.Drawing.Size(74, 26);
            this.cmbReportFormat.TabIndex = 5;
            //
            // chkEmailReport
            //
            this.chkEmailReport.AutoSize = true;
            this.chkEmailReport.Location = new System.Drawing.Point(210, 109);
            this.chkEmailReport.Name = "chkEmailReport";
            this.chkEmailReport.Size = new System.Drawing.Size(125, 22);
            this.chkEmailReport.TabIndex = 6;
            this.chkEmailReport.Text = "Per E-Mail senden";
            //
            // lblSmtpUser
            //
            this.lblSmtpUser.AutoSize = true;
            this.lblSmtpUser.Location = new System.Drawing.Point(17, 140);
            this.lblSmtpUser.Name = "lblSmtpUser";
            this.lblSmtpUser.Size = new System.Drawing.Size(56, 15);
            this.lblSmtpUser.TabIndex = 8;
            this.lblSmtpUser.Text = "Benutzer:";
            //
            // txtSmtpUser
            //
            this.txtSmtpUser.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtSmtpUser.Location = new System.Drawing.Point(104, 136);
            this.txtSmtpUser.Name = "txtSmtpUser";
            this.txtSmtpUser.Size = new System.Drawing.Size(252, 23);
            this.txtSmtpUser.TabIndex = 9;
            //
            // lblSmtpPassword
            //
            this.lblSmtpPassword.AutoSize = true;
            this.lblSmtpPassword.Location = new System.Drawing.Point(17, 170);
            this.lblSmtpPassword.Name = "lblSmtpPassword";
            this.lblSmtpPassword.Size = new System.Drawing.Size(57, 15);
            this.lblSmtpPassword.TabIndex = 10;
            this.lblSmtpPassword.Text = "Passwort:";
            //
            // txtSmtpPassword
            //
            this.txtSmtpPassword.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtSmtpPassword.Location = new System.Drawing.Point(104, 166);
            this.txtSmtpPassword.Name = "txtSmtpPassword";
            this.txtSmtpPassword.Size = new System.Drawing.Size(252, 23);
            this.txtSmtpPassword.TabIndex = 11;
            this.txtSmtpPassword.UseSystemPasswordChar = true;
            //
            // grpFolders
            //
            this.grpFolders.Controls.Add(this.txtCleanDirectories);
            this.grpFolders.Controls.Add(this.lblFoldersHint);
            this.grpFolders.Controls.Add(this.btnAddFolder);
            this.grpFolders.Controls.Add(this.btnDefaultFolders);
            this.grpFolders.Controls.Add(this.lblMinFileAge);
            this.grpFolders.Controls.Add(this.numMinFileAgeDays);
            this.grpFolders.Controls.Add(this.lblMinFileAgeUnit);
            this.grpFolders.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpFolders.Location = new System.Drawing.Point(0, 242);
            this.grpFolders.Margin = new System.Windows.Forms.Padding(0, 0, 6, 12);
            this.grpFolders.Name = "grpFolders";
            this.grpFolders.Size = new System.Drawing.Size(375, 240);
            this.grpFolders.TabIndex = 6;
            this.grpFolders.Title = "Ordner";
            //
            // txtCleanDirectories
            //
            this.txtCleanDirectories.AcceptsReturn = true;
            this.txtCleanDirectories.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtCleanDirectories.Location = new System.Drawing.Point(20, 44);
            this.txtCleanDirectories.Multiline = true;
            this.txtCleanDirectories.Name = "txtCleanDirectories";
            this.txtCleanDirectories.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txtCleanDirectories.Size = new System.Drawing.Size(336, 98);
            this.txtCleanDirectories.TabIndex = 0;
            this.txtCleanDirectories.WordWrap = false;
            //
            // lblFoldersHint
            //
            this.lblFoldersHint.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.lblFoldersHint.AutoEllipsis = true;
            this.lblFoldersHint.Location = new System.Drawing.Point(17, 144);
            this.lblFoldersHint.Name = "lblFoldersHint";
            this.lblFoldersHint.Size = new System.Drawing.Size(336, 18);
            this.lblFoldersHint.TabIndex = 1;
            this.lblFoldersHint.Tag = "subtle";
            this.lblFoldersHint.Text = "Ein Ordner pro Zeile. Platzhalter wie %TEMP% sind erlaubt.";
            this.lblFoldersHint.UseMnemonic = false;
            //
            // btnAddFolder
            //
            this.btnAddFolder.Icon = DesktopClasses.Oberflaeche.IconKind.Folder;
            this.btnAddFolder.Location = new System.Drawing.Point(20, 168);
            this.btnAddFolder.Name = "btnAddFolder";
            this.btnAddFolder.Size = new System.Drawing.Size(160, 28);
            this.btnAddFolder.TabIndex = 2;
            this.btnAddFolder.Text = "Ordner hinzufügen";
            this.btnAddFolder.Click += new System.EventHandler(this.btnAddFolder_Click);
            //
            // btnDefaultFolders
            //
            this.btnDefaultFolders.Location = new System.Drawing.Point(188, 168);
            this.btnDefaultFolders.Name = "btnDefaultFolders";
            this.btnDefaultFolders.Size = new System.Drawing.Size(110, 28);
            this.btnDefaultFolders.TabIndex = 3;
            this.btnDefaultFolders.Text = "Standard";
            this.btnDefaultFolders.Click += new System.EventHandler(this.btnDefaultFolders_Click);
            //
            // lblMinFileAge
            //
            this.lblMinFileAge.AutoSize = true;
            this.lblMinFileAge.Location = new System.Drawing.Point(17, 210);
            this.lblMinFileAge.Name = "lblMinFileAge";
            this.lblMinFileAge.Size = new System.Drawing.Size(140, 15);
            this.lblMinFileAge.TabIndex = 4;
            this.lblMinFileAge.Text = "Mindestalter der Dateien:";
            //
            // numMinFileAgeDays
            //
            this.numMinFileAgeDays.Location = new System.Drawing.Point(170, 206);
            this.numMinFileAgeDays.Maximum = new decimal(new int[] {
            3650,
            0,
            0,
            0});
            this.numMinFileAgeDays.Name = "numMinFileAgeDays";
            this.numMinFileAgeDays.Size = new System.Drawing.Size(64, 23);
            this.numMinFileAgeDays.TabIndex = 5;
            //
            // lblMinFileAgeUnit
            //
            this.lblMinFileAgeUnit.AutoSize = true;
            this.lblMinFileAgeUnit.Location = new System.Drawing.Point(240, 210);
            this.lblMinFileAgeUnit.Name = "lblMinFileAgeUnit";
            this.lblMinFileAgeUnit.Size = new System.Drawing.Size(32, 15);
            this.lblMinFileAgeUnit.TabIndex = 6;
            this.lblMinFileAgeUnit.Text = "Tage";
            //
            // grpMail
            //
            this.grpMail.Controls.Add(this.lblSmtpHost);
            this.grpMail.Controls.Add(this.txtSmtpHost);
            this.grpMail.Controls.Add(this.lblSmtpPort);
            this.grpMail.Controls.Add(this.numSmtpPort);
            this.grpMail.Controls.Add(this.lblMailFrom);
            this.grpMail.Controls.Add(this.txtMailFrom);
            this.grpMail.Controls.Add(this.lblMailTo);
            this.grpMail.Controls.Add(this.txtMailTo);
            this.grpMail.Controls.Add(this.lblSmtpUser);
            this.grpMail.Controls.Add(this.txtSmtpUser);
            this.grpMail.Controls.Add(this.lblSmtpPassword);
            this.grpMail.Controls.Add(this.txtSmtpPassword);
            this.grpMail.Controls.Add(this.chkSmtpSsl);
            this.grpMail.Controls.Add(this.btnTestMail);
            this.grpMail.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpMail.Location = new System.Drawing.Point(387, 494);
            this.grpMail.Margin = new System.Windows.Forms.Padding(6, 0, 0, 12);
            this.grpMail.Name = "grpMail";
            this.grpMail.Size = new System.Drawing.Size(376, 292);
            this.grpMail.TabIndex = 7;
            this.grpMail.Title = "E-Mail";
            //
            // lblSmtpHost
            //
            this.lblSmtpHost.AutoSize = true;
            this.lblSmtpHost.Location = new System.Drawing.Point(17, 50);
            this.lblSmtpHost.Name = "lblSmtpHost";
            this.lblSmtpHost.Size = new System.Drawing.Size(42, 15);
            this.lblSmtpHost.TabIndex = 0;
            this.lblSmtpHost.Text = "Server:";
            //
            // txtSmtpHost
            //
            this.txtSmtpHost.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtSmtpHost.Location = new System.Drawing.Point(104, 46);
            this.txtSmtpHost.Name = "txtSmtpHost";
            this.txtSmtpHost.Size = new System.Drawing.Size(142, 23);
            this.txtSmtpHost.TabIndex = 1;
            //
            // lblSmtpPort
            //
            this.lblSmtpPort.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.lblSmtpPort.AutoSize = true;
            this.lblSmtpPort.Location = new System.Drawing.Point(254, 50);
            this.lblSmtpPort.Name = "lblSmtpPort";
            this.lblSmtpPort.Size = new System.Drawing.Size(32, 15);
            this.lblSmtpPort.TabIndex = 2;
            this.lblSmtpPort.Text = "Port:";
            //
            // numSmtpPort
            //
            this.numSmtpPort.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.numSmtpPort.Location = new System.Drawing.Point(290, 46);
            this.numSmtpPort.Maximum = new decimal(new int[] {
            65535,
            0,
            0,
            0});
            this.numSmtpPort.Minimum = new decimal(new int[] {
            1,
            0,
            0,
            0});
            this.numSmtpPort.Name = "numSmtpPort";
            this.numSmtpPort.Size = new System.Drawing.Size(66, 23);
            this.numSmtpPort.TabIndex = 3;
            this.numSmtpPort.Value = new decimal(new int[] {
            25,
            0,
            0,
            0});
            //
            // lblMailFrom
            //
            this.lblMailFrom.AutoSize = true;
            this.lblMailFrom.Location = new System.Drawing.Point(17, 80);
            this.lblMailFrom.Name = "lblMailFrom";
            this.lblMailFrom.Size = new System.Drawing.Size(58, 15);
            this.lblMailFrom.TabIndex = 4;
            this.lblMailFrom.Text = "Absender:";
            //
            // txtMailFrom
            //
            this.txtMailFrom.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtMailFrom.Location = new System.Drawing.Point(104, 76);
            this.txtMailFrom.Name = "txtMailFrom";
            this.txtMailFrom.Size = new System.Drawing.Size(252, 23);
            this.txtMailFrom.TabIndex = 5;
            //
            // lblMailTo
            //
            this.lblMailTo.AutoSize = true;
            this.lblMailTo.Location = new System.Drawing.Point(17, 110);
            this.lblMailTo.Name = "lblMailTo";
            this.lblMailTo.Size = new System.Drawing.Size(66, 15);
            this.lblMailTo.TabIndex = 6;
            this.lblMailTo.Text = "Empfänger:";
            //
            // txtMailTo
            //
            this.txtMailTo.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtMailTo.Location = new System.Drawing.Point(104, 106);
            this.txtMailTo.Name = "txtMailTo";
            this.txtMailTo.Size = new System.Drawing.Size(252, 23);
            this.txtMailTo.TabIndex = 7;
            //
            // chkSmtpSsl
            //
            this.chkSmtpSsl.AutoSize = true;
            this.chkSmtpSsl.Location = new System.Drawing.Point(20, 198);
            this.chkSmtpSsl.Name = "chkSmtpSsl";
            this.chkSmtpSsl.Size = new System.Drawing.Size(160, 22);
            this.chkSmtpSsl.TabIndex = 12;
            this.chkSmtpSsl.Text = "Verschlüsselt (SSL/TLS)";
            //
            // btnTestMail
            //
            this.btnTestMail.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnTestMail.Location = new System.Drawing.Point(226, 195);
            this.btnTestMail.Name = "btnTestMail";
            this.btnTestMail.Size = new System.Drawing.Size(130, 28);
            this.btnTestMail.TabIndex = 13;
            this.btnTestMail.Text = "Testmail senden";
            this.btnTestMail.Click += new System.EventHandler(this.btnTestMail_Click);
            //
            // grpHealth
            //
            this.grpHealth.Controls.Add(this.chkHealthCheck);
            this.grpHealth.Controls.Add(this.lblMinFreeDisk);
            this.grpHealth.Controls.Add(this.numMinFreeDiskPercent);
            this.grpHealth.Controls.Add(this.lblMinFreeDiskUnit);
            this.grpHealth.Controls.Add(this.chkNotifyTray);
            this.grpHealth.Controls.Add(this.chkNotifyEmail);
            this.grpHealth.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpHealth.Location = new System.Drawing.Point(387, 798);
            this.grpHealth.Margin = new System.Windows.Forms.Padding(6, 0, 0, 0);
            this.grpHealth.Name = "grpHealth";
            this.grpHealth.Size = new System.Drawing.Size(376, 140);
            this.grpHealth.TabIndex = 8;
            this.grpHealth.Title = "Systemprüfung";
            //
            // chkHealthCheck
            //
            this.chkHealthCheck.AutoSize = true;
            this.chkHealthCheck.Location = new System.Drawing.Point(20, 46);
            this.chkHealthCheck.Name = "chkHealthCheck";
            this.chkHealthCheck.Size = new System.Drawing.Size(220, 22);
            this.chkHealthCheck.TabIndex = 0;
            this.chkHealthCheck.Text = "Bei jedem Lauf Datenträger und Speicher prüfen";
            //
            // lblMinFreeDisk
            //
            this.lblMinFreeDisk.AutoSize = true;
            this.lblMinFreeDisk.Location = new System.Drawing.Point(44, 79);
            this.lblMinFreeDisk.Name = "lblMinFreeDisk";
            this.lblMinFreeDisk.Size = new System.Drawing.Size(78, 15);
            this.lblMinFreeDisk.TabIndex = 1;
            this.lblMinFreeDisk.Text = "Warnen unter";
            //
            // numMinFreeDiskPercent
            //
            this.numMinFreeDiskPercent.Location = new System.Drawing.Point(132, 75);
            this.numMinFreeDiskPercent.Maximum = new decimal(new int[] {
            90,
            0,
            0,
            0});
            this.numMinFreeDiskPercent.Name = "numMinFreeDiskPercent";
            this.numMinFreeDiskPercent.Size = new System.Drawing.Size(56, 23);
            this.numMinFreeDiskPercent.TabIndex = 2;
            this.numMinFreeDiskPercent.Value = new decimal(new int[] {
            5,
            0,
            0,
            0});
            //
            // lblMinFreeDiskUnit
            //
            this.lblMinFreeDiskUnit.AutoSize = true;
            this.lblMinFreeDiskUnit.Location = new System.Drawing.Point(194, 79);
            this.lblMinFreeDiskUnit.Name = "lblMinFreeDiskUnit";
            this.lblMinFreeDiskUnit.Size = new System.Drawing.Size(105, 15);
            this.lblMinFreeDiskUnit.TabIndex = 3;
            this.lblMinFreeDiskUnit.Text = "% freiem Speicher";
            //
            // chkNotifyTray
            //
            this.chkNotifyTray.AutoSize = true;
            this.chkNotifyTray.Location = new System.Drawing.Point(20, 106);
            this.chkNotifyTray.Name = "chkNotifyTray";
            this.chkNotifyTray.Size = new System.Drawing.Size(150, 22);
            this.chkNotifyTray.TabIndex = 4;
            this.chkNotifyTray.Text = "Im Infobereich melden";
            //
            // chkNotifyEmail
            //
            this.chkNotifyEmail.AutoSize = true;
            this.chkNotifyEmail.Location = new System.Drawing.Point(196, 106);
            this.chkNotifyEmail.Name = "chkNotifyEmail";
            this.chkNotifyEmail.Size = new System.Drawing.Size(130, 22);
            this.chkNotifyEmail.TabIndex = 5;
            this.chkNotifyEmail.Text = "Per E-Mail melden";
            //
            // grpExclude
            //
            this.grpExclude.Controls.Add(this.txtExcludePatterns);
            this.grpExclude.Controls.Add(this.lblExcludeHint);
            this.grpExclude.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpExclude.Location = new System.Drawing.Point(387, 242);
            this.grpExclude.Margin = new System.Windows.Forms.Padding(6, 0, 0, 12);
            this.grpExclude.Name = "grpExclude";
            this.grpExclude.Size = new System.Drawing.Size(376, 210);
            this.grpExclude.TabIndex = 3;
            this.grpExclude.Title = "Ausschlussmuster";
            //
            // txtExcludePatterns
            //
            this.txtExcludePatterns.AcceptsReturn = true;
            this.txtExcludePatterns.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)
            | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtExcludePatterns.Location = new System.Drawing.Point(20, 44);
            this.txtExcludePatterns.Multiline = true;
            this.txtExcludePatterns.Name = "txtExcludePatterns";
            this.txtExcludePatterns.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txtExcludePatterns.Size = new System.Drawing.Size(336, 128);
            this.txtExcludePatterns.TabIndex = 0;
            this.txtExcludePatterns.WordWrap = false;
            //
            // lblExcludeHint
            //
            this.lblExcludeHint.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.lblExcludeHint.AutoEllipsis = true;
            this.lblExcludeHint.Location = new System.Drawing.Point(17, 177);
            this.lblExcludeHint.Name = "lblExcludeHint";
            this.lblExcludeHint.Size = new System.Drawing.Size(336, 18);
            this.lblExcludeHint.TabIndex = 1;
            this.lblExcludeHint.Tag = "subtle";
            this.lblExcludeHint.Text = "Ein Muster pro Zeile, z. B. *.log oder **\\Cache\\**";
            this.lblExcludeHint.UseMnemonic = false;
            //
            // grpSchedule
            //
            this.grpSchedule.Controls.Add(this.chkScheduleEnabled);
            this.grpSchedule.Controls.Add(this.lblScheduleTime);
            this.grpSchedule.Controls.Add(this.dtpScheduleTime);
            this.grpSchedule.Controls.Add(this.chkSkipIfEnoughFreeSpace);
            this.grpSchedule.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpSchedule.Location = new System.Drawing.Point(0, 646);
            this.grpSchedule.Margin = new System.Windows.Forms.Padding(0, 0, 6, 12);
            this.grpSchedule.Name = "grpSchedule";
            this.grpSchedule.Size = new System.Drawing.Size(375, 140);
            this.grpSchedule.TabIndex = 4;
            this.grpSchedule.Title = "Automatische Ausführung";
            //
            // chkScheduleEnabled
            //
            this.chkScheduleEnabled.AutoSize = true;
            this.chkScheduleEnabled.Location = new System.Drawing.Point(20, 46);
            this.chkScheduleEnabled.Name = "chkScheduleEnabled";
            this.chkScheduleEnabled.Size = new System.Drawing.Size(300, 22);
            this.chkScheduleEnabled.TabIndex = 0;
            this.chkScheduleEnabled.Text = "Täglich automatisch ausführen (Aufgabenplanung)";
            this.chkScheduleEnabled.CheckedChanged += new System.EventHandler(this.chkScheduleEnabled_CheckedChanged);
            //
            // lblScheduleTime
            //
            this.lblScheduleTime.AutoSize = true;
            this.lblScheduleTime.Location = new System.Drawing.Point(44, 79);
            this.lblScheduleTime.Name = "lblScheduleTime";
            this.lblScheduleTime.Size = new System.Drawing.Size(47, 15);
            this.lblScheduleTime.TabIndex = 1;
            this.lblScheduleTime.Text = "Uhrzeit:";
            //
            // dtpScheduleTime
            //
            this.dtpScheduleTime.Location = new System.Drawing.Point(98, 75);
            this.dtpScheduleTime.Name = "dtpScheduleTime";
            this.dtpScheduleTime.Size = new System.Drawing.Size(120, 23);
            this.dtpScheduleTime.TabIndex = 2;
            //
            // chkSkipIfEnoughFreeSpace
            //
            this.chkSkipIfEnoughFreeSpace.AutoSize = true;
            this.chkSkipIfEnoughFreeSpace.Location = new System.Drawing.Point(20, 106);
            this.chkSkipIfEnoughFreeSpace.Name = "chkSkipIfEnoughFreeSpace";
            this.chkSkipIfEnoughFreeSpace.Size = new System.Drawing.Size(310, 22);
            this.chkSkipIfEnoughFreeSpace.TabIndex = 3;
            this.chkSkipIfEnoughFreeSpace.Text = "Nur bereinigen, wenn Speicher unter Schwellenwert";
            //
            // grpGeneral
            //
            this.grpGeneral.Controls.Add(this.chkVerboseLogging);
            this.grpGeneral.Controls.Add(this.chkSchedulePendingDeletes);
            this.grpGeneral.Controls.Add(this.lblTheme);
            this.grpGeneral.Controls.Add(this.cmbTheme);
            this.grpGeneral.Controls.Add(this.lblLanguage);
            this.grpGeneral.Controls.Add(this.cmbLanguage);
            this.grpGeneral.Controls.Add(this.chkCheckForUpdates);
            this.grpGeneral.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpGeneral.Location = new System.Drawing.Point(0, 798);
            this.grpGeneral.Margin = new System.Windows.Forms.Padding(0, 0, 6, 0);
            this.grpGeneral.Name = "grpGeneral";
            this.grpGeneral.Size = new System.Drawing.Size(375, 164);
            this.grpGeneral.TabIndex = 5;
            this.grpGeneral.Title = "Allgemein";
            //
            // chkVerboseLogging
            //
            this.chkVerboseLogging.AutoSize = true;
            this.chkVerboseLogging.Location = new System.Drawing.Point(20, 46);
            this.chkVerboseLogging.Name = "chkVerboseLogging";
            this.chkVerboseLogging.Size = new System.Drawing.Size(155, 22);
            this.chkVerboseLogging.TabIndex = 0;
            this.chkVerboseLogging.Text = "Ausführliches Protokoll";
            //
            // chkSchedulePendingDeletes
            //
            this.chkSchedulePendingDeletes.AutoSize = true;
            this.chkSchedulePendingDeletes.Location = new System.Drawing.Point(20, 74);
            this.chkSchedulePendingDeletes.Name = "chkSchedulePendingDeletes";
            this.chkSchedulePendingDeletes.Size = new System.Drawing.Size(320, 22);
            this.chkSchedulePendingDeletes.TabIndex = 1;
            this.chkSchedulePendingDeletes.Text = "Gesperrte Dateien beim nächsten Neustart löschen";
            //
            // lblTheme
            //
            this.lblTheme.AutoSize = true;
            this.lblTheme.Location = new System.Drawing.Point(17, 107);
            this.lblTheme.Name = "lblTheme";
            this.lblTheme.Size = new System.Drawing.Size(46, 15);
            this.lblTheme.TabIndex = 2;
            this.lblTheme.Text = "Design:";
            //
            // cmbTheme
            //
            this.cmbTheme.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbTheme.FormattingEnabled = true;
            this.cmbTheme.Items.AddRange(new object[] {
            "System",
            "Hell",
            "Dunkel"});
            this.cmbTheme.Location = new System.Drawing.Point(74, 102);
            this.cmbTheme.Name = "cmbTheme";
            this.cmbTheme.Size = new System.Drawing.Size(112, 26);
            this.cmbTheme.TabIndex = 3;
            //
            // lblLanguage
            //
            this.lblLanguage.AutoSize = true;
            this.lblLanguage.Location = new System.Drawing.Point(198, 107);
            this.lblLanguage.Name = "lblLanguage";
            this.lblLanguage.Size = new System.Drawing.Size(53, 15);
            this.lblLanguage.TabIndex = 4;
            this.lblLanguage.Text = "Sprache:";
            //
            // cmbLanguage
            //
            this.cmbLanguage.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbLanguage.FormattingEnabled = true;
            this.cmbLanguage.Items.AddRange(new object[] {
            "System",
            "Deutsch",
            "English"});
            this.cmbLanguage.Location = new System.Drawing.Point(264, 102);
            this.cmbLanguage.Name = "cmbLanguage";
            this.cmbLanguage.Size = new System.Drawing.Size(92, 26);
            this.cmbLanguage.TabIndex = 5;
            //
            // chkCheckForUpdates
            //
            this.chkCheckForUpdates.AutoSize = true;
            this.chkCheckForUpdates.Location = new System.Drawing.Point(20, 134);
            this.chkCheckForUpdates.Name = "chkCheckForUpdates";
            this.chkCheckForUpdates.Size = new System.Drawing.Size(280, 22);
            this.chkCheckForUpdates.TabIndex = 6;
            this.chkCheckForUpdates.Text = "Beim Start nach einer neuen Version suchen";
            //
            // saveStatus
            //
            this.saveStatus.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.saveStatus.Font = new System.Drawing.Font("Segoe UI", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.saveStatus.Icon = DesktopClasses.Oberflaeche.IconKind.CheckCircle;
            this.saveStatus.Location = new System.Drawing.Point(24, 585);
            this.saveStatus.Name = "saveStatus";
            this.saveStatus.Size = new System.Drawing.Size(500, 24);
            this.saveStatus.TabIndex = 3;
            this.saveStatus.Tone = DesktopClasses.Oberflaeche.Tone.Success;
            this.saveStatus.Visible = false;
            //
            // btnSave
            //
            this.btnSave.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnSave.Enabled = false;
            this.btnSave.Kind = DesktopClasses.Oberflaeche.ButtonKind.Primary;
            this.btnSave.Location = new System.Drawing.Point(533, 581);
            this.btnSave.Name = "btnSave";
            this.btnSave.Size = new System.Drawing.Size(120, 32);
            this.btnSave.TabIndex = 4;
            this.btnSave.Text = "Speichern";
            this.btnSave.Click += new System.EventHandler(this.btnSave_Click);
            //
            // btnRevert
            //
            this.btnRevert.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnRevert.Enabled = false;
            this.btnRevert.Location = new System.Drawing.Point(667, 581);
            this.btnRevert.Name = "btnRevert";
            this.btnRevert.Size = new System.Drawing.Size(120, 32);
            this.btnRevert.TabIndex = 5;
            this.btnRevert.Text = "Verwerfen";
            this.btnRevert.Click += new System.EventHandler(this.btnRevert_Click);
            //
            // SettingsPage
            //
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.lblHeading);
            this.Controls.Add(this.lblSubheading);
            this.Controls.Add(this.settingsScroll);
            this.Controls.Add(this.saveStatus);
            this.Controls.Add(this.btnSave);
            this.Controls.Add(this.btnRevert);
            this.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Name = "SettingsPage";
            this.Size = new System.Drawing.Size(802, 633);
            ((System.ComponentModel.ISupportInitialize)(this.numOldLogAgeDays)).EndInit();
            this.settingsScroll.ResumeLayout(false);
            this.settingsLayout.ResumeLayout(false);
            this.grpProfile.ResumeLayout(false);
            this.grpCleanup.ResumeLayout(false);
            this.grpCleanup.PerformLayout();
            this.grpReport.ResumeLayout(false);
            this.grpReport.PerformLayout();
            this.grpExclude.ResumeLayout(false);
            this.grpExclude.PerformLayout();
            this.grpSchedule.ResumeLayout(false);
            this.grpSchedule.PerformLayout();
            this.grpGeneral.ResumeLayout(false);
            this.grpGeneral.PerformLayout();
            this.grpFolders.ResumeLayout(false);
            this.grpFolders.PerformLayout();
            this.grpMail.ResumeLayout(false);
            this.grpMail.PerformLayout();
            this.grpHealth.ResumeLayout(false);
            this.grpHealth.PerformLayout();
            this.grpProtect.ResumeLayout(false);
            this.grpProtect.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label lblHeading;
        private System.Windows.Forms.Label lblSubheading;
        private DesktopClasses.Oberflaeche.ScrollHostPanel settingsScroll;
        private System.Windows.Forms.TableLayoutPanel settingsLayout;
        private DesktopClasses.Oberflaeche.CardPanel grpProfile;
        private DesktopClasses.Oberflaeche.ThemedComboBox cmbProfile;
        private DesktopClasses.Oberflaeche.ThemedButton btnLoadProfile;
        private DesktopClasses.Oberflaeche.ThemedButton btnSaveProfile;
        private DesktopClasses.Oberflaeche.ThemedButton btnDeleteProfile;
        private DesktopClasses.Oberflaeche.CardPanel grpCleanup;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkDryRun;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkCreateRestorePoint;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkDeleteToRecycleBin;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkConfirmBeforeDelete;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkCleanBrowserCaches;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkDismComponentCleanup;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkCleanMinidumps;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkCleanPrefetch;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkCleanDeliveryOptimization;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkEmptyAllRecycleBins;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkCleanOldLogs;
        private DesktopClasses.Oberflaeche.ThemedNumericUpDown numOldLogAgeDays;
        private System.Windows.Forms.Label lblOldLogAgeDays;
        private DesktopClasses.Oberflaeche.CardPanel grpReport;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkGenerateReport;
        private System.Windows.Forms.Label lblReportPath;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtReportPath;
        private DesktopClasses.Oberflaeche.ThemedButton btnBrowseReportPath;
        private System.Windows.Forms.Label lblReportFormat;
        private DesktopClasses.Oberflaeche.ThemedComboBox cmbReportFormat;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkEmailReport;
        private System.Windows.Forms.Label lblSmtpUser;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtSmtpUser;
        private System.Windows.Forms.Label lblSmtpPassword;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtSmtpPassword;
        private DesktopClasses.Oberflaeche.CardPanel grpExclude;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtExcludePatterns;
        private System.Windows.Forms.Label lblExcludeHint;
        private DesktopClasses.Oberflaeche.CardPanel grpSchedule;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkScheduleEnabled;
        private System.Windows.Forms.Label lblScheduleTime;
        private DesktopClasses.Oberflaeche.ThemedTimePicker dtpScheduleTime;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkSkipIfEnoughFreeSpace;
        private DesktopClasses.Oberflaeche.CardPanel grpGeneral;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkVerboseLogging;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkSchedulePendingDeletes;
        private System.Windows.Forms.Label lblTheme;
        private DesktopClasses.Oberflaeche.ThemedComboBox cmbTheme;
        private System.Windows.Forms.Label lblLanguage;
        private DesktopClasses.Oberflaeche.ThemedComboBox cmbLanguage;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkCheckForUpdates;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkEmptyTrash;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkFlushDnsCache;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkRemoveWindowsOld;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkClearEventLogs;
        private DesktopClasses.Oberflaeche.CardPanel grpProtect;
        private System.Windows.Forms.Label lblProtected;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtProtectedDirectories;
        private System.Windows.Forms.Label lblAllowed;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtAllowedSubdirectories;
        private System.Windows.Forms.Label lblProtectHint;
        private DesktopClasses.Oberflaeche.CardPanel grpFolders;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtCleanDirectories;
        private System.Windows.Forms.Label lblFoldersHint;
        private DesktopClasses.Oberflaeche.ThemedButton btnAddFolder;
        private DesktopClasses.Oberflaeche.ThemedButton btnDefaultFolders;
        private System.Windows.Forms.Label lblMinFileAge;
        private DesktopClasses.Oberflaeche.ThemedNumericUpDown numMinFileAgeDays;
        private System.Windows.Forms.Label lblMinFileAgeUnit;
        private DesktopClasses.Oberflaeche.CardPanel grpMail;
        private System.Windows.Forms.Label lblSmtpHost;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtSmtpHost;
        private System.Windows.Forms.Label lblSmtpPort;
        private DesktopClasses.Oberflaeche.ThemedNumericUpDown numSmtpPort;
        private System.Windows.Forms.Label lblMailFrom;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtMailFrom;
        private System.Windows.Forms.Label lblMailTo;
        private DesktopClasses.Oberflaeche.ThemedTextBox txtMailTo;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkSmtpSsl;
        private DesktopClasses.Oberflaeche.ThemedButton btnTestMail;
        private DesktopClasses.Oberflaeche.CardPanel grpHealth;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkHealthCheck;
        private System.Windows.Forms.Label lblMinFreeDisk;
        private DesktopClasses.Oberflaeche.ThemedNumericUpDown numMinFreeDiskPercent;
        private System.Windows.Forms.Label lblMinFreeDiskUnit;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkNotifyTray;
        private DesktopClasses.Oberflaeche.ThemedCheckBox chkNotifyEmail;
        private DesktopClasses.Oberflaeche.IconLabel saveStatus;
        private DesktopClasses.Oberflaeche.ThemedButton btnSave;
        private DesktopClasses.Oberflaeche.ThemedButton btnRevert;
    }
}
