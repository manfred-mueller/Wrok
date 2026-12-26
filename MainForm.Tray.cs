using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Wrok
{
    public partial class MainForm
    {
        // ------------------------------------------------------------------
        // Tray-Icon
        // ------------------------------------------------------------------

        /// <summary>
        /// Öffnet das Tray-Menü erneut und klappt ein Untermenü auf, z. B. nach „Neue Gruppe"
        /// oder nach dem Slot-Menü, damit man gleich weitermachen kann. Das Menü erscheint
        /// am Tray-Symbol wie bei einem Rechtsklick darauf; die Maus bleibt, wo sie ist.
        /// Lässt sich die Lage des Symbols nicht ermitteln (z. B. im Überlaufbereich), öffnet
        /// es wie bisher an der Mausposition.
        /// </summary>
        private void ReopenTrayMenu(ToolStripMenuItem? submenu)
        {
            if (trayIcon == null || trayMenu == null) return;
            BeginInvoke((MethodInvoker)(() =>
            {
                try
                {
                    bool atIcon;
                    try { atIcon = TryShowTrayMenuAtIcon(); }
                    catch (Exception ex) { Log(ex, "Tray-Menü am Symbol öffnen fehlgeschlagen"); atIcon = false; }

                    if (!atIcon)
                    {
                        // ShowContextMenu ist dieselbe interne Methode, die ein Rechtsklick aufs
                        // Symbol auslöst (setzt u. a. den Vordergrund, damit das Menü beim
                        // Wegklicken wieder zugeht) – sie öffnet an der Mausposition.
                        var show = typeof(NotifyIcon).GetMethod("ShowContextMenu",
                            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                        if (show != null) show.Invoke(trayIcon, null);
                        else trayMenu.Show(Cursor.Position);
                    }

                    submenu?.ShowDropDown();
                }
                catch (Exception ex) { Log(ex, "Tray-Menü erneut öffnen fehlgeschlagen"); }
            }));
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NOTIFYICONIDENTIFIER
        {
            public uint   cbSize;
            public IntPtr hWnd;
            public uint   uID;
            public Guid   guidItem;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TRAYRECT { public int Left, Top, Right, Bottom; }

        [DllImport("shell32.dll")]
        private static extern int Shell_NotifyIconGetRect(ref NOTIFYICONIDENTIFIER identifier, out TRAYRECT iconLocation);

        [DllImport("user32.dll", EntryPoint = "SetForegroundWindow")]
        private static extern bool SetForegroundWindowForTray(IntPtr hWnd);

        /// <summary>
        /// Zeigt das Tray-Menü am Symbol. Fenster und ID des NotifyIcon hält WinForms privat
        /// (_window/_id, in älteren Versionen window/id), deshalb per Reflection. Liefert false,
        /// wenn etwas davon fehlt oder das Rechteck unbrauchbar ist – dann gilt der Rückfall.
        /// </summary>
        private bool TryShowTrayMenuAtIcon()
        {
            if (trayIcon == null || trayMenu == null) return false;

            const System.Reflection.BindingFlags flags =
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
            var t = typeof(NotifyIcon);
            var window = (t.GetField("_window", flags) ?? t.GetField("window", flags))?.GetValue(trayIcon) as NativeWindow;
            var idObj  = (t.GetField("_id", flags) ?? t.GetField("id", flags))?.GetValue(trayIcon);
            if (window == null || window.Handle == IntPtr.Zero || idObj == null) return false;

            var ident = new NOTIFYICONIDENTIFIER
            {
                cbSize = (uint)Marshal.SizeOf<NOTIFYICONIDENTIFIER>(),
                hWnd   = window.Handle,
                uID    = Convert.ToUInt32(idObj)
            };
            if (Shell_NotifyIconGetRect(ref ident, out var r) != 0) return false;

            var rect = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
            if (rect.Width <= 0 || rect.Height <= 0) return false;

            // Liegt das Rechteck auf keinem Bildschirm (z. B. falsch skaliert), lieber zurückfallen.
            var center = new Point(rect.Left + rect.Width / 2, rect.Top + rect.Height / 2);
            if (!Screen.AllScreens.Any(s => s.Bounds.Contains(center))) return false;

            // Wie beim Rechtsklick: erst in den Vordergrund, sonst schließt das Menü beim
            // Wegklicken nicht. Dann je nach Lage der Taskleiste vom Symbol weg aufklappen.
            SetForegroundWindowForTray(window.Handle);
            var wa = Screen.FromPoint(center).WorkingArea;
            if (rect.Top >= wa.Bottom)            // Taskleiste unten
                trayMenu.Show(new Point(center.X, rect.Top), ToolStripDropDownDirection.AboveLeft);
            else if (rect.Bottom <= wa.Top)       // oben
                trayMenu.Show(new Point(center.X, rect.Bottom), ToolStripDropDownDirection.BelowLeft);
            else if (rect.Left >= wa.Right)       // rechts
                trayMenu.Show(new Point(rect.Left, center.Y), ToolStripDropDownDirection.AboveLeft);
            else if (rect.Right <= wa.Left)       // links
                trayMenu.Show(new Point(rect.Right, center.Y), ToolStripDropDownDirection.AboveRight);
            else                                  // Symbol im Überlauf-Fenster o. Ä.
                trayMenu.Show(new Point(center.X, rect.Top), ToolStripDropDownDirection.AboveLeft);
            return true;
        }

        private void InitializeTrayIcon()
        {
            trayMenu = new ContextMenuStrip { ShowItemToolTips = true };

            trayMenu.Items.Add(Properties.Resources.ShowWindow, null, (s, e) => Reactivate());
            trayMenu.Items.Add(Properties.Resources.Reload, null, async (s, e) =>
            {
                try
                {
                    if (ActiveManager?.Core != null) ActiveManager.Core.Reload();
                    else await LoadUrlAsync(baseUrl, bringToFront: false);
                }
                catch { }
            });
            trayMenu.Items.Add(new ToolStripSeparator());

            // ---------- Makros (oberste Ebene: meistgenutzte Funktion) ----------
            InitializeMacrosMenu();
            if (macrosMenu != null) trayMenu.Items.Add(macrosMenu);

            InitializeVideosMenu();
            if (videosMenu != null) trayMenu.Items.Add(videosMenu);

            trayMenu.Items.Add(new ToolStripSeparator());

            // ---------- Einstellungen ----------
            var settingsMenu = new ToolStripMenuItem(Properties.Resources.Settings);

            //   Einstellungen → App
            var appMenu = new ToolStripMenuItem(Properties.Resources.MenuApp);

            var inactivityMenu = new ToolStripMenuItem(Properties.Resources.Inaktivity);
            _inactivityMenu = inactivityMenu;   // Referenz merken: liegt jetzt verschachtelt
            int current = Properties.Settings.Default.InactivityTimeoutSeconds;
            foreach (var sec in inactivityOptions)
            {
                var item = new ToolStripMenuItem(sec == 0
                    ? string.Format(Properties.Resources._0Deactivated, sec)
                    : string.Format(Properties.Resources._0Seconds, sec))
                {
                    Tag           = sec,
                    CheckOnClick  = false,
                    Checked       = current == sec
                };
                item.Click += InactivityMenuItem_Click;
                inactivityMenu.DropDownItems.Add(item);
            }
            appMenu.DropDownItems.Add(inactivityMenu);


            // F1-F10 direkt als Makro-Hotkeys, Strg+F5 = Reload, Strg+Umschalt+F1-F10
            // wechselt das Profil - siehe MainForm.HandleFKeyOverride. Default aus.
            // Schaltet zusaetzlich live AreBrowserAcceleratorKeysEnabled um (siehe
            // WebViewManager.ConfigureCore) und synchronisiert den JS-Helper
            // (WrokHelper.js: __wrokSetFKeyEnabled), damit die Umstellung sofort
            // greift - kein Neustart/Reload noetig.
            var fKeyOverrideItem = new ToolStripMenuItem(Properties.Resources.FKeyOverrideMenuItem)
            {
                CheckOnClick = false,
                Checked      = Properties.Settings.Default.FKeyMacroOverrideEnabled
            };
            fKeyOverrideItem.ToolTipText = Properties.Resources.FKeyOverrideHint;
            fKeyOverrideItem.Click += (s, e) =>
            {
                bool desired = !fKeyOverrideItem.Checked;
                Properties.Settings.Default.FKeyMacroOverrideEnabled = desired;
                Properties.Settings.Default.Save();
                UpdateBrowserAccelerators();
                foreach (var m in AllManagers())
                    if (m.Core != null)
                        _ = m.ExecuteScriptAsync(
                            $"if (window.__wrokSetFKeyEnabled) window.__wrokSetFKeyEnabled({(desired ? "true" : "false")});");
                fKeyOverrideItem.Checked = desired;
            };
            appMenu.DropDownItems.Add(fKeyOverrideItem);

            var autostartItem = new ToolStripMenuItem(Properties.Resources.StartWithWindows)
            {
                CheckOnClick = false,
                Checked      = AutostartManager.IsEnabled()
            };
            autostartItem.Click += (s, e) =>
            {
                bool desired = !autostartItem.Checked;
                if (AutostartManager.SetEnabled(desired))
                    autostartItem.Checked = AutostartManager.IsEnabled();
            };
            appMenu.DropDownItems.Add(autostartItem);

            // Chromiums eigener Passwort-Manager fuers Grok-Login (siehe
            // WebViewManager.ConfigureCore) - wirkt sofort, kein Neustart noetig.
            var passwordAutosaveItem = new ToolStripMenuItem(Properties.Resources.PasswordAutosaveMenuItem)
            {
                CheckOnClick = false,
                Checked      = Properties.Settings.Default.PasswordAutosaveEnabled
            };
            passwordAutosaveItem.Click += (s, e) =>
            {
                bool desired = !passwordAutosaveItem.Checked;
                Properties.Settings.Default.PasswordAutosaveEnabled = desired;
                Properties.Settings.Default.Save();
                foreach (var m in AllManagers())
                    if (m.Core != null) m.Core.Settings.IsPasswordAutosaveEnabled = desired;
                passwordAutosaveItem.Checked = desired;
            };
            appMenu.DropDownItems.Add(passwordAutosaveItem);

            // Mikrofon für grok.com sperren (siehe WebViewManager.ConfigureCore) – wirkt
            // sofort für jede neue Anfrage, in beiden Tabs.
            var micBlockItem = new ToolStripMenuItem(Properties.Resources.MicrophoneBlockMenuItem)
            {
                CheckOnClick = false,
                Checked      = Properties.Settings.Default.MicrophoneBlocked,
                ToolTipText  = Properties.Resources.MicrophoneBlockHint
            };
            micBlockItem.Click += (s, e) =>
            {
                bool desired = !micBlockItem.Checked;
                Properties.Settings.Default.MicrophoneBlocked = desired;
                Properties.Settings.Default.Save();
                // Das Profil ist für beide Tabs dasselbe – einmal setzen genügt.
                var core = AllManagers().Select(m => m.Core).FirstOrDefault(c => c != null);
                if (core != null) _ = WebViewManager.ApplyMicrophoneBlockAsync(core, desired);
                micBlockItem.Checked = desired;
            };
            appMenu.DropDownItems.Add(micBlockItem);

            var proxyItem = new ToolStripMenuItem(Properties.Resources.ProxyMenuItem);
            proxyItem.Click += (s, e) => ShowProxyDialog();
            appMenu.DropDownItems.Add(proxyItem);

            // Update-Prüfung: kontaktiert beim Start GitHub, deshalb abschaltbar.
            var updateCheckItem = new ToolStripMenuItem(Properties.Resources.CheckForUpdatesMenuItem)
            {
                CheckOnClick = false,
                Checked      = Properties.Settings.Default.CheckForUpdates
            };
            updateCheckItem.ToolTipText = Properties.Resources.CheckForUpdatesHint;
            updateCheckItem.Click += (s, e) =>
            {
                bool desired = !updateCheckItem.Checked;
                Properties.Settings.Default.CheckForUpdates = desired;
                Properties.Settings.Default.Save();
                updateCheckItem.Checked = desired;
            };
            appMenu.DropDownItems.Add(updateCheckItem);

            settingsMenu.DropDownItems.Add(appMenu);

            //   Einstellungen → Medienschutz (Sperre, EFS)
            settingsMenu.DropDownItems.Add(BuildMediaProtectionMenu());

            //   Einstellungen → Grok (öffnet Groks eigene Einstellungsseite)
            foreach (var page in menuPages)
            {
                var item = new ToolStripMenuItem(page.name);
                item.Click += async (s, e) => await LoadUrlAsync(baseUrl + page.url);
                settingsMenu.DropDownItems.Add(item);
            }

            trayMenu.Items.Add(settingsMenu);

            // ---------- Werkzeuge ----------
            var toolsMenu = new ToolStripMenuItem(Properties.Resources.MenuTools);

            _rateLimitMenu = new ToolStripMenuItem(Properties.Resources.RateLimits);
            _rateLimitMenu.DropDownItems.Add(new ToolStripMenuItem(Properties.Resources.RateLimitLoading) { Enabled = false });
            var refreshItem = new ToolStripMenuItem(Properties.Resources.RateLimitRefresh);
            refreshItem.Click += async (s, e) =>
            {
                if (_rateLimitManager != null)
                    await _rateLimitManager.RefreshAsync();
            };
            _rateLimitMenu.DropDownItems.Add(new ToolStripSeparator());
            _rateLimitMenu.DropDownItems.Add(refreshItem);
            toolsMenu.DropDownItems.Add(_rateLimitMenu);

            toolsMenu.DropDownItems.Add(new ToolStripSeparator());
            // Gelöschte Chats: Grok-Seite im Hauptfenster laden, Fenster bei Bedarf nach vorn holen.
            toolsMenu.DropDownItems.Add(Properties.Resources.RestoreDeletedChats, null, (s, e) =>
            {
                Reactivate();
                _ = _webViewManager?.NavigateAsync("https://grok.com/deleted-conversations");
            });

            // Groks eigene Dateiverwaltung (grok.com/files) - Uploads und von
            // Grok/Imagine erzeugte Dateien ansehen, herunterladen, löschen.
            // Eigenes Fenster statt Navigation im Hauptfenster, siehe FilesViewerForm.
            toolsMenu.DropDownItems.Add(Properties.Resources.ManageFilesMenuItem, null,
                (s, e) => ShowFilesViewer());

            toolsMenu.DropDownItems.Add(new ToolStripSeparator());
            toolsMenu.DropDownItems.Add(Properties.Resources.OpenMediaFolderMenuItem, null, (s, e) => OpenMediaFolder());
            toolsMenu.DropDownItems.Add(Properties.Resources.ExportMediaMenuItem, null, (s, e) => ExportMedia());
            toolsMenu.DropDownItems.Add(Properties.Resources.MediaCleanupMenuItem, null, (s, e) => CleanUpMedia());

            toolsMenu.DropDownItems.Add(new ToolStripSeparator());
            toolsMenu.DropDownItems.Add(Properties.Resources.ClearCache, null,
                async (s, e) => await ClearCacheAsync());

            trayMenu.Items.Add(toolsMenu);

            // ---------- Über / Beenden ----------
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add(Properties.Resources.AboutWrok, null, (s, e) =>
            {
                using var dlg = new AboutForm();
                // Nicht direkt ShowDialog(this): ist Wrok gerade in die Tray
                // minimiert, verschiebt Windows das Hauptfenster intern weit aus
                // dem Bildschirm - CenterParent würde den Dialog dann relativ zu
                // dieser verschobenen Position zeigen statt zentriert.
                Dialogs.ShowCentered(dlg, this);

                // Hat die manuelle Prüfung im Dialog ein Update gefunden (und wurde
                // es dort nicht installiert), den Menüeintrag nachziehen – ohne
                // Ballon, der Nutzer hat den Hinweis gerade eben gesehen.
                var pending = UpdateChecker.GetPendingUpdate();
                if (pending != null) ShowUpdateNotice(pending, showBalloon: false);
            });
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add(Properties.Resources.Exit, null, (s, e) => Application.Exit());

            var initialIcon = ThemeManager.CurrentIcon();
            try
            {
                trayIcon = new NotifyIcon
                {
                    Text             = Properties.Resources.WrokClickToOpen,
                    ContextMenuStrip = trayMenu,
                    Visible          = true,
                    Icon             = (System.Drawing.Icon)initialIcon.Clone()
                };
            }
            catch
            {
                trayIcon = new NotifyIcon
                {
                    Text             = Properties.Resources.WrokClickToOpen,
                    ContextMenuStrip = trayMenu,
                    Visible          = true,
                    Icon             = initialIcon
                };
            }

            try { this.Icon = (System.Drawing.Icon)initialIcon.Clone(); }
            catch { this.Icon = initialIcon; }

            if (trayIcon != null)
            {
                trayIcon.MouseClick += (s, e) => { if (e.Button == MouseButtons.Left) Reactivate(); };
                // Klick auf den Update-Ballon stößt Download+Installation an
                // (bzw. öffnet als Fallback die Release-Seite, siehe InstallOrOpenPendingUpdate).
                trayIcon.BalloonTipClicked += (s, e) => InstallOrOpenPendingUpdate();
            }
        }

        private void EnsureTrayIconVisible()
        {
            try
            {
                if (trayIcon == null) { InitializeTrayIcon(); _theme?.ApplyIcon(); }
                if (trayIcon != null && !trayIcon.Visible) trayIcon.Visible = true;
            }
            catch { }
        }

        private void DisposeTrayIcon()
        {
            if (trayIcon == null) return;
            try { trayIcon.Visible = false; } catch { }
            try
            {
                var ico = trayIcon.Icon;
                trayIcon.Dispose();
                trayIcon = null;
                try { ico?.Dispose(); } catch { }
            }
            catch { trayIcon = null; }
        }

        // ------------------------------------------------------------------
        // Update-Prüfung
        // ------------------------------------------------------------------

        /// <summary>
        /// Stößt die Update-Prüfung an (best-effort, ohne den Start zu blockieren).
        /// Bei einer neueren Version erscheint ein Tray-Ballon und ein Menüeintrag.
        /// </summary>
        /// <summary>
        /// Wrok läuft oft tagelang durch; ohne diesen Timer würde ein neues Release
        /// erst beim nächsten Start bemerkt. Der Timer fragt NICHT stündlich bei
        /// GitHub an – CheckAsync hält die 20-Stunden-Drossel ein und liefert
        /// dazwischen nur das gemerkte Update (ohne Netzzugriff).
        /// </summary>
        private void StartUpdateTimer()
        {
            try
            {
                _updateTimer = new System.Windows.Forms.Timer { Interval = (int)TimeSpan.FromHours(1).TotalMilliseconds };
                _updateTimer.Tick += (s, e) => StartUpdateCheck();
                _updateTimer.Start();
            }
            catch (Exception ex) { Log(ex, "Update-Timer konnte nicht gestartet werden"); }
        }

        private void StartUpdateCheck()
        {
            _ = Task.Run(async () =>
            {
                try
                {
                    var info = await UpdateChecker.CheckAsync();
                    if (info == null || this.IsDisposed) return;

                    this.BeginInvoke((MethodInvoker)(() => ShowUpdateNotice(info)));
                }
                catch (Exception ex) { Log(ex, "Update-Prüfung fehlgeschlagen"); }
            });
        }

        private void ShowUpdateNotice(UpdateInfo info, bool showBalloon = true)
        {
            try
            {
                // Dasselbe Update wird schon angezeigt (z. B. stündlicher Timer
                // innerhalb der Drosselzeit) → nichts tun, vor allem kein neuer Ballon.
                if (_pendingUpdate != null &&
                    string.Equals(_pendingUpdate.TagName, info.TagName, StringComparison.OrdinalIgnoreCase))
                {
                    _pendingUpdate = info;   // URLs könnten sich geändert haben
                    return;
                }

                _pendingUpdate = info;

                // Eintrag existiert schon (ältere Version angekündigt) → nur umbenennen.
                if (_updateMenuItem != null)
                    _updateMenuItem.Text = string.Format(Properties.Resources.UpdateAvailableMenuItem, info.TagName);

                // Menüeintrag ganz oben – bleibt sichtbar, auch wenn der Ballon weg ist.
                if (_updateMenuItem == null && trayMenu != null)
                {
                    var item = new ToolStripMenuItem(
                        string.Format(Properties.Resources.UpdateAvailableMenuItem, info.TagName))
                    {
                        Font = new Font(trayMenu.Font, FontStyle.Bold)
                    };
                    item.Click += (s, e) => InstallOrOpenPendingUpdate();

                    trayMenu.Items.Insert(0, new ToolStripSeparator());
                    trayMenu.Items.Insert(0, item);
                    _updateMenuItem = item;
                }

                if (!showBalloon) return;

                trayIcon?.ShowBalloonTip(
                    8000,
                    Properties.Resources.UpdateAvailableTitle,
                    string.Format(Properties.Resources.UpdateAvailableBalloon, info.TagName),
                    ToolTipIcon.Info);
            }
            catch (Exception ex) { Log(ex, "Update-Hinweis anzeigen fehlgeschlagen"); }
        }

        /// <summary>
        /// Reaktion auf Klick (Ballon oder Menüeintrag): Nach Rückfrage Installer
        /// herunterladen, signaturprüfen und starten, dann die App über
        /// Program.RestartApplicationForUpdate neu starten. Ohne passendes
        /// Installer-Asset im Release (z. B. ein reines Vorab-/Quelltext-Release)
        /// fällt das Verhalten auf das bisherige "Release-Seite im Browser öffnen"
        /// zurück.
        /// </summary>
        private async void InstallOrOpenPendingUpdate()
        {
            var info = _pendingUpdate;
            if (info == null) return;

            if (string.IsNullOrWhiteSpace(info.InstallerUrl))
            {
                OpenReleasePage(info.ReleaseUrl);
                return;
            }

            var answer = MessageBox.Show(
                this,
                string.Format(Properties.Resources.UpdateInstallConfirm, info.TagName),
                Properties.Resources.UpdateAvailableTitle,
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer != DialogResult.Yes) return;

            try
            {
                trayIcon?.ShowBalloonTip(
                    4000,
                    Properties.Resources.UpdateAvailableTitle,
                    Properties.Resources.UpdateDownloading,
                    ToolTipIcon.Info);

                var installerPath = await UpdateInstaller.DownloadAsync(info);
                Program.RestartApplicationForUpdate(installerPath);
            }
            catch (Exception ex)
            {
                Log(ex, "Update-Installation fehlgeschlagen");
                MessageBox.Show(
                    this,
                    Properties.Resources.UpdateInstallFailed,
                    Properties.Resources.UpdateAvailableTitle,
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OpenReleasePage(string url)
        {
            if (string.IsNullOrWhiteSpace(url)) return;

            try
            {
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
            }
            catch (Exception ex) { Log(ex, "Release-Seite öffnen fehlgeschlagen"); }
        }

        private void UpdateTrayMenuInactivityState()
        {
            // Direkte Referenz statt Suche: das Untermenü hängt seit der Menü-
            // Umstrukturierung unter „Einstellungen → App" und wäre auf der
            // obersten Ebene nicht mehr auffindbar.
            if (_inactivityMenu == null) return;

            int current = Properties.Settings.Default.InactivityTimeoutSeconds;
            foreach (var item in _inactivityMenu.DropDownItems.OfType<ToolStripMenuItem>())
                if (item.Tag is int sec)
                    item.Checked = sec == current;
        }

        // ------------------------------------------------------------------
        // Inaktivitäts-Timer
        // ------------------------------------------------------------------

        private void InactivityMenuItem_Click(object? sender, EventArgs e)
        {
            if (sender is not ToolStripMenuItem clicked) return;
            int seconds = Convert.ToInt32(clicked.Tag ?? 0);

            _inactivity?.SetTimeout(seconds);

            if (clicked.OwnerItem is ToolStripMenuItem parent)
                foreach (var item in parent.DropDownItems.OfType<ToolStripMenuItem>())
                    item.Checked = item == clicked;
        }

        // ------------------------------------------------------------------
        // Thema / Dark Mode
        // ------------------------------------------------------------------

        // ------------------------------------------------------------------
        // Rate Limits
        // ------------------------------------------------------------------

        private async Task InitializeRateLimitManagerAsync()
        {
            // Kurz warten bis WebView initialisiert ist
            await Task.Delay(3000);
            if (_webViewManager == null) return;

            _rateLimitManager = new RateLimitManager(_webViewManager, UpdateRateLimitMenu);
            _rateLimitManager.StartAutoRefresh();
            await _rateLimitManager.RefreshAsync();
        }

        private void UpdateRateLimitMenu()
        {
            if (_rateLimitMenu == null) return;
            if (this.IsDisposed || !this.IsHandleCreated) return;

            try
            {
                this.BeginInvoke((System.Windows.Forms.MethodInvoker)(() =>
                {
                    try
                    {
                        var result = _rateLimitManager?.LastResult;

                        // Alle Items außer Separator und Refresh-Button entfernen
                        var toRemove = _rateLimitMenu.DropDownItems
                            .OfType<ToolStripItem>()
                            .Where(i => i is not ToolStripSeparator &&
                                        i.Text != Properties.Resources.RateLimitRefresh)
                            .ToList();
                        foreach (var item in toRemove)
                            _rateLimitMenu.DropDownItems.Remove(item);

                        if (result == null)
                        {
                            _rateLimitMenu.DropDownItems.Insert(0,
                                new ToolStripMenuItem(Properties.Resources.RateLimitLoading) { Enabled = false });
                            return;
                        }

                        if (result.FetchError != null)
                        {
                            _rateLimitMenu.DropDownItems.Insert(0,
                                new ToolStripMenuItem(
                                    string.Format(Properties.Resources.RateLimitError0, result.FetchError))
                                { Enabled = false });
                            return;
                        }

                        int insertAt = 0;

                        // Grok 3
                        insertAt = InsertRateLimitItems(_rateLimitMenu, insertAt,
                            "Grok 3", result.Grok3);

                        // Grok 4 Heavy
                        insertAt = InsertRateLimitItems(_rateLimitMenu, insertAt,
                            "Grok 4 Heavy", result.Grok4Heavy);

                        // Zeitstempel
                        var tsItem = new ToolStripMenuItem(
                            string.Format(Properties.Resources.RateLimitUpdatedAt0,
                                result.FetchedAt.ToString("HH:mm:ss")))
                        { Enabled = false, Font = new Font("Segoe UI", 7.5f) };
                        _rateLimitMenu.DropDownItems.Insert(insertAt, tsItem);
                    }
                    catch (Exception ex)
                    {
                        Trace.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [MainForm] UpdateRateLimitMenu failed: {ex}");
                    }
                }));
            }
            catch { }
        }

        /// <summary>
        /// Farbe fuer knappe Kontingente, sonst null (dann bleibt die Standardfarbe).
        /// Die Toene sind so gewaehlt, dass sie auf hellem wie dunklem Menuehintergrund
        /// lesbar bleiben – reines Rot waere auf Dunkel schlecht erkennbar.
        /// </summary>
        private static Color? SeverityColor(RateLimitEntry entry) => entry.Severity switch
        {
            RateLimitSeverity.Critical => Color.FromArgb(220, 60, 60),    // rot
            RateLimitSeverity.Warning  => Color.FromArgb(200, 130, 0),    // orange
            _                          => null
        };

        private static int InsertRateLimitItems(ToolStripMenuItem menu, int insertAt, string label, RateLimitEntry? entry)
        {
            if (entry == null) return insertAt;

            string text;
            if (entry.IsError)
            {
                text = entry.Error == "UNAUTHORIZED"
                    ? string.Format(Properties.Resources.RateLimitModel0NotLoggedIn, label)
                    : string.Format(Properties.Resources.RateLimitModel0Error1, label, entry.Error);
            }
            else if (entry.IsUnknown)
            {
                text = string.Format(Properties.Resources.RateLimitModel0Unknown, label);
            }
            else
            {
                text = string.Format(Properties.Resources.RateLimitModel0Remaining1Of2,
                    label, entry.RemainingQueries, entry.TotalQueries);
            }

            var item = new ToolStripMenuItem(text) { Enabled = false };

            // Farbe erst ab "knapp": Solange reichlich Kontingent da ist, bleibt der
            // Eintrag unauffaellig grau wie die uebrigen deaktivierten Menuepunkte.
            // Deaktivierte Items zeichnet WinForms sonst grundsaetzlich ausgegraut,
            // deshalb muss die Farbe ueber ForeColor gesetzt werden.
            var accent = SeverityColor(entry);
            if (accent.HasValue)
            {
                item.ForeColor = accent.Value;
                item.Font      = new Font(item.Font ?? SystemFonts.MenuFont!, FontStyle.Bold);
            }

            if (!entry.IsError && !entry.IsUnknown && !string.IsNullOrEmpty(entry.ResetInfo))
            {
                var resetItem = new ToolStripMenuItem($"  {entry.ResetInfo}") { Enabled = false,
                    Font = new Font("Segoe UI", 7.5f) };
                menu.DropDownItems.Insert(insertAt++, item);
                menu.DropDownItems.Insert(insertAt++, resetItem);
            }
            else
            {
                menu.DropDownItems.Insert(insertAt++, item);
            }

            return insertAt;
        }

    }
}
