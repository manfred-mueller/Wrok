using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Wrok
{
    public partial class MainForm : Form
    {
        // ------------------------------------------------------------------
        // Konstanten
        // ------------------------------------------------------------------

        private const int HOTKEY_ID       = 0x9000;
        private const int HOTKEY_ID_IMAGE = 0x9001;   // Strg+Ö
        private const int HOTKEY_ID_KILL  = 0x9002;   // Strg+Umschalt+Leertaste (Panikschalter)
        private const int WM_HOTKEY    = 0x0312;
        private const uint MOD_CONTROL = 0x0002;
        private const uint MOD_SHIFT   = 0x0004;

        // F1–F10 (ohne Modifier) feuern per lokaler Tastenbehandlung (siehe
        // MainForm.Macros.HandleFKeyOverride) die Makros des aktiven Profils,
        // Strg+Umschalt+F1..F{ProfileCount} wechselt das aktive Profil. Kein
        // globaler Hotkey mehr nötig - alles greift nur, wenn Wrok den
        // Tastaturfokus hat (siehe ProcessCmdKey unten und
        // WebViewManager.OnCoreWebView2InitializationCompleted für den Fall,
        // dass das WebView2-Control selbst fokussiert ist).

        private const int WM_THEMECHANGED    = 0x031A;
        private const int WM_SETTINGCHANGE   = 0x001A;
        private const int WM_QUERYENDSESSION = 0x0011;
        private const int WM_ENDSESSION      = 0x0016;

        // Private Fensternachricht statt der echten WM_SHOWWINDOW-Systemnachricht,
        // siehe Program.cs (ShowRequestMessageName) - derselbe String liefert
        // prozessuebergreifend denselben Wert.
        private static readonly int WM_WROK_SHOW = (int)RegisterWindowMessage(Program.ShowRequestMessageName);

        private readonly string baseUrl = "https://grok.com/";
        private readonly (string name, string url)[] menuPages = new[]
        {
            (Properties.Resources.MenuGrok, "?_s=home"),
        };

        private readonly int[] inactivityOptions = new[] { 0, 30, 60, 90 };

        // ------------------------------------------------------------------
        // Felder
        // ------------------------------------------------------------------

        private WebView2?          _webView;
        private WebViewManager?    _webViewManager;
        private Task?              _webViewInitTask;
        private MacroManager       _macroManager = new();

        private NotifyIcon?        trayIcon;
        private ContextMenuStrip?  trayMenu;
        private ToolStripMenuItem? macrosMenu;
        private ToolStripMenuItem? _inactivityMenu;

        // Nebeneinander-Anordnung (Medium links, Wrok rechts)
        private bool  _suppressWindowSave;
        private Form? _mediaViewer;   // es gibt immer höchstens einen (Bild ODER Video)
        private bool  _mediaViewerWasPinned;   // TopMost-Zustand über ein Verstecken hinweg

        private InactivityWatcher? _inactivity;
        private ThemeManager?      _theme;

        // Windows meldet Abmelden/Herunterfahren und der Installer-Restart-Manager
        // ein bevorstehendes Sitzungsende ueber WM_QUERYENDSESSION - immer VOR dem
        // eigentlichen Schliessen. In diesem Fall soll Wrok wirklich beenden statt
        // in den Tray zu minimieren (sonst blockiert es ein stilles Upgrade).
        private bool _sessionEnding;

        // Update-Info, sobald die Prüfung fündig wird - für den Tray-Menüpunkt/
        // Ballon (Klick löst Download+Installation aus, siehe MainForm.Tray.cs).
        private UpdateInfo? _pendingUpdate;
        private ToolStripItem? _updateMenuItem;
        private System.Windows.Forms.Timer? _updateTimer;   // stündlich: ist die nächste Prüfung fällig?

        private RateLimitManager?      _rateLimitManager;
        private ToolStripMenuItem?     _rateLimitMenu;

        // Nur einmal pro Prozesslaufzeit warnen, nicht bei jedem Minimieren/
        // Wiederherstellen erneut (das erzeugt jedes Mal ein neues Fensterhandle
        // und damit einen erneuten RegisterHotKey-Versuch, siehe OnHandleCreated).
        private bool _bossKeyRegistrationWarned;

        // ------------------------------------------------------------------
        // P/Invoke
        // ------------------------------------------------------------------

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnregisterHotKey(IntPtr hWnd, int id);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern uint RegisterWindowMessage(string lpString);

        // ------------------------------------------------------------------
        // Konstruktor
        // ------------------------------------------------------------------

        public MainForm()
        {
            InitializeComponent();

            _inactivity = new InactivityWatcher(this, MinimizeToTray, () => _mediaViewer);
            _theme      = new ThemeManager(this, () => trayIcon);

            InitializeTrayIcon();
            _theme.Refresh();
            LoadWindowSettings();
            InitializeMediaProtection();
            _inactivity.LoadSettings();

            _webViewInitTask = InitializeWebViewAsync();
            _inactivity.Start();
            _ = InitializeRateLimitManagerAsync();

            try { _ = LoadUrlAsync(StartUrl(), bringToFront: false); }
            catch (Exception ex) { Log(ex, "Initialer LoadUrlAsync fehlgeschlagen"); }

            this.Resize   += (s, e) => { if (this.WindowState != FormWindowState.Normal) SaveWindowSettings(); };
            this.ResizeEnd += (s, e) => { if (this.WindowState == FormWindowState.Normal) SaveWindowSettings(); };
            this.Move      += (s, e) => { if (this.WindowState == FormWindowState.Normal) SaveWindowSettings(); };

            UpdateTrayMenuInactivityState();

            // Nach dem Aufbau: still im Hintergrund nach einer neueren Version sehen –
            // und danach stündlich nachsehen, ob die nächste Prüfung fällig ist.
            StartUpdateCheck();
            StartUpdateTimer();
        }

        // ------------------------------------------------------------------
        // InitializeComponent
        // ------------------------------------------------------------------

        private void InitializeComponent()
        {
            var version = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
            this.Text             = version != null ? $"Wrok {version.Major}.{version.Minor}.{version.Build}" : "Wrok";
            this.WindowState      = FormWindowState.Normal;
            this.StartPosition    = FormStartPosition.CenterScreen;
            this.FormBorderStyle  = FormBorderStyle.Sizable;
            this.ShowInTaskbar    = false;
            this.Visible          = false;
        }

        // ------------------------------------------------------------------
        // WebView-Initialisierung
        // ------------------------------------------------------------------

        private async Task InitializeWebViewAsync()
        {
            // EFS fuer die Browserdaten muss vor dem Start von WebView2 laufen.
            try { await ApplyWebViewDataEfsAtStartupAsync(); }
            catch (Exception ex) { Log(ex, "EFS Browserdaten beim Start fehlgeschlagen"); }

            _webView = new WebView2 { Dock = DockStyle.Fill };
            this.Controls.Add(_webView);

            _webViewManager = new WebViewManager(_webView, this, () => _inactivity?.Reset("WebView-Ereignis"));
            await _webViewManager.InitializeAsync();

            // Tab-Leiste (unsichtbar, bis zum ersten Mal ein Bot geöffnet wird) – siehe MainForm.Tabs.cs
            InitializeTabStrip();
        }

        // ------------------------------------------------------------------
        // Navigation
        // ------------------------------------------------------------------

        private async Task LoadUrlAsync(string url, bool bringToFront = true)
        {
            try
            {
                // Erst die (ggf. proxy-konfigurierte) CoreWebView2-Umgebung fertig
                // aufbauen lassen (siehe WebViewManager.InitializeAsync), statt hier
                // parallel loszulaufen - sonst kann NavigateAsyncs eigener
                // EnsureCoreWebView2Async(null)-Fallback mit der eigentlichen,
                // proxy-konfigurierten Initialisierung um die Wette laufen (zwei
                // konkurrierende EnsureCoreWebView2Async-Aufrufe mit unterschiedlichen
                // Environments). InitializeWebViewAsync faengt eigene Fehler bereits
                // intern ab, wirft also nie - der await hier ist unkritisch.
                if (_webViewInitTask != null)
                    await _webViewInitTask;

                if (_webViewManager != null)
                    await _webViewManager.NavigateAsync(url);
            }
            catch (Exception ex)
            {
                Log(ex, "LoadUrlAsync fehlgeschlagen");
            }

            if (!bringToFront) return;

            this.Show();
            this.WindowState = Properties.Settings.Default.IsMaximized
                ? FormWindowState.Maximized : FormWindowState.Normal;
            this.Opacity      = 1.0;
            this.ShowInTaskbar = true;
            this.BringToFront();
            this.Activate();
            UpdateMediaLock();
            _inactivity?.Reset("Fenster wieder angezeigt");
        }

        // ------------------------------------------------------------------
        // F-Tasten-Override (Makros) - lokale Tastenbehandlung
        // ------------------------------------------------------------------

        /// <summary>
        /// Greift, wenn ein normales WinForms-Control (nicht der WebView2-Inhalt
        /// selbst) den Fokus hat. Für den Fall, dass die Grok-Seite im WebView2
        /// fokussiert ist, ruft WebViewManager denselben Weg über
        /// HandleFKeyOverride direkt auf (CoreWebView2.AcceleratorKeyPressed).
        /// </summary>
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            Keys keyCode = keyData & Keys.KeyCode;

            // Strg+Tab / Strg+Umschalt+Tab = zwischen Tab 1 (Bots) und Tab 2 (Grok) wechseln
            // (greift, wenn der Fokus nicht in der Webseite liegt; dort übernimmt WrokHelper.js).
            if (keyCode == Keys.Tab && (keyData & Keys.Control) != 0 && (keyData & Keys.Alt) == 0 &&
                _tabStrip is { Visible: true })
            {
                SwitchTab();
                return true;
            }

            // Strg+Plus/Minus = Video-Geschwindigkeit, Strg+Rücktaste = 1×,
            // nur solange ein Video offen ist (Strg+0 allein ist Medien-Slot 10)
            // (sonst bleibt es beim normalen Zoom). Den Weg über die Grok-Seite nimmt
            // WrokHelper.js (mediaSpeed).
            if ((keyData & Keys.Modifiers & ~Keys.Shift) == Keys.Control &&
                _mediaViewer is VideoViewerForm { IsDisposed: false, IsVideo: true })
            {
                int? dir = keyCode switch
                {
                    Keys.Oemplus or Keys.Add       => 1,
                    Keys.OemMinus or Keys.Subtract => -1,
                    Keys.Back                      => 0,
                    _                              => null
                };
                if (dir is int d)
                {
                    ControlVideoSpeed(d);
                    return true;
                }
            }

            // F12 = nächstes, Umschalt+F12 = vorheriges Medium, solange das Medienfenster offen ist.
            if ((keyData == Keys.F12 || keyData == (Keys.F12 | Keys.Shift)) &&
                _mediaViewer is VideoViewerForm { IsDisposed: false })
            {
                PlayNextMedia(keyData == Keys.F12 ? 1 : -1);
                return true;
            }

            if (keyCode >= Keys.F1 && keyCode <= Keys.F12)
            {
                bool ctrl  = (keyData & Keys.Control) == Keys.Control;
                bool shift = (keyData & Keys.Shift)   == Keys.Shift;
                bool alt   = (keyData & Keys.Alt)     == Keys.Alt;
                if (HandleFKeyOverride(keyCode, ctrl, shift, alt))
                    return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        // ------------------------------------------------------------------
        // Logging
        // ------------------------------------------------------------------

        private static void Log(Exception ex, string message) =>
            Trace.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [MainForm] {message}: {ex}");
    }
}
