using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Diagnostics;
using System.Text.Json;

namespace Wrok
{
    /// <summary>
    /// Merkt sich Namen und zuletzt geöffnete Seite der beiden Tabs
    /// (%LOCALAPPDATA%\Wrok\tabs.json). Tab 1 = Bot-Seiten, Tab 2 = alle anderen
    /// grok.com-Seiten. Leere Namen bedeuten den Standardnamen.
    /// </summary>
    internal static class TabStore
    {
        internal sealed record TabState(string Tab1Title, string Tab2Title, string Tab1Url, string Tab2Url);

        private static readonly object _lock = new();
        private static TabState? _state;

        private static string FilePath => Path.Combine(MediaProtection.WrokDir, "tabs.json");

        public static TabState Get()
        {
            lock (_lock)
            {
                if (_state != null) return _state;
                try
                {
                    if (File.Exists(FilePath))
                        _state = JsonSerializer.Deserialize<TabState>(File.ReadAllText(FilePath));
                }
                catch (Exception ex) { Trace.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [TabStore] Laden fehlgeschlagen: {ex}"); }
                _state = new TabState(_state?.Tab1Title ?? string.Empty, _state?.Tab2Title ?? string.Empty,
                                      _state?.Tab1Url ?? string.Empty, _state?.Tab2Url ?? string.Empty);
                return _state;
            }
        }

        public static void Update(Func<TabState, TabState> change)
        {
            lock (_lock)
            {
                var next = change(Get());
                if (next == _state) return;
                _state = next;
                try
                {
                    Directory.CreateDirectory(MediaProtection.WrokDir);
                    File.WriteAllText(FilePath, JsonSerializer.Serialize(_state, new JsonSerializerOptions { WriteIndented = true }));
                }
                catch (Exception ex) { Trace.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [TabStore] Speichern fehlgeschlagen: {ex}"); }
            }
        }
    }

    /// <summary>
    /// Schmale Leiste mit den beiden Tabs (Tab 1 = Bots, Tab 2 = Grok) über der Browser-Ansicht.
    /// Selbst gezeichnet, damit sie sich unauffällig an Hell/Dunkel von Windows anpasst.
    /// </summary>
    internal sealed class TabStrip : Panel
    {
        private readonly Func<string> _tab1Title, _tab2Title;
        private readonly Func<bool> _tab2Active;
        private Rectangle _mainRect, _linkRect;

        /// <summary>Linksklick auf einen Tab (false = Tab 1, true = Tab 2).</summary>
        public event Action<bool>? TabClicked;
        /// <summary>Rechtsklick oder Doppelklick auf einen Tab.</summary>
        public event Action<bool, Point>? TabMenuRequested;

        public TabStrip(Func<string> tab1Title, Func<string> tab2Title, Func<bool> tab2Active)
        {
            _tab1Title  = tab1Title;
            _tab2Title  = tab2Title;
            _tab2Active = tab2Active;
            Dock = DockStyle.Top;
            Height = Math.Max(26, (int)(Font.Height * 1.9));
            DoubleBuffered = true;
            Microsoft.Win32.SystemEvents.UserPreferenceChanged += OnThemeChanged;
        }

        private void OnThemeChanged(object? sender, Microsoft.Win32.UserPreferenceChangedEventArgs e)
        {
            try { if (!IsDisposed) BeginInvoke((MethodInvoker)Invalidate); } catch { }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) Microsoft.Win32.SystemEvents.UserPreferenceChanged -= OnThemeChanged;
            base.Dispose(disposing);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            bool dark = ThemeManager.IsDarkMode();
            var back      = dark ? Color.FromArgb(32, 32, 32)    : SystemColors.Control;
            var text      = dark ? Color.FromArgb(225, 225, 225) : SystemColors.ControlText;
            var dim       = dark ? Color.FromArgb(150, 150, 150) : SystemColors.GrayText;
            var accent    = dark ? Color.FromArgb(96, 165, 250)  : SystemColors.Highlight;
            var activeBg  = dark ? Color.FromArgb(48, 48, 48)    : SystemColors.ControlLightLight;

            var g = e.Graphics;
            g.Clear(back);

            using var bold = new Font(Font, FontStyle.Bold);
            int x = 8;
            _mainRect = DrawTab(g, _tab1Title(), !_tab2Active(), ref x);
            _linkRect = DrawTab(g, _tab2Title(),  _tab2Active(), ref x);

            Rectangle DrawTab(Graphics gr, string title, bool active, ref int left)
            {
                var font = active ? bold : Font;
                var size = TextRenderer.MeasureText(gr, title, font);
                var rect = new Rectangle(left, 2, size.Width + 24, Height - 2);
                if (active)
                {
                    using var bg = new SolidBrush(activeBg);
                    gr.FillRectangle(bg, rect);
                    using var bar = new SolidBrush(accent);
                    gr.FillRectangle(bar, rect.Left, rect.Bottom - 3, rect.Width, 3);
                }
                TextRenderer.DrawText(gr, title, font, rect, active ? text : dim,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                left = rect.Right + 4;
                return rect;
            }
        }

        private bool? HitTest(Point p) =>
            _mainRect.Contains(p) ? false : _linkRect.Contains(p) ? true : null;

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (HitTest(e.Location) is not bool link) return;
            if (e.Button == MouseButtons.Left) TabClicked?.Invoke(link);
            else if (e.Button == MouseButtons.Right) TabMenuRequested?.Invoke(link, PointToScreen(e.Location));
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (e.Button == MouseButtons.Left && HitTest(e.Location) is bool link)
                TabMenuRequested?.Invoke(link, PointToScreen(e.Location));
        }
    }

    public partial class MainForm
    {
        // ------------------------------------------------------------------
        // Zwei Tabs: Tab 1 zeigt Bot-Seiten (grok.com/bot/…), Tab 2 alle anderen
        // grok.com-Seiten. Tab 1 ist die ursprüngliche Ansicht (_webView), Tab 2 wird
        // beim ersten Bedarf angelegt (_linkView). Die Tab-Leiste erscheint, sobald
        // zum ersten Mal ein Bot geöffnet wird; bis dahin verhält sich Wrok wie bisher.
        // ------------------------------------------------------------------

        private WebView2?       _linkView;
        private WebViewManager? _linkManager;
        private Task?           _linkInitTask;
        private TabStrip?       _tabStrip;
        private bool            _linkActive;   // true = Tab 2 sichtbar

        /// <summary>Die Ansicht, die gerade sichtbar ist – dorthin gehen Makros.</summary>
        internal WebViewManager? ActiveManager => _linkActive && _linkManager != null ? _linkManager : _webViewManager;

        /// <summary>Alle Ansichten, die schon bereit sind (für Einstellungen, die überall gelten).</summary>
        private IEnumerable<WebViewManager> AllManagers()
        {
            if (_webViewManager != null) yield return _webViewManager;
            if (_linkManager != null) yield return _linkManager;
        }

        /// <summary>Die Tabs werden nur noch zugeordnet, wenn die Tab-Leiste da ist.</summary>
        private bool RoutingActive => _tabStrip is { Visible: true };

        private static string TabTitle(int tab)
        {
            var st = TabStore.Get();
            string name = tab == 1 ? st.Tab1Title : st.Tab2Title;
            return string.IsNullOrWhiteSpace(name)
                ? (tab == 1 ? Properties.Resources.TabBotsDefault : Properties.Resources.TabGrokDefault)
                : name;
        }

        /// <summary>Startseite für Tab 1: die zuletzt geöffnete Bot-Seite, sonst grok.com.</summary>
        private string StartUrl()
        {
            string saved = TabStore.Get().Tab1Url;
            return IsBotUrl(saved) ? saved : baseUrl;
        }

        /// <summary>Legt die Tab-Leiste an und hängt die Zuordnung an Tab 1.</summary>
        private void InitializeTabStrip()
        {
            _tabStrip = new TabStrip(() => TabTitle(1), () => TabTitle(2), () => _linkActive) { Visible = false };
            var tip = new ToolTip();
            tip.SetToolTip(_tabStrip, Properties.Resources.TabStripHint);
            _tabStrip.TabClicked += tab2 => _ = SelectTabAsync(tab2);
            _tabStrip.TabMenuRequested += ShowTabMenu;
            this.Controls.Add(_tabStrip);
            _webView?.BringToFront();   // Fill-Ansicht nach vorn, damit die Leiste oben andockt

            if (_webViewManager != null) AttachRouting(_webViewManager, tab1: true);

            // Schon einmal einen Bot benutzt: Leiste gleich zeigen.
            if (IsBotUrl(TabStore.Get().Tab1Url))
                _tabStrip.Visible = true;
        }

        private void ShowTabStrip()
        {
            if (_tabStrip != null && !_tabStrip.Visible) _tabStrip.Visible = true;
        }

        private void ShowTabMenu(bool tab2, Point screen)
        {
            var menu = new ContextMenuStrip();
            menu.Items.Add(Properties.Resources.TabRename, null, (s, e) => RenameTab(tab2 ? 2 : 1));
            menu.Closed += (s, e) => BeginInvoke((MethodInvoker)menu.Dispose);
            menu.Show(screen);
        }

        private void RenameTab(int tab)
        {
            try
            {
                var state = TabStore.Get();
                string current = tab == 1 ? state.Tab1Title : state.Tab2Title;
                if (!Dialogs.ShowSingleLine(this, Properties.Resources.TabRename, Properties.Resources.TabName,
                                            current, out string entered)) return;
                entered = entered.Trim();
                TabStore.Update(s => tab == 1 ? s with { Tab1Title = entered } : s with { Tab2Title = entered });
                _tabStrip?.Invalidate();
            }
            catch (Exception ex) { Log(ex, "Tab umbenennen fehlgeschlagen"); }
        }

        /// <summary>Strg+Tab: zwischen den Tabs wechseln (nur, wenn die Tab-Leiste da ist).</summary>
        internal void SwitchTab()
        {
            if (!RoutingActive) return;
            _ = SelectTabAsync(!_linkActive);
        }

        /// <summary>Zeigt Tab 1 (false) oder Tab 2 (true).</summary>
        private async Task SelectTabAsync(bool tab2)
        {
            try
            {
                if (tab2)
                {
                    bool fresh = _linkManager == null;
                    await EnsureLinkViewAsync();
                    if (_linkView == null) return;

                    // Erster Aufruf: dort weitermachen, wo Tab 2 zuletzt stand.
                    if (fresh && _linkManager?.Core != null)
                    {
                        string src = _linkManager.Core.Source ?? string.Empty;
                        if (src.Length == 0 || src == "about:blank")
                        {
                            string saved = TabStore.Get().Tab2Url;
                            _linkManager.Core.Navigate(IsGrokUrl(saved) && !IsBotUrl(saved) ? saved : baseUrl);
                        }
                    }
                }

                _linkActive = tab2 && _linkView != null;
                if (_linkActive) ShowTabStrip();
                if (_linkView != null) _linkView.Visible = _linkActive;
                if (_webView  != null) _webView.Visible  = !_linkActive;
                (_linkActive ? (Control?)_linkView : _webView)?.Focus();
                _tabStrip?.Invalidate();
            }
            catch (Exception ex) { Log(ex, "Tab wechseln fehlgeschlagen"); }
        }

        /// <summary>Legt Tab 2 beim ersten Bedarf an – in derselben Umgebung wie Tab 1.</summary>
        private Task EnsureLinkViewAsync() => _linkInitTask ??= CreateLinkViewAsync();

        private async Task CreateLinkViewAsync()
        {
            if (_webViewInitTask != null) await _webViewInitTask;
            var env = _webViewManager?.CoreEnvironment;
            if (env == null) return;

            _linkView = new WebView2 { Dock = DockStyle.Fill, Visible = false };
            this.Controls.Add(_linkView);
            _linkView.BringToFront();
            _ = _linkView.Handle;   // unsichtbare Controls bekommen sonst kein Handle – WebView2 braucht eins

            var manager = new WebViewManager(_linkView, this, () => _inactivity?.Reset("WebView-Ereignis (Tab 2)"));
            await manager.InitializeWithEnvironmentAsync(env);
            if (IsHandleCreated) manager.CreateInputSimulator();
            _linkManager = manager;
            AttachRouting(manager, tab1: false);
            UpdateBrowserAccelerators();
        }

        // ------------------------------------------------------------------
        // Zuordnung: Bot-Seiten → Tab 1, alle anderen grok.com-Seiten → Tab 2
        // ------------------------------------------------------------------

        private static bool IsGrokHost(string host) =>
            host.Equals("grok.com", StringComparison.OrdinalIgnoreCase) ||
            host.EndsWith(".grok.com", StringComparison.OrdinalIgnoreCase);

        private static bool IsGrokUrl(string url) =>
            Uri.TryCreate(url, UriKind.Absolute, out var u) &&
            (u.Scheme == Uri.UriSchemeHttps || u.Scheme == Uri.UriSchemeHttp) && IsGrokHost(u.Host);

        private static bool IsBotUrl(string url) =>
            IsGrokUrl(url) && new Uri(url).AbsolutePath.StartsWith("/bot/", StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// Seiten, die zwischen den Tabs verschoben werden dürfen: nur grok.com selbst
        /// (nicht accounts.grok.com o. Ä.) und keine Anmelde-Seiten, damit ein Login
        /// nicht zwischen den Tabs hin- und herspringt.
        /// </summary>
        private static bool IsRoutable(string url)
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var u)) return false;
            if (u.Scheme != Uri.UriSchemeHttps && u.Scheme != Uri.UriSchemeHttp) return false;
            string host = u.Host.ToLowerInvariant();
            if (host != "grok.com" && host != "www.grok.com") return false;
            string path = u.AbsolutePath.ToLowerInvariant();
            return !(path.Contains("sign") || path.Contains("login") || path.Contains("auth"));
        }

        /// <summary>
        /// Hängt die Zuordnung an eine Ansicht. Volle Seitenwechsel werden vor dem Laden
        /// abgefangen (NavigationStarting), Seitenwechsel innerhalb von grok.com (die Seite
        /// ändert nur die Adresse, z. B. die Bots in der Seitenleiste) danach (SourceChanged):
        /// Dann öffnet der richtige Tab die Seite und dieser Tab geht einen Schritt zurück.
        /// </summary>
        private void AttachRouting(WebViewManager manager, bool tab1)
        {
            var core = manager.Core;
            if (core == null) return;

            core.NavigationStarting += (s, e) =>
            {
                try
                {
                    if (e.IsRedirected || !RoutingActive || !IsRoutable(e.Uri)) return;
                    bool wantTab1 = IsBotUrl(e.Uri);
                    if (wantTab1 == tab1) return;
                    e.Cancel = true;
                    string url = e.Uri;
                    BeginInvoke((MethodInvoker)(() => _ = OpenInTabAsync(wantTab1, url)));
                }
                catch (Exception ex) { Log(ex, "NavigationStarting (Tabs) fehlgeschlagen"); }
            };

            core.SourceChanged += (s, e) =>
            {
                try
                {
                    string src = core.Source ?? string.Empty;
                    if (!IsRoutable(src)) return;
                    bool bot = IsBotUrl(src);

                    // Zuletzt geöffnete Seite des Tabs merken.
                    if (bot == tab1)
                        TabStore.Update(st => tab1 ? st with { Tab1Url = src } : st with { Tab2Url = src });

                    // Erster Bot in Tab 1: ab jetzt gibt es zwei Tabs.
                    if (tab1 && bot && !RoutingActive) { ShowTabStrip(); return; }

                    if (e.IsNewDocument || !RoutingActive || bot == tab1) return;
                    BeginInvoke((MethodInvoker)(async () =>
                    {
                        await OpenInTabAsync(bot, src);
                        try
                        {
                            if (core.CanGoBack) core.GoBack();
                            else
                            {
                                var st = TabStore.Get();
                                core.Navigate(tab1 ? StartUrl() : (IsGrokUrl(st.Tab2Url) ? st.Tab2Url : baseUrl));
                            }
                        }
                        catch (Exception ex) { Log(ex, "Zurück nach Tab-Wechsel fehlgeschlagen"); }
                    }));
                }
                catch (Exception ex) { Log(ex, "SourceChanged (Tabs) fehlgeschlagen"); }
            };
        }

        /// <summary>
        /// Anmeldefenster müssen ein echtes Popup bleiben: Sie melden das Ergebnis per
        /// window.opener an grok.com zurück. Google, Apple, xAI und die OAuth-Seiten von X.
        /// </summary>
        private static bool IsSignInPopup(Uri u)
        {
            string host = u.Host.ToLowerInvariant();
            if (host is "accounts.google.com" or "appleid.apple.com") return true;
            if (host == "x.ai" || host.EndsWith(".x.ai")) return true;
            if (host == "spacexsi.com" || host.EndsWith(".spacexsi.com")) return true;
            if (host is "x.com" or "twitter.com" or "api.x.com" or "api.twitter.com" or "mobile.x.com")
                return u.AbsolutePath.Contains("oauth", StringComparison.OrdinalIgnoreCase);
            return false;
        }

        /// <summary>
        /// Ein Link will ein neues Fenster öffnen. Bot-Seiten gehen in Tab 1, andere
        /// grok.com-Seiten in Tab 2, andere Webseiten in den Standardbrowser. Anmelde-
        /// Popups und alles ohne http(s) (about:blank, blob: …) laufen wie bisher.
        /// </summary>
        internal void HandleNewWindowRequested(WebViewManager source, CoreWebView2NewWindowRequestedEventArgs e)
        {
            if (!Uri.TryCreate(e.Uri, UriKind.Absolute, out var u)) return;
            if (u.Scheme != Uri.UriSchemeHttps && u.Scheme != Uri.UriSchemeHttp) return;
            if (IsSignInPopup(u)) return;

            e.Handled = true;
            string url = u.AbsoluteUri;

            if (IsGrokHost(u.Host))
            {
                BeginInvoke((MethodInvoker)(() => _ = OpenInTabAsync(IsBotUrl(url), url)));
                return;
            }

            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
            catch (Exception ex) { Log(ex, $"Link im Standardbrowser öffnen fehlgeschlagen: {url}"); }
        }

        /// <summary>Öffnet <paramref name="url"/> in Tab 1 oder Tab 2 und zeigt diesen Tab.</summary>
        private async Task OpenInTabAsync(bool tab1, string url)
        {
            try
            {
                if (tab1)
                {
                    ShowTabStrip();
                    await SelectTabAsync(false);
                    _webViewManager?.Core?.Navigate(url);
                }
                else
                {
                    await EnsureLinkViewAsync();
                    if (_linkManager?.Core == null) return;
                    _linkManager.Core.Navigate(url);
                    await SelectTabAsync(true);
                }
            }
            catch (Exception ex) { Log(ex, $"Seite in Tab {(tab1 ? 1 : 2)} öffnen fehlgeschlagen"); }
        }
    }
}
