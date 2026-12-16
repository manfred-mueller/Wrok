using System.Diagnostics;
using System.Reflection;

namespace Wrok
{
    public partial class AboutForm : Form
    {
        public AboutForm()
        {
            InitializeComponent();
            InitContent();
        }

        private PictureBox picIcon = null!;
        private Label lblTitle = null!;
        private Label lblSubtitle = null!;
        private Label lblVersion = null!;
        private LinkLabel linkGitHub = null!;
        private Button btnClose = null!;
        private Button btnManual = null!;
        private Button btnUpdate = null!;

        private void InitializeComponent()
        {
            // Icon picture box setup and resource fallback.
            picIcon = new PictureBox();
            picIcon.Size = new Size(48, 48);
            picIcon.Location = new Point(12, 12);
            picIcon.SizeMode = PictureBoxSizeMode.StretchImage;

            try
            {
                picIcon.Image = Properties.Resources.wrok_black.ToBitmap();
            }
            catch
            {
                // Fall back to a generic application icon if resource is missing.
                picIcon.Image = SystemIcons.Application.ToBitmap();
            }

            // Title label configuration.
            lblTitle = new Label();
            lblTitle.AutoSize = true;
            lblTitle.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
            lblTitle.Location = new Point(72, 12);
            lblTitle.Text = "Wrok";

            // Untertitel: was Wrok ist.
            lblSubtitle = new Label();
            lblSubtitle.AutoSize = true;
            lblSubtitle.Font = new Font("Segoe UI", 9F);
            lblSubtitle.Location = new Point(72, 36);
            lblSubtitle.Text = Properties.Resources.AboutSubtitle;

            // Version label configuration.
            lblVersion = new Label();
            lblVersion.AutoSize = true;
            lblVersion.Font = new Font("Segoe UI", 9F);
            lblVersion.Location = new Point(72, 58);
            lblVersion.Text = "Version";

            // GitHub link label configuration.
            linkGitHub = new LinkLabel();
            linkGitHub.AutoSize = true;
            linkGitHub.Font = new Font("Segoe UI", 9F);
            linkGitHub.Location = new Point(72, 82);
            linkGitHub.Text = "GitHub: manfred-mueller/Wrok";
            linkGitHub.TabStop = true;
            linkGitHub.LinkClicked += LinkGitHub_LinkClicked;

            // Update button: on-demand check against GitHub.
            btnUpdate = new Button();
            btnUpdate.Text = Wrok.Properties.Resources.CheckForUpdatesButton;
            btnUpdate.AutoSize = false;
            btnUpdate.Size = new Size(150, 28);
            btnUpdate.Location = new Point(12, 118);
            btnUpdate.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnUpdate.Click += BtnUpdate_Click;

            // Manual button: opens a short manual explaining macros and data clearing.
            btnManual = new Button();
            btnManual.Text = Wrok.Properties.Resources.Manual;
            btnManual.AutoSize = false;
            btnManual.Size = new Size(90, 28);
            btnManual.Location = new Point(238, 118);
            btnManual.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnManual.Click += BtnManual_Click;

            // Close button configuration — closes the about dialog.
            btnClose = new Button();
            btnClose.Text = Properties.Resources.Close;
            btnClose.DialogResult = DialogResult.OK;
            btnClose.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnClose.Location = new Point(340, 118);
            btnClose.Size = new Size(90, 28);

            // Finalize form.
            this.AcceptButton = btnClose;
            this.CancelButton = btnClose;
            this.ClientSize = new Size(442, 160);
            this.Controls.Add(picIcon);
            this.Controls.Add(lblTitle);
            this.Controls.Add(lblSubtitle);
            this.Controls.Add(lblVersion);
            this.Controls.Add(linkGitHub);
            this.Controls.Add(btnUpdate);
            this.Controls.Add(btnManual);
            this.Controls.Add(btnClose);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Text = Properties.Resources.AboutWrok;
        }

        // Populate version and title from the executing assembly.
        private void InitContent()
        {
            try
            {
                var asm = Assembly.GetExecutingAssembly();
                var name = asm.GetName();
                var version = name.Version;

                lblTitle.Text = name.Name ?? "Wrok";

                if (version != null)
                {
                    lblVersion.Text = $"Version {version.Major}.{version.Minor}.{version.Build}";
                }
            }
            catch
            {
                lblVersion.Text = Properties.Resources.UnknownVersion;
            }
        }

        // Open project GitHub page using the default shell.
        private void LinkGitHub_LinkClicked(object? sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                var url = "https://github.com/manfred-mueller/Wrok";
                Process.Start(new ProcessStartInfo
                {
                    FileName = url,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                Trace.WriteLine(String.Format(Properties.Resources.CouldnTOpenLinkToGitHub0, ex));
                MessageBox.Show(
                    Properties.Resources.LinkCouldnTBeOepened,
                    "Wrok",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        // Manuelle Update-Prüfung: laeuft immer, unabhaengig von Schalter und Drossel.
        private async void BtnUpdate_Click(object? sender, EventArgs e)
        {
            var original = btnUpdate.Text;
            try
            {
                btnUpdate.Enabled = false;
                btnUpdate.Text = Properties.Resources.CheckForUpdatesRunning;

                var result = await UpdateChecker.CheckNowAsync();

                switch (result.Outcome)
                {
                    case UpdateOutcome.UpdateAvailable when result.Info != null:
                        await OfferInstallAsync(result.Info);
                        break;

                    case UpdateOutcome.UpToDate:
                        MessageBox.Show(this, Properties.Resources.UpdateUpToDate,
                            Properties.Resources.CheckForUpdatesButton,
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                        break;

                    default:
                        MessageBox.Show(this, Properties.Resources.UpdateCheckFailed,
                            Properties.Resources.CheckForUpdatesButton,
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        break;
                }
            }
            catch (Exception ex)
            {
                Trace.WriteLine($"BtnUpdate_Click failed: {ex}");
            }
            finally
            {
                // Nach einer erfolgreich angestossenen Installation beendet sich die
                // App gleich selbst (Program.RestartApplicationForUpdate) - btnUpdate
                // existiert dann u.U. nicht mehr in einem gültigen Zustand.
                if (!IsDisposed)
                {
                    btnUpdate.Text = original;
                    btnUpdate.Enabled = true;
                }
            }
        }

        /// <summary>
        /// Nach Bestätigung: Installer herunterladen, signaturprüfen, starten und die
        /// App neu starten (siehe Program.RestartApplicationForUpdate). Ohne
        /// passendes Installer-Asset im Release fällt das Verhalten auf das bisherige
        /// "Release-Seite im Browser öffnen" zurück.
        /// </summary>
        private async Task OfferInstallAsync(UpdateInfo info)
        {
            if (string.IsNullOrWhiteSpace(info.InstallerUrl))
            {
                var fallbackAnswer = MessageBox.Show(
                    this,
                    string.Format(Properties.Resources.UpdateAvailableBalloon, info.TagName),
                    Properties.Resources.UpdateAvailableTitle,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (fallbackAnswer == DialogResult.Yes)
                    OpenUrl(info.ReleaseUrl);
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
                btnUpdate.Text = Properties.Resources.UpdateDownloading;

                var installerPath = await UpdateInstaller.DownloadAsync(info);
                Program.RestartApplicationForUpdate(installerPath);
            }
            catch (Exception ex)
            {
                Trace.WriteLine($"OfferInstallAsync failed: {ex}");
                MessageBox.Show(
                    this,
                    Properties.Resources.UpdateInstallFailed,
                    Properties.Resources.UpdateAvailableTitle,
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OpenUrl(string url)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(url)) return;
                Process.Start(new ProcessStartInfo { FileName = url, UseShellExecute = true });
            }
            catch (Exception ex)
            {
                Trace.WriteLine(String.Format(Properties.Resources.CouldnTOpenLinkToGitHub0, ex));
                MessageBox.Show(Properties.Resources.LinkCouldnTBeOepened, "Wrok",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnManual_Click(object? sender, EventArgs e)
        {
            try
            {
                ShowManualDialog();
            }
            catch (Exception ex)
            {
                Trace.WriteLine($"ShowManualDialog failed: {ex}");
            }
        }

        // Show a modal dialog with a short manual describing macros and cache clearing behavior.
        private void ShowManualDialog()
        {
            using var dlg = new Form()
            {
                Text = Wrok.Properties.Resources.Manual,
                StartPosition = FormStartPosition.CenterParent,
                ClientSize = new Size(720, 430),
                FormBorderStyle = FormBorderStyle.SizableToolWindow,
                MinimizeBox = false,
                MaximizeBox = false
            };

            var tb = new TextBox()
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9F),
                BackColor = SystemColors.Window,
                ForeColor = SystemColors.ControlText
            };

            tb.Text = GetManualText();

            // Create bottom panel that will contain the OK button.
            var panel = new Panel() { Dock = DockStyle.Bottom, Height = 44 };

            var btnOk = new Button()
            {
                Text = Properties.Resources.OK,
                DialogResult = DialogResult.OK,
                Size = new Size(90, 28),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };

            // Position the button relative to the panel's client size and keep it right-aligned on resize.
            void PositionOkButton()
            {
                try
                {
                    btnOk.Location = new Point(Math.Max(8, panel.ClientSize.Width - btnOk.Width - 10), (panel.ClientSize.Height - btnOk.Height) / 2);
                }
                catch { /* defensive */ }
            }

            // Initial positioning and resize handler.
            panel.Resize += (s, e) => PositionOkButton();
            panel.Controls.Add(btnOk);

            // Add controls in correct z-order (text fills, panel at bottom).
            dlg.Controls.Add(tb);
            dlg.Controls.Add(panel);

            // Accept button and shown-focus behavior.
            dlg.AcceptButton = btnOk;
            dlg.Shown += (s, e) =>
            {
                try
                {
                    PositionOkButton();
                    btnOk.Focus();
                }
                catch { }
            };

            // Close dialog when OK clicked (DialogResult is already set).
            btnOk.Click += (s, e) => dlg.Close();

            dlg.ShowDialog(this);
        }

        /// <summary>
        /// Liefert den Handbuchtext mit Windows-Zeilenenden.
        ///
        /// Nötig, weil die Anzeige eine multiline TextBox ist: Das Windows-EDIT-Control
        /// braucht \r\n und verschluckt einzelne \n – insbesondere Leerzeilen zwischen
        /// Abschnitten. Und in der .resx lässt sich das nicht lösen, denn XML-Parser
        /// normalisieren Zeilenenden in Inhalten laut Spezifikation immer auf \n.
        /// Die Umwandlung gehört deshalb hierher.
        /// </summary>
        private string GetManualText()
        {
            var text = Wrok.Properties.Resources.MacroHelp ?? string.Empty;

            // Erst vereinheitlichen, dann durchgängig auf \r\n bringen –
            // so entstehen auch bei gemischten Eingaben keine doppelten Umbrüche.
            return text.Replace("\r\n", "\n")
                       .Replace("\r", "\n")
                       .Replace("\n", "\r\n");
        }
    }
}
