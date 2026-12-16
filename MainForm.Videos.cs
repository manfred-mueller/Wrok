using System.Diagnostics;
using System.Windows.Forms;

namespace Wrok
{
    public partial class MainForm
    {
        // ------------------------------------------------------------------
        // Medien-Menü: fünf Gruppen mit je zehn Schnellwahl-Slots
        // (Speicher, Gruppenordner, Export/Import: siehe MediaGroups.cs)
        // ------------------------------------------------------------------

        private ToolStripMenuItem? videosMenu;

        // Slot, aus dem das gerade angezeigte Medium stammt (für F12). Null, wenn
        // das Medium anders geöffnet wurde (Strg+Ö, letztes Bild …).
        private (int Group, int Index)? _currentSlot;

        private void InitializeVideosMenu()
        {
            videosMenu ??= new ToolStripMenuItem(Properties.Resources.VideosMenu);
            RefreshVideosMenu();
        }

        /// <summary>
        /// Erster Eintrag des Medien-Menüs: der Name der AKTIVEN Gruppe, aufklappbar zu
        /// den übrigen – wie bei den Makro-Profilen. Umschalten geht nur hier.
        /// </summary>
        private ToolStripMenuItem BuildActiveGroupMenu()
        {
            int active = VideoSlotStore.ActiveGroup;
            var root = new ToolStripMenuItem(VideoSlotStore.GroupLabel(active));

            for (int i = 0; i < VideoSlotStore.GroupCount; i++)
            {
                if (i == active) continue;                       // steht schon im Titel
                if (!VideoSlotStore.IsGroupUsed(i)) continue;    // leere Gruppen ausblenden

                int idx = i;
                root.DropDownItems.Add(VideoSlotStore.GroupLabel(i), null, (s, e) =>
                {
                    VideoSlotStore.SetActiveGroup(idx);
                    RefreshVideosMenu();
                });
            }

            // Leere Gruppen stehen nicht in der Liste; „Neue Gruppe" wechselt zur ersten.
            int unused = VideoSlotStore.IsGroupUsed(active) ? VideoSlotStore.FirstUnusedGroup(active) : -1;
            if (unused >= 0)
            {
                if (root.DropDownItems.Count > 0) root.DropDownItems.Add(new ToolStripSeparator());
                root.DropDownItems.Add(Properties.Resources.MediaGroupNew, null, (s, e) =>
                {
                    VideoSlotStore.SetActiveGroup(unused);
                    RefreshVideosMenu();

                    // Neue Gruppe gleich benennen und danach zum Befüllen zeigen. Erst wenn
                    // das Menü zu ist, deshalb BeginInvoke.
                    BeginInvoke((MethodInvoker)(() =>
                    {
                        RenameActiveMediaGroup();
                        ReopenTrayMenu(videosMenu);
                    }));
                });
            }

            root.DropDownItems.Add(new ToolStripSeparator());
            root.DropDownItems.Add(Properties.Resources.MediaGroupRename, null, (s, e) => RenameActiveMediaGroup());
            return root;
        }

        private void RefreshVideosMenu()
        {
            if (videosMenu == null) return;
            videosMenu.DropDownItems.Clear();
            videosMenu.DropDown.ShowItemToolTips = true;

            videosMenu.DropDownItems.Add(BuildActiveGroupMenu());
            videosMenu.DropDownItems.Add(new ToolStripSeparator());

            var slots = VideoSlotStore.Get();
            for (int i = 0; i < slots.Count; i++)
            {
                int idx = i;
                var slot = slots[i];

                string title = !string.IsNullOrWhiteSpace(slot.Name) ? slot.Name
                             : !string.IsNullOrWhiteSpace(slot.Url) ? slot.Url
                             : Properties.Resources.VideoSlotEmpty;

                var item = new ToolStripMenuItem(string.Format(Properties.Resources.VideoSlotMenuItem, i + 1, title)) { Tag = idx };
                item.ToolTipText = string.Format(Properties.Resources.VideoSlotTooltip, (i + 1) % 10) + "\n" + slot.Url;

                item.MouseDown += (sender, me) =>
                {
                    try
                    {
                        if (me.Button == MouseButtons.Left) PlayVideoSlot(idx);
                        else if (me.Button == MouseButtons.Right) EditVideoSlot(idx);
                    }
                    catch (Exception ex) { Log(ex, "Video-Slot-Klick fehlgeschlagen"); }
                };
                videosMenu.DropDownItems.Add(item);
            }

            videosMenu.DropDownItems.Add(new ToolStripSeparator());
            videosMenu.DropDownItems.Add(Properties.Resources.MediaLinksSaveMenuItem, null, async (s, e) => await SaveLinksAsFilesAsync());

            var videoIoMenu = new ToolStripMenuItem(Properties.Resources.VideosImportExport);
            videoIoMenu.DropDownItems.Add(Properties.Resources.VideosExport, null, (s, e) => ExportVideoSlots());
            videoIoMenu.DropDownItems.Add(Properties.Resources.VideosImport, null, (s, e) => ImportVideoSlots());
            videosMenu.DropDownItems.Add(videoIoMenu);
        }

        private void RenameActiveMediaGroup()
        {
            try
            {
                int group = VideoSlotStore.ActiveGroup;
                if (!Dialogs.ShowSingleLine(this, Properties.Resources.MediaGroupRename,
                                            Properties.Resources.MediaGroupName,
                                            VideoSlotStore.GroupName(group), out string entered)) return;

                WithMediaUnlocked(() => { VideoSlotStore.RenameGroup(group, entered); return true; });
                RefreshVideosMenu();
            }
            catch (Exception ex)
            {
                Log(ex, "RenameActiveMediaGroup fehlgeschlagen");
                MessageBox.Show(this, string.Format(Properties.Resources.MediaGroupRenameFailed, ex.Message),
                                Properties.Resources.VideosMenu, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ------------------------------------------------------------------
        // Export / Import der aktiven Gruppe
        // ------------------------------------------------------------------

        private async void ExportVideoSlots()
        {
            int group = VideoSlotStore.ActiveGroup;
            string fileStem = VideoSlotStore.SanitizeFolderName(VideoSlotStore.GroupLabel(group));
            if (fileStem.Length == 0) fileStem = "group";

            using var dlg = new SaveFileDialog
            {
                Title      = Properties.Resources.VideosExport,
                Filter     = Properties.Resources.MediaGroupZipFilter,
                FileName   = "wrok-media-" + fileStem + ".zip",
                DefaultExt = "zip"
            };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;

            try
            {
                try { Cursor.Current = Cursors.WaitCursor; } catch { }
                string path = dlg.FileName;
                var (files, missing) = await Task.Run(() => WithMediaUnlocked(() => VideoSlotStore.ExportGroup(group, path)));

                string text = missing > 0
                    ? string.Format(Properties.Resources.MediaGroupExportPartial, files, missing)
                    : string.Format(Properties.Resources.MediaGroupExportDone, files);
                MessageBox.Show(this, text, Properties.Resources.VideosMenu, MessageBoxButtons.OK,
                                missing > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Log(ex, "Gruppen-Export fehlgeschlagen");
                MessageBox.Show(this, Properties.Resources.VideosExportFailed + "\n\n" + ex.Message, Properties.Resources.VideosMenu,
                                MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                try { Cursor.Current = Cursors.Default; } catch { }
            }
        }

        private async void ImportVideoSlots()
        {
            int group = VideoSlotStore.ActiveGroup;

            using var dlg = new OpenFileDialog
            {
                Title      = Properties.Resources.VideosImport,
                Filter     = Properties.Resources.VideosFileFilter,
                DefaultExt = "zip"
            };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;

            if (MessageBox.Show(this, string.Format(Properties.Resources.VideosImportConfirm, VideoSlotStore.GroupLabel(group)),
                                Properties.Resources.VideosMenu, MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;

            string path = dlg.FileName;
            try
            {
                try { Cursor.Current = Cursors.WaitCursor; } catch { }

                string text;
                if (string.Equals(Path.GetExtension(path), ".json", StringComparison.OrdinalIgnoreCase))
                {
                    // Exportdatei bis 1.9: nur Slots, keine Dateien.
                    if (!VideoSlotStore.ImportLegacyJson(group, path))
                    {
                        MessageBox.Show(this, Properties.Resources.VideosImportInvalid, Properties.Resources.VideosMenu,
                                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    text = Properties.Resources.VideosImportDone;
                }
                else
                {
                    int files = await Task.Run(() => WithMediaUnlocked(() => VideoSlotStore.ImportGroup(group, path)));
                    if (files < 0)
                    {
                        MessageBox.Show(this, Properties.Resources.VideosImportInvalid, Properties.Resources.VideosMenu,
                                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    text = string.Format(Properties.Resources.MediaGroupImportDone, files);
                }

                RefreshVideosMenu();
                MessageBox.Show(this, text, Properties.Resources.VideosMenu, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Log(ex, "Gruppen-Import fehlgeschlagen");
                MessageBox.Show(this, Properties.Resources.VideosImportInvalid + "\n\n" + ex.Message, Properties.Resources.VideosMenu,
                                MessageBoxButtons.OK, MessageBoxIcon.Error);
                RefreshVideosMenu();
            }
            finally
            {
                try { Cursor.Current = Cursors.Default; } catch { }
            }
        }

        // ------------------------------------------------------------------
        // Abspielen, Weiterschalten, Bearbeiten
        // ------------------------------------------------------------------

        /// <summary>Spielt einen Slot der aktiven Gruppe (Strg+1 … Strg+0, Menü).</summary>
        internal void PlayVideoSlot(int index) => PlayVideoSlot(VideoSlotStore.ActiveGroup, index);

        /// <summary>Öffnet das Medienfenster für einen Slot. Leere Slots tun nichts.</summary>
        internal void PlayVideoSlot(int group, int index)
        {
            var slots = VideoSlotStore.Get(group);
            if (index < 0 || index >= slots.Count) return;

            string url = slots[index].Url;
            if (string.IsNullOrWhiteSpace(url)) return;

            // Ältere oder importierte Slots können noch auf Dateien außerhalb des
            // Gruppenordners zeigen: einmalig hineinkopieren und den Slot umstellen.
            var checkedUrl = EnsureSlotInGroupFolder(group, url);
            if (checkedUrl == null) return;
            if (checkedUrl != url)
            {
                VideoSlotStore.Set(group, index, slots[index] with { Url = checkedUrl });
                RefreshVideosMenu();
            }

            ShowVideoViewer(checkedUrl);
            _currentSlot = (group, index);
        }

        /// <summary>
        /// F12: nächster belegter Slot – in der Gruppe des laufenden Mediums, nach Slot 10
        /// wieder ab Slot 1, Bilder eingeschlossen. Stammt das Medium nicht aus einem Slot,
        /// kommt der erste belegte Slot der aktiven Gruppe. Ohne Medienfenster passiert nichts.
        /// </summary>
        internal void PlayNextMedia()
        {
            if (_mediaViewer is not VideoViewerForm { IsDisposed: false }) return;

            int group = _currentSlot?.Group ?? VideoSlotStore.ActiveGroup;
            int start = _currentSlot?.Index ?? -1;
            var slots = VideoSlotStore.Get(group);

            for (int step = 1; step <= slots.Count; step++)
            {
                int i = (start + step) % slots.Count;
                if (!string.IsNullOrWhiteSpace(slots[i].Url))
                {
                    PlayVideoSlot(group, i);
                    return;
                }
            }
        }

        private void EditVideoSlot(int index)
        {
            try
            {
                int group   = VideoSlotStore.ActiveGroup;
                var current = VideoSlotStore.Get(group)[index];
                string name = current.Name;
                string url  = current.Url;

                if (!Dialogs.ShowEditMacro(this, string.Format(Properties.Resources.VideoSlotEditTitle, index + 1), ref name, ref url)) return;

                url = url.Trim().Trim('"');

                // Slots nehmen nur Dateien aus dem Gruppenordner (oder Links) an.
                var checkedUrl = EnsureSlotInGroupFolder(group, url);
                if (checkedUrl == null) return;

                // Verwaiste Dateien räumt Werkzeuge → Medien aufräumen ab.
                VideoSlotStore.Set(group, index, new VideoSlot(name.Trim(), checkedUrl));
                RefreshVideosMenu();
            }
            catch (Exception ex)
            {
                Log(ex, "EditVideoSlot fehlgeschlagen");
            }
        }

        // ------------------------------------------------------------------
        // Links als Dateien sichern
        // ------------------------------------------------------------------

        private bool _savingLinks;

        /// <summary>
        /// Lädt ausgewählte Links der aktiven Gruppe über die Grok-Sitzung herunter,
        /// legt sie im Gruppenordner ab und stellt die Slots auf die Datei um.
        /// Haltepunkte und Geschwindigkeit in der Klammerliste bleiben erhalten.
        /// </summary>
        private async Task SaveLinksAsFilesAsync()
        {
            if (_savingLinks || _webViewManager == null) return;

            int group    = VideoSlotStore.ActiveGroup;
            string label = VideoSlotStore.GroupLabel(group);
            var slots    = VideoSlotStore.Get(group);

            var candidates = new List<int>();
            for (int i = 0; i < slots.Count; i++)
                if (IsHttpUrl(VideoViewerForm.SplitStops(slots[i].Url, out _))) candidates.Add(i);

            if (candidates.Count == 0)
            {
                MessageBox.Show(this, string.Format(Properties.Resources.MediaLinksSaveNone, label),
                                Properties.Resources.MediaLinksSaveTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var lines = candidates.Select(i =>
            {
                string bare = VideoViewerForm.SplitStops(slots[i].Url, out _);
                return string.IsNullOrWhiteSpace(slots[i].Name) ? $"{i + 1}: {bare}" : $"{i + 1}: {slots[i].Name}  –  {bare}";
            }).ToList();

            var chosen = Dialogs.ShowChecklist(this, Properties.Resources.MediaLinksSaveTitle,
                string.Format(Properties.Resources.MediaLinksSavePrompt, label), lines,
                Properties.Resources.MediaLinksSaveStart,
                sel => string.Format(Properties.Resources.MediaLinksSaveSelection, sel.Count, lines.Count));
            if (chosen == null || chosen.Count == 0) return;

            _savingLinks = true;
            using var progress = new ProgressDialog(Properties.Resources.MediaLinksSaveTitle);
            progress.ShowNear(this);

            int saved = 0;
            var failed = new List<string>();
            bool cancelled = false;
            try
            {
                string dir = WithMediaUnlocked(() => VideoSlotStore.EnsureGroupDir(group));

                for (int n = 0; n < chosen.Count; n++)
                {
                    if (progress.Cancellation.IsCancellationRequested) { cancelled = true; break; }

                    int index   = candidates[chosen[n]];
                    var slot    = VideoSlotStore.Get(group)[index];
                    string bare = VideoViewerForm.SplitStops(slot.Url, out _);
                    string suffix = slot.Url[bare.Length..];
                    string title  = string.IsNullOrWhiteSpace(slot.Name) ? $"{index + 1}" : slot.Name;

                    // Grok-Vorschaubild → Vollbild, wie beim Öffnen über Strg+Ö.
                    string url = bare.EndsWith("/preview-image", StringComparison.Ordinal)
                        ? bare[..^"preview-image".Length] + "content"
                        : bare;

                    string tmp = Path.Combine(dir, "~wrok-download-" + Guid.NewGuid().ToString("N") + ".part");
                    int current = n + 1;
                    progress.SetText(string.Format(Properties.Resources.MediaLinksSaveProgress, current, chosen.Count, title, Dialogs.FormatSize(0)));

                    string? type = null;
                    try
                    {
                        type = await _webViewManager.DownloadToFileAsync(url, tmp,
                            bytes => progress.SetText(string.Format(Properties.Resources.MediaLinksSaveProgress,
                                                                    current, chosen.Count, title, Dialogs.FormatSize(bytes))),
                            progress.Cancellation.Token);
                    }
                    catch (OperationCanceledException) { cancelled = true; }
                    catch (Exception ex) { Log(ex, $"Download von '{url}' fehlgeschlagen"); }

                    if (type == null)
                    {
                        try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                        if (cancelled) break;
                        failed.Add($"{index + 1}: {title}");
                        continue;
                    }

                    string ext = ExtensionFor(type, url);
                    string baseName = VideoSlotStore.SanitizeFolderName(string.IsNullOrWhiteSpace(slot.Name) ? $"Slot {index + 1}" : slot.Name);
                    if (baseName.Length == 0) baseName = $"Slot {index + 1}";

                    string final;
                    var same = WithMediaUnlocked(() => MediaProtection.FindIdenticalFile(tmp, dir, exceptSelf: true));
                    if (same != null)
                    {
                        File.Delete(tmp);
                        final = same;
                    }
                    else
                    {
                        final = MediaProtection.UniquePath(dir, baseName + ext);
                        File.Move(tmp, final);
                    }

                    VideoSlotStore.Set(group, index, slot with { Url = final + suffix });
                    saved++;
                }
            }
            catch (Exception ex)
            {
                Log(ex, "Links als Dateien sichern fehlgeschlagen");
                failed.Add(ex.Message);
            }
            finally
            {
                _savingLinks = false;
                progress.Close();
                RefreshVideosMenu();
            }

            string text = cancelled
                ? string.Format(Properties.Resources.MediaLinksSaveCancelled, saved)
                : string.Format(Properties.Resources.MediaLinksSaveDone, saved, chosen.Count);
            if (failed.Count > 0)
                text += "\n\n" + string.Format(Properties.Resources.MediaLinksSaveFailedList, string.Join("\n", failed));
            MessageBox.Show(this, text, Properties.Resources.MediaLinksSaveTitle, MessageBoxButtons.OK,
                            failed.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        /// <summary>Dateiendung aus dem Content-Type, sonst aus der Adresse, sonst .mp4.</summary>
        private static string ExtensionFor(string contentType, string url)
        {
            string type = contentType.Split(';')[0].Trim().ToLowerInvariant();
            switch (type)
            {
                case "video/mp4":       return ".mp4";
                case "video/webm":      return ".webm";
                case "video/quicktime": return ".mov";
                case "video/ogg":       return ".ogv";
                case "image/png":       return ".png";
                case "image/jpeg":      return ".jpg";
                case "image/gif":       return ".gif";
                case "image/webp":      return ".webp";
                case "image/bmp":       return ".bmp";
            }
            try
            {
                string ext = Path.GetExtension(new Uri(url).AbsolutePath);
                if (!string.IsNullOrEmpty(ext) && ext.Length <= 5) return ext.ToLowerInvariant();
            }
            catch { }
            return type.StartsWith("image/", StringComparison.Ordinal) ? ".png" : ".mp4";
        }
    }
}
