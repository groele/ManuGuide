using System;
using System.IO;
using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    public static partial class SettingsManager
    {
        public static void Save()
        {
            TrySave(out _);
        }

        public static bool TrySave(out string error) => TrySave(Current, out error);

        internal static bool TrySave(PluginSettings candidate, out string error)
        {
            lock (_lock)
            {
                if (scanSnapshot.Value != null)
                {
                    error = "当前设置为只读快照，无法保存更改。";
                    return false;
                }
                if (_current == null) Load();
                if (candidate == null || !ReferenceEquals(candidate.Revision, _current.Revision))
                {
                    error = "当前设置已更新，请重新打开编辑页面后再保存。";
                    return false;
                }
                if (!TryCommit(SettingsFile, candidate, ref _current, out error))
                {
                    // Compatibility with older callers editing Current directly.
                    if (ReferenceEquals(candidate, _current) && lastCommitted != null)
                        _current = Clone(lastCommitted);
                    return false;
                }
                lastCommitted = Clone(_current);
            }
            // Publishing is separate from persistence. A subscriber exception must
            // not report a failed save after the file has already been replaced.
            try { EventBus.TriggerSettingsChanged(); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex.GetType().Name); }
            return true;
        }

        // Display preferences and formatting presets never change scanning rules.
        // Avoid a SettingsChanged broadcast, which would discard an active review.
        internal static bool TrySaveFormattingProfiles(ProfileMap profiles, out string error) =>
            TrySavePreferences(candidate => candidate.FormattingProfiles = FormattingProfiles.Copy(profiles), out error);

        private static ProfileMap RequireActiveFormats(PluginSettings candidate, string id)
        {
            var active = JournalStandards.Active(candidate);
            if (active == null || active.Id != id)
                throw new InvalidOperationException("期刊已切换，请重新选择排版方案。");
            return active.Formats;
        }

        internal static bool TrySaveJournalFormat(string id, string name, SelectionFormatOptions options,
            bool overwrite, out string error) => TrySavePreferences(candidate =>
                FormattingProfiles.Save(RequireActiveFormats(candidate, id), name, options, overwrite), out error);

        internal static bool TryDeleteJournalFormat(string id, string name, out string error) =>
            TrySavePreferences(candidate =>
            {
                if (!RequireActiveFormats(candidate, id).Remove(name))
                    throw new InvalidOperationException("期刊版式已被移除，请刷新后重试。");
            }, out error);

        internal static bool TrySaveReviewPreferences(bool compact, bool advance, out string error) =>
            TrySavePreferences(candidate =>
            {
                candidate.CompactReview = compact;
                candidate.AdvanceReview = advance;
            }, out error);

        private static bool TrySavePreferences(Action<PluginSettings> edit, out string error)
        {
            lock (_lock)
            {
                if (scanSnapshot.Value != null)
                {
                    error = "当前设置为只读快照，无法保存更改。";
                    return false;
                }
                if (_current == null) Load();
                PluginSettings candidate;
                try { candidate = Clone(_current); edit(candidate); }
                catch (Exception ex) { error = ex.Message; return false; }
                if (scanSnapshot.Value != null)
                {
                    error = "当前设置为只读快照，无法保存更改。";
                    return false;
                }
                if (!TryCommit(SettingsFile, candidate, ref _current, out error)) return false;
                lastCommitted = Clone(_current);
                return true;
            }
        }

        internal static bool TryCommit(string path, PluginSettings candidate, ref PluginSettings current, out string error)
        {
            try
            {
                if (candidate.Revision != null && !ReferenceEquals(candidate.Revision, current?.Revision))
                    throw new InvalidOperationException("设置已更新，请重新加载后再保存。");
                var next = Clone(candidate);
                Normalize(next);
                next.Revision = SettingsStore.Commit(path, next, current?.Revision);
                current = next;
                error = null;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        internal static void CheckExportPath(string fullPath)
        {
            // Use the active store, including isolated profiles, and protect the real
            // profile even during an isolated run. Same file names elsewhere are valid.
            string path = fullPath.TrimEnd(' ', '.');
            if (path.StartsWith(@"\\?\", StringComparison.Ordinal)) path = path.Substring(4);
            foreach (string store in new[] { SettingsFile, DefaultFile })
            {
                if (!string.Equals(Path.GetDirectoryName(path), Path.GetDirectoryName(store),
                    StringComparison.OrdinalIgnoreCase)) continue;
                string name = Path.GetFileName(path);
                if (string.Equals(path, store, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(path, store + ".lock", StringComparison.OrdinalIgnoreCase) ||
                    (name.StartsWith("settings-recovery-", StringComparison.OrdinalIgnoreCase) &&
                     name.EndsWith(".json", StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("请另选导出文件，不能覆盖当前设置或恢复副本。");
            }
        }

        internal static void WriteSettings(string path, PluginSettings settings)
        {
            var copy = Clone(settings);
            Normalize(copy);
            SettingsStore.WriteExport(path, SettingsStore.Encode(copy));
        }

        // Helper to convert hex to Word WdColor
        public static Microsoft.Office.Interop.Word.WdColor HexToWdColor(string hex)
        {
            if (string.IsNullOrEmpty(hex)) return Microsoft.Office.Interop.Word.WdColor.wdColorAutomatic;
            hex = hex.TrimStart('#');
            if (hex.Length != 6) return Microsoft.Office.Interop.Word.WdColor.wdColorAutomatic;

            try
            {
                int r = Convert.ToInt32(hex.Substring(0, 2), 16);
                int g = Convert.ToInt32(hex.Substring(2, 2), 16);
                int b = Convert.ToInt32(hex.Substring(4, 2), 16);

                // Word color is 0x00BBGGRR (BGR format)
                int colorRef = r | (g << 8) | (b << 16);
                return (Microsoft.Office.Interop.Word.WdColor)colorRef;
            }
            catch
            {
                return Microsoft.Office.Interop.Word.WdColor.wdColorAutomatic;
            }
        }

        // Helper to generate a faded background color (light pastel/macaron) from standard Hex Color
        public static Microsoft.Office.Interop.Word.WdColor GetFadedColor(string hex)
        {
            if (string.IsNullOrEmpty(hex)) return Microsoft.Office.Interop.Word.WdColor.wdColorAutomatic;
            hex = hex.TrimStart('#');
            if (hex.Length != 6) return Microsoft.Office.Interop.Word.WdColor.wdColorAutomatic;

            try
            {
                int r = Convert.ToInt32(hex.Substring(0, 2), 16);
                int g = Convert.ToInt32(hex.Substring(2, 2), 16);
                int b = Convert.ToInt32(hex.Substring(4, 2), 16);

                // Blend with white (e.g. 90% white, 10% base color) to get faded review pastel
                double factor = 0.90;
                int fadedR = (int)(r + (255 - r) * factor);
                int fadedG = (int)(g + (255 - g) * factor);
                int fadedB = (int)(b + (255 - b) * factor);

                int colorRef = fadedR | (fadedG << 8) | (fadedB << 16);
                return (Microsoft.Office.Interop.Word.WdColor)colorRef;
            }
            catch
            {
                return Microsoft.Office.Interop.Word.WdColor.wdColorAutomatic;
            }
        }
    }
}
