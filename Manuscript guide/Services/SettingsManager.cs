using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Linq;
using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    public class PluginSettings
    {
        internal SettingsStore Revision { get; set; }

        // 🔬 Subscript formatting
        public bool UseNativeSubscript { get; set; } = true;
        public bool EnableElementSubscriptConversion { get; set; } = true;

        // 🛡️ Academic Safety & Advanced Typography Tuning
        public bool UnifyGreekMu { get; set; } = true;
        public bool PreserveUserHighlights { get; set; } = true;
        public bool EquationPunctuation { get; set; } = true;
        public bool CrossRefCapitalization { get; set; } = true;
        public bool OpenPaneOnStartup { get; set; } = true;
        public bool CompactReview { get; set; }
        public bool AdvanceReview { get; set; }
        public bool AutoBackup { get; set; } = true;
        public bool VariableLock { get; set; } = true;
        public bool DetectExistingItalics { get; set; } = false;

        // ⚙️ Diagnosis Thresholds
        public int CasingRatioThreshold { get; set; } = 70; // 50% - 95%
        public int MaxAcronymLagCharacters { get; set; } = 1000;

        // ✍️ Whitelists
        public string WhitelistCasing { get; set; } = "";
        public string WhitelistAcronyms { get; set; } = "";

        // 🎨 Custom Colors
        public Dictionary<string, string> Colors { get; set; } = new Dictionary<string, string>()
        {
            { "punc", "#00E5E5" },
            { "cap",  "#3399FF" },
            { "dash", "#FF5C5C" },
            { "data", "#FF66FF" },
            { "ital", "#5CFF5C" },
            { "sub",  "#B84DFF" },
            { "word", "#33B2B2" },
            { "cleanup", "#8FD9CE" },
            { "consistency", "#FFD591" },
            { "custom", "#B6D7FF" },
            { "keyword", "#FFFF33" },
            { "protected", "#D0D7DE" }
        };

        public List<JournalStandard> JournalStandards { get; set; } = new List<JournalStandard>();
        public string ActiveJournalId { get; set; } = "";
        public ProfileMap FormattingProfiles { get; set; } = new ProfileMap(StringComparer.OrdinalIgnoreCase);

        // Per-rule enable switches. Key format: module.ruleId, e.g. punc.fullwidth_punctuation.
        public Dictionary<string, bool> EnabledRules { get; set; } = new Dictionary<string, bool>();
    }

    public static class SettingsManager
    {
        private static readonly string SettingsDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ManuscriptGuide"
        );
        private static readonly string DefaultFile = Path.Combine(SettingsDir, "settings.json");
        private static string SettingsFile => isolated?.PathName ?? DefaultFile;
        private static IsolatedFile isolated;

        // A separate settings store for isolated UI integration runs. Never read or
        // replace an existing profile, and restore the prior session even on failure.
        internal static IDisposable UseIsolatedFile(string path)
        {
            lock (_lock)
            {
                string full = Path.GetFullPath(path);
                if (isolated != null || scanSnapshot.Value != null || File.Exists(full) ||
                    string.Equals(full, DefaultFile, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("设置隔离需要一个新的文件路径。");
                isolated = new IsolatedFile(full, _current, lastCommitted);
                _current = lastCommitted = null;
                return isolated;
            }
        }

        private sealed class IsolatedFile : IDisposable
        {
            internal readonly string PathName;
            private readonly PluginSettings previous, committed;
            internal IsolatedFile(string path, PluginSettings previous, PluginSettings committed)
            {
                PathName = path;
                this.previous = previous;
                this.committed = committed;
            }
            public void Dispose()
            {
                lock (_lock)
                {
                    if (isolated != this) return;
                    _current = previous;
                    lastCommitted = committed;
                    isolated = null;
                }
            }
        }
        private static PluginSettings _current = null;
        private static PluginSettings lastCommitted;
        private static readonly object _lock = new object();
        private static readonly AsyncLocal<PluginSettings> scanSnapshot = new AsyncLocal<PluginSettings>();

        public static PluginSettings Current
        {
            get
            {
                if (scanSnapshot.Value != null)
                {
                    return scanSnapshot.Value;
                }

                lock (_lock)
                {
                    if (_current == null)
                    {
                        Load();
                    }
                    return _current;
                }
            }
        }

        internal static string LoadWarning
        {
            get { lock (_lock) return _current?.Revision?.Warning; }
        }

        public static void Load()
        {
            lock (_lock)
            {
                var fallback = lastCommitted == null ? new PluginSettings() : Clone(lastCommitted);
                Normalize(fallback);
                _current = SettingsStore.Load(SettingsFile, fallback);
                lastCommitted = Clone(_current);
            }
        }

        internal static PluginSettings ReadImport(string path, PluginSettings previous) =>
            ParseSettings(SettingsStore.ReadText(path, SettingsStore.Limit, "配置文件"), previous, true, true);

        // Full settings import replaces the journal collection when supplied. Warn about
        // existing notes that would be changed or lost, without silently merging by name.
        internal static int ChangedJournalSources(PluginSettings previous, PluginSettings imported)
        {
            var next = imported.JournalStandards.ToDictionary(j => j.Id, StringComparer.OrdinalIgnoreCase);
            return previous.JournalStandards.Count(j => j.HasProvenance &&
                (!next.TryGetValue(j.Id, out var other) || !j.SameProvenance(other)));
        }

        internal static Dictionary<string, object> ToStorage(PluginSettings settings)
        {
            var values = Fields.Values.ToDictionary(p => p.Name, p => p.GetValue(settings));
            values[nameof(PluginSettings.JournalStandards)] = settings.JournalStandards.Select(JournalFile.Definition).ToArray();
            return values;
        }

        private static readonly Dictionary<string, System.Reflection.PropertyInfo> Fields =
            typeof(PluginSettings).GetProperties().ToDictionary(p => p.Name, StringComparer.OrdinalIgnoreCase);

        internal static PluginSettings ParseSettings(string json, PluginSettings previous, bool checkFonts = true, bool importing = false)
        {
            if (string.IsNullOrWhiteSpace(json) || json.Length > SettingsStore.Limit ||
                !(new StrictJsonReader(json, "配置文件", 750000).Read() is Dictionary<string, object> keys) ||
                keys.Count == 0)
                throw new InvalidDataException("请选择有效的 ManuCheck 设置文件。");
            var settings = new PluginSettings { Revision = previous.Revision };
            foreach (var field in keys)
            {
                if (!Fields.TryGetValue(field.Key, out var property))
                    throw new InvalidDataException("配置文件包含不支持的设置项。");
                object value = field.Value;
                switch (property.Name)
                {
                    case nameof(PluginSettings.Colors):
                        settings.Colors = ReadMap<string>(value, "标记颜色");
                        break;
                    case nameof(PluginSettings.EnabledRules):
                        settings.EnabledRules = ReadMap<bool>(value, "规则开关");
                        break;
                    case nameof(PluginSettings.FormattingProfiles):
                        settings.FormattingProfiles = FormattingProfiles.Parse(value, checkFonts);
                        break;
                    case nameof(PluginSettings.JournalStandards):
                        if (!(value is IList<object> journals) || journals.Count > 100)
                            throw new InvalidDataException("期刊列表格式无效。");
                        foreach (var journal in journals)
                        {
                            var parsed = JournalFile.ReadDefinition(journal, checkFonts);
                            if (importing) parsed.ClearRepairPermissions();
                            settings.JournalStandards.Add(parsed);
                        }
                        break;
                    default:
                        // Permit only actual primitive values. A numeric string, null or object must never
                        // be coerced into a switch, threshold, whitelist or identifier.
                        if (!(value is bool || value is int || value is string) || value.GetType() != property.PropertyType)
                            throw new InvalidDataException("设置项的数据类型无效。");
                        property.SetValue(settings, value);
                        break;
                }
            }
            if (!keys.ContainsKey(nameof(PluginSettings.FormattingProfiles)))
                settings.FormattingProfiles = FormattingProfiles.Copy(previous.FormattingProfiles);
            if (!keys.ContainsKey(nameof(PluginSettings.JournalStandards)))
            {
                settings.JournalStandards = JournalStandards.Copy(previous.JournalStandards);
                if (!keys.ContainsKey(nameof(PluginSettings.ActiveJournalId))) settings.ActiveJournalId = previous.ActiveJournalId;
            }
            if (!keys.ContainsKey(nameof(PluginSettings.OpenPaneOnStartup))) settings.OpenPaneOnStartup = previous.OpenPaneOnStartup;
            if (!keys.ContainsKey(nameof(PluginSettings.CompactReview))) settings.CompactReview = previous.CompactReview;
            if (!keys.ContainsKey(nameof(PluginSettings.AdvanceReview))) settings.AdvanceReview = previous.AdvanceReview;
            Normalize(settings);
            return settings;
        }

        private static Dictionary<string, T> ReadMap<T>(object value, string label)
        {
            if (!(value is Dictionary<string, object> fields)) throw new InvalidDataException(label + "列表格式无效。");
            var result = new Dictionary<string, T>();
            foreach (var pair in fields)
            {
                if (!(pair.Value is T typed)) throw new InvalidDataException(label + "格式无效。");
                result.Add(pair.Key, typed);
            }
            return result;
        }

        private static void Normalize(PluginSettings settings)
        {
            if (settings.CasingRatioThreshold < 50 || settings.CasingRatioThreshold > 95 ||
                settings.MaxAcronymLagCharacters < 0)
                throw new InvalidDataException("大小写比例应为 50–95%，缩写间隔不得为负数。");
            if (settings.WhitelistCasing == null || settings.WhitelistAcronyms == null)
                throw new InvalidDataException("白名单应为文本。");
            JournalStandards.ValidateAll(settings, false);
            foreach (var entry in settings.FormattingProfiles)
            {
                if (FormattingProfiles.Name(entry.Key) != entry.Key) throw new InvalidDataException("排版方案名称无效。");
                FormattingProfiles.Read(settings.FormattingProfiles, entry.Key, false);
            }
            ClearLegacySampleWhitelists(settings);
            EnsureColorDefaults(settings);
            EnsureRuleDefaults(settings);
            ValidateKeys(settings.Colors.Keys);
            ValidateKeys(settings.EnabledRules.Keys);
            foreach (string value in settings.Colors.Values)
            {
                string hex = value?.StartsWith("#", StringComparison.Ordinal) == true ? value.Substring(1) : value;
                if (hex == null || hex.Length != 6 || !hex.All(Uri.IsHexDigit))
                    throw new InvalidDataException("标记颜色应为六位十六进制色值，例如 #00E5E5。");
            }
            // Keep the old fields consistent on every load/import/commit, including headless scans.
            var rules = settings.EnabledRules;
            settings.PreserveUserHighlights = rules["global.preserve_user_highlights"];
            settings.AutoBackup = rules["global.auto_backup_before_bulk_fix"];
            settings.UnifyGreekMu = rules["punc.greek_mu_encoding"];
            settings.EquationPunctuation = rules["punc.equation_spacing"] || rules["punc.equation_terminal_punctuation"];
            settings.CrossRefCapitalization = rules["cap.crossref_capitalization"];
            settings.VariableLock = rules["cap.physical_variable_casing_lock"];
            settings.DetectExistingItalics = rules["ital.existing_italics_review"];
            settings.EnableElementSubscriptConversion = rules["sub.element_formula_subscript"];
        }

        private static void ValidateKeys(IEnumerable<string> keys)
        {
            var distinct = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string key in keys)
                if (string.IsNullOrWhiteSpace(key) || key.Any(char.IsControl) || !distinct.Add(key) ||
                    string.Equals(key, "__type", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("配置字段名称无效或重复。");
        }

        private static void ClearLegacySampleWhitelists(PluginSettings settings)
        {
            if (settings.WhitelistCasing == "GaAs, SrTiO3, LaTeX, iPhone, macOS, raman")
            {
                settings.WhitelistCasing = "";
            }

            if (settings.WhitelistAcronyms == "DNA, RNA, MOSFET, STEM, TEM, AFM")
            {
                settings.WhitelistAcronyms = "";
            }
        }

        private static void EnsureColorDefaults(PluginSettings settings)
        {
            var defaults = new PluginSettings().Colors;
            if (settings.Colors == null)
            {
                settings.Colors = new Dictionary<string, string>(defaults);
                return;
            }

            foreach (var color in defaults)
            {
                if (!settings.Colors.ContainsKey(color.Key))
                {
                    settings.Colors[color.Key] = color.Value;
                }
            }
        }

        private static void EnsureRuleDefaults(PluginSettings settings)
        {
            if (settings.EnabledRules == null)
            {
                settings.EnabledRules = new Dictionary<string, bool>();
            }

            foreach (DiagnosticRuleDefinition rule in DiagnosticRuleRegistry.AllRules)
            {
                if (!settings.EnabledRules.ContainsKey(rule.Key))
                {
                    settings.EnabledRules[rule.Key] = GetLegacyRuleDefault(settings, rule);
                }
            }

        }

        private static bool GetLegacyRuleDefault(PluginSettings settings, DiagnosticRuleDefinition rule)
        {
            switch (rule.Key)
            {
                case "global.filter_references_and_citations":
                case "global.skip_latex_formula_regions":
                    return true;
                case "global.mark_skipped_formula_regions":
                    return false;
                case "global.preserve_user_highlights":
                    return settings.PreserveUserHighlights;
                case "global.auto_backup_before_bulk_fix":
                    return settings.AutoBackup;
                case "punc.greek_mu_encoding":
                    return settings.UnifyGreekMu;
                case "punc.equation_spacing":
                case "punc.equation_terminal_punctuation":
                    return settings.EquationPunctuation;
                case "cap.crossref_capitalization":
                    return settings.CrossRefCapitalization;
                case "cap.physical_variable_casing_lock":
                    return settings.VariableLock;
                case "ital.existing_italics_review":
                    return settings.DetectExistingItalics;
                case "sub.element_formula_subscript":
                    return settings.EnableElementSubscriptConversion;
                default:
                    return rule.DefaultEnabled;
            }
        }

        public static bool IsRuleEnabled(string moduleType, string ruleId)
        {
            string key = moduleType + "." + ruleId;
            PluginSettings settings = Current;

            if (settings.EnabledRules != null && settings.EnabledRules.TryGetValue(key, out bool enabled))
            {
                return enabled;
            }

            // Only normalization populates defaults. Reads must not change a committed
            // revision or race a background scan enumerating its dictionary.
            return DiagnosticRuleRegistry.Find(moduleType, ruleId)?.DefaultEnabled ?? true;
        }

        public static PluginSettings CreateReadSnapshot()
        {
            if (scanSnapshot.Value != null) return Clone(scanSnapshot.Value);
            lock (_lock)
            {
                if (_current == null)
                {
                    Load();
                }

                return Clone(_current);
            }
        }

        public static IDisposable UseReadSnapshot(PluginSettings snapshot)
        {
            PluginSettings previous = scanSnapshot.Value;
            scanSnapshot.Value = snapshot;
            return new SettingsSnapshotScope(previous);
        }

        private static PluginSettings Clone(PluginSettings source)
        {
            return new PluginSettings
            {
                Revision = source.Revision,
                JournalStandards = JournalStandards.Copy(source.JournalStandards),
                ActiveJournalId = source.ActiveJournalId,
                FormattingProfiles = FormattingProfiles.Copy(source.FormattingProfiles),
                UseNativeSubscript = source.UseNativeSubscript,
                EnableElementSubscriptConversion = source.EnableElementSubscriptConversion,
                UnifyGreekMu = source.UnifyGreekMu,
                PreserveUserHighlights = source.PreserveUserHighlights,
                EquationPunctuation = source.EquationPunctuation,
                CrossRefCapitalization = source.CrossRefCapitalization,
                OpenPaneOnStartup = source.OpenPaneOnStartup,
                CompactReview = source.CompactReview,
                AdvanceReview = source.AdvanceReview,
                AutoBackup = source.AutoBackup,
                VariableLock = source.VariableLock,
                DetectExistingItalics = source.DetectExistingItalics,
                CasingRatioThreshold = source.CasingRatioThreshold,
                MaxAcronymLagCharacters = source.MaxAcronymLagCharacters,
                WhitelistCasing = source.WhitelistCasing,
                WhitelistAcronyms = source.WhitelistAcronyms,
                Colors = source.Colors == null
                    ? new Dictionary<string, string>()
                    : new Dictionary<string, string>(source.Colors),
                EnabledRules = source.EnabledRules == null
                    ? new Dictionary<string, bool>()
                    : new Dictionary<string, bool>(source.EnabledRules)
            };
        }

        private sealed class SettingsSnapshotScope : IDisposable
        {
            private readonly PluginSettings previous;
            private bool disposed;

            public SettingsSnapshotScope(PluginSettings previousSnapshot)
            {
                previous = previousSnapshot;
            }

            public void Dispose()
            {
                if (disposed)
                {
                    return;
                }

                scanSnapshot.Value = previous;
                disposed = true;
            }
        }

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
