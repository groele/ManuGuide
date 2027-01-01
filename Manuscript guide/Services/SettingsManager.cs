using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    public static partial class SettingsManager
    {
        private static readonly string SettingsDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ManuscriptGuide"
        );

        private static readonly string DefaultFile = Path.Combine(SettingsDir, "settings-v4.json");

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
        }

        private static void ValidateKeys(IEnumerable<string> keys)
        {
            var distinct = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string key in keys)
                if (string.IsNullOrWhiteSpace(key) || key.Any(char.IsControl) || !distinct.Add(key) ||
                    string.Equals(key, "__type", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("配置字段名称无效或重复。");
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
                    settings.EnabledRules[rule.Key] = rule.DefaultEnabled;
                }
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
                OpenPaneOnStartup = source.OpenPaneOnStartup,
                CompactReview = source.CompactReview,
                AdvanceReview = source.AdvanceReview,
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
    }
}
