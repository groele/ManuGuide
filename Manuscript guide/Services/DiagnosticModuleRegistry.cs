using System;
using System.Collections.Generic;
using Manuscript_guide.Scanners;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    public sealed class DiagnosticModule
    {
        public DiagnosticModule(string moduleType, string displayName, string icon, Func<ISpecializedScanner> scannerFactory, bool includeInFullScan = true)
        {
            ModuleType = moduleType;
            DisplayName = displayName;
            Icon = icon;
            ScannerFactory = scannerFactory;
            IncludeInFullScan = includeInFullScan;
        }

        public string ModuleType { get; private set; }
        public string DisplayName { get; private set; }
        public string Icon { get; private set; }
        public bool IncludeInFullScan { get; private set; }

        private Func<ISpecializedScanner> ScannerFactory { get; set; }

        public ISpecializedScanner CreateScanner()
        {
            return ScannerFactory == null ? null : ScannerFactory();
        }
    }

    public static class DiagnosticModuleRegistry
    {
        private static readonly List<DiagnosticModule> Modules = new List<DiagnosticModule>
        {
            new DiagnosticModule("punc", "标点与格式", "✍️", () => new PunctuationScanner()),
            new DiagnosticModule("cap", "大小写规范", "🔠", () => new CapitalizationScanner()),
            new DiagnosticModule("dash", "横线与混排", "➖", () => new DashSpacingScanner()),
            new DiagnosticModule("data", "数值与单位", "🔢", () => new DataValueScanner()),
            new DiagnosticModule("ital", "变量斜体", "𝘹", () => new ItalicsScanner()),
            new DiagnosticModule("sub", "上下标", "₂", () => new SubscriptScanner()),
            new DiagnosticModule("word", "语病与措辞", "📝", () => new WordingGrammarScanner()),
            new DiagnosticModule("cleanup", "空格清理", "␣", () => new ManuscriptCleanupScanner()),
            new DiagnosticModule("consistency", "图表与交稿", "☑", () => new ManuscriptConsistencyScanner()),
            new DiagnosticModule("custom", "期刊规范", "Aa", () => new JournalScanner())
        };

        // This is a scan scope, never an extra scanner or a duplicate entry in a full scan.
        internal const string Science = "science";

        internal static bool IsScienceModule(string module) =>
            module == "data" || module == "sub" || module == "ital";

        internal static bool Includes(string scope, string module) =>
            scope == "all" || scope == module || (scope == Science && IsScienceModule(module));

        public static IEnumerable<DiagnosticModule> AllModules
        {
            get { return Modules; }
        }

        private static bool IsInFullScan(DiagnosticModule module) =>
            module.IncludeInFullScan && (module.ModuleType != "custom" ||
                JournalStandards.ActiveForScan(SettingsManager.Current)?.Rules.Exists(rule => rule.Enabled) == true);

        public static IEnumerable<DiagnosticModule> FullScanModules
        {
            get
            {
                foreach (DiagnosticModule module in Modules)
                {
                    if (IsInFullScan(module))
                    {
                        yield return module;
                    }
                }
            }
        }

        public static int FullScanModuleCount
        {
            get
            {
                int count = 0;
                foreach (DiagnosticModule module in Modules)
                {
                    if (IsInFullScan(module))
                    {
                        count++;
                    }
                }

                return count;
            }
        }

        public static DiagnosticModule Find(string moduleType)
        {
            foreach (DiagnosticModule module in Modules)
            {
                if (string.Equals(module.ModuleType, moduleType, StringComparison.OrdinalIgnoreCase))
                {
                    return module;
                }
            }

            return null;
        }

        public static ISpecializedScanner CreateScanner(string moduleType)
        {
            DiagnosticModule module = Find(moduleType);
            return module == null ? null : module.CreateScanner();
        }

        public static SnapshotFeatures GetRequiredSnapshotFeatures(string moduleType)
        {
            SnapshotFeatures features = SnapshotFeatures.StandardText;
            string scope = moduleType?.ToLowerInvariant();
            if (scope == "all" || scope == Science)
            {
                foreach (DiagnosticModule module in FullScanModules)
                {
                    if (Includes(scope, module.ModuleType))
                        features |= GetRequiredSnapshotFeatures(module.ModuleType);
                }
                return features;
            }

            switch ((moduleType ?? string.Empty).ToLowerInvariant())
            {
                case "custom":
                    return JournalStandards.ActiveForScan(SettingsManager.Current)?.Rules.Exists(rule => rule.Enabled && rule.Italic.HasValue) == true
                        ? features | SnapshotFeatures.Italics : features;
                case "ital":
                    foreach (var rule in DiagnosticRuleRegistry.GetRulesForModule("ital"))
                    {
                        if (SettingsManager.IsRuleEnabled("ital", rule.RuleId))
                            return features | SnapshotFeatures.Italics;
                    }
                    return features;
                case "sub":
                    if (SettingsManager.IsRuleEnabled("sub", "descriptive_subscript"))
                        return features | SnapshotFeatures.Italics | SnapshotFeatures.Subscripts;
                    if (SettingsManager.Current.UseNativeSubscript &&
                        SettingsManager.IsRuleEnabled("sub", "element_formula_subscript"))
                        return features | SnapshotFeatures.Subscripts;
                    return features;
                case "punc":
                    bool equationRulesEnabled =
                        SettingsManager.IsRuleEnabled("punc", "equation_spacing") ||
                        SettingsManager.IsRuleEnabled("punc", "equation_terminal_punctuation");
                    if (equationRulesEnabled && !ProtectedRangeService.IsFormulaProtectionEnabled())
                    {
                        features |= SnapshotFeatures.OMaths;
                    }
                    return features;
                default:
                    return features;
            }
        }

        public static string GetDisplayName(string moduleType)
        {
            if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase))
            {
                return "全部专项";
            }

            if (string.Equals(moduleType, Science, StringComparison.OrdinalIgnoreCase)) return "科学核对";

            if (string.Equals(moduleType, "keyword", StringComparison.OrdinalIgnoreCase))
            {
                return "关键词标记";
            }

            DiagnosticModule module = Find(moduleType);
            return module == null ? "未知模块" : module.DisplayName;
        }

        public static string GetIcon(string moduleType)
        {
            DiagnosticModule module = Find(moduleType);
            return module == null ? "⚙️" : module.Icon;
        }

        public static string GetFullScanDescription()
        {
            List<string> names = new List<string>();
            foreach (DiagnosticModule module in FullScanModules)
            {
                names.Add(module.DisplayName);
            }

            return "已启用 " + names.Count + " 个专项模块：" + string.Join("、", names) + "。";
        }
    }
}
