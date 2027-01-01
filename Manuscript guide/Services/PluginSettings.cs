using System;
using System.Collections.Generic;

using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    public class PluginSettings
    {
        internal SettingsStore Revision { get; set; }

        // 🔬 Subscript formatting
        public bool UseNativeSubscript { get; set; } = true;

        // 🛡️ Academic Safety & Advanced Typography Tuning
        public bool OpenPaneOnStartup { get; set; } = true;
        public bool CompactReview { get; set; }
        public bool AdvanceReview { get; set; }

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
}
