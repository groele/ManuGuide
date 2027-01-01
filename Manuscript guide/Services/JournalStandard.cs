using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    public sealed class JournalStandard
    {
        public string Id { get; set; } = Guid.NewGuid().ToString("N");
        public string Name { get; set; } = "";
        public List<JournalRule> Rules { get; set; } = new List<JournalRule>();
        public ProfileMap Formats { get; set; } = new ProfileMap(StringComparer.OrdinalIgnoreCase);
        public string RuleScript { get; set; } = "";
        public bool ScriptEnabled { get; set; }
        public bool ScriptAllowFix { get; set; }

        // User-maintained notes travel with a standard, never with manuscript findings.
        // All values are inert, including URLs. Scan identity depends on the rules alone.
        internal string GuidelineSource { get; set; } = "";
        internal string GuidelineRevision { get; set; } = "";
        internal string ReviewedOn { get; set; } = "";
        internal bool HasProvenance => GuidelineSource != "" || GuidelineRevision != "" || ReviewedOn != "";

        internal bool SameProvenance(JournalStandard other) => other != null &&
            GuidelineSource == other.GuidelineSource && GuidelineRevision == other.GuidelineRevision &&
            ReviewedOn == other.ReviewedOn;

        // The source is the only authoritative representation. Generated rows
        // never become editable records or leak into the exchange format.
        private sealed class Program
        {
            internal readonly string Source;
            internal readonly bool AllowFix;
            internal readonly List<JournalRule> Generated;
            internal readonly SubmissionPolicy Policy;
            internal Program(string source, bool allowFix)
            {
                Source = source;
                AllowFix = allowFix;
                Generated = JournalScriptCompiler.CompilePlan(source, allowFix, out Policy);
                if (Generated.Count == 0 && Policy.Entries.Count == 0) throw new InvalidDataException("请至少写一条规则或投稿要求，再启用脚本。");
            }
        }

        private readonly object gate = new object();
        private volatile Program program;
        private JournalStandard view;

        internal JournalStandard Copy() => new JournalStandard
        {
            Id = Id, Name = Name, Rules = Rules?.Select(x => x?.Copy()).ToList(),
            Formats = Formats == null ? null : FormattingProfiles.Copy(Formats),
            RuleScript = RuleScript, ScriptEnabled = ScriptEnabled, ScriptAllowFix = ScriptAllowFix,
            GuidelineSource = GuidelineSource, GuidelineRevision = GuidelineRevision, ReviewedOn = ReviewedOn,
            program = this.program
        };

        // Import and revision recovery never inherit permission to change a manuscript.
        // Apply this only to detached objects, never the user's existing local settings.
        internal void ClearRepairPermissions()
        {
            ScriptAllowFix = false;
            foreach (var rule in Rules) rule.AllowFix = false;
        }

        internal SubmissionPolicy PolicyForSubmission()
        {
            if (!ScriptEnabled) return new SubmissionPolicy();
            lock (gate)
            {
                ForScan();
                return program.Policy;
            }
        }

        internal JournalStandard ForScan()
        {
            if (!ScriptEnabled) return this;
            lock (gate)
            {
                if (program == null || program.Source != RuleScript || program.AllowFix != ScriptAllowFix)
                {
                    program = new Program(RuleScript, ScriptAllowFix);
                    view = null;
                }
                int count = Rules.Count + program.Generated.Count;
                if (count > JournalStandards.RuleLimit)
                    throw new InvalidDataException($"手工规则与脚本共 {count} 条，最多 {JournalStandards.RuleLimit} 条。");
                // Retain the conflict graph across probes. A manual rule can
                // be replaced, removed or reordered during an editor session.
                bool reuse = view != null && view.Id == Id && view.Name == Name && view.Rules.Count == count;
                for (int i = 0; reuse && i < Rules.Count; ++i)
                    reuse = ReferenceEquals(view.Rules[i], Rules[i]);
                if (reuse) return view;
                var rows = new List<JournalRule>(count);
                rows.AddRange(Rules);
                foreach (var rule in program.Generated) rows.Add(rule.Copy());
                return view = new JournalStandard { Id = Id, Name = Name, Rules = rows, Formats = Formats };
            }
        }
    }
}
