using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    public sealed class JournalRule
    {
        public string Id { get; set; } = Guid.NewGuid().ToString("N");
        public string Category { get; set; } = "";
        public string Source { get; set; } = "";
        public string Replacement { get; set; } = "";
        public string Note { get; set; } = "";
        public bool Enabled { get; set; } = true;
        public bool MatchCase { get; set; } = true;
        public bool WholeWord { get; set; }
        public bool AllowFix { get; set; }
        public bool? Italic { get; set; }
        internal int ScriptLine { get; set; }
        internal JournalRule Copy() => (JournalRule)MemberwiseClone();
    }
}
