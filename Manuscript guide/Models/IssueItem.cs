using System;
using System.ComponentModel;
using System.Runtime.InteropServices;

namespace Manuscript_guide.Models
{
    /// <summary>
    /// Represents a single diagnostic issue found in the Word document.
    /// Implements INotifyPropertyChanged so that UI card states (Normal vs Corrected)
    /// can be toggled via data binding inside ItemsControl DataTemplates.
    /// </summary>
    public class IssueItem : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;

        private bool _isFixed = false;
        private bool _isIgnored = false;
        private bool _hasBatchConflict;

        public bool IsExplanationOpen { get; set; }
        // Refreshed on the Word dispatcher for every review, including cache hits.
        public bool IsHeading { get; internal set; }
        internal bool TitleUnknown { get; set; }

        public bool HasBatchConflict
        {
            get => _hasBatchConflict;
            internal set
            {
                if (_hasBatchConflict == value) return;
                _hasBatchConflict = value;
                OnPropertyChanged(nameof(HasBatchConflict));
            }
        }

        public string IssueId { get; set; }
        public string Type { get; set; }        // e.g., "punc", "cap", "dash", "data", "ital", "sub", "word"
        public string Subtype { get; set; }     // e.g., "UndefinedAcronym", "CasingInconsistency"
        public string RuleId { get; set; }      // Stable rule id, e.g., "sub.element_formula_subscript"
        public string RuleTitle { get; set; }   // User-facing rule name
        public string MatchReason { get; set; } // Short explanation of why the rule matched
        public int Start { get; set; }          // Character index start in Word range
        public int End { get; set; }            // Character index end in Word range
        public string OriginalText { get; set; }
        // Only the presentation layer uses visible whitespace. Word always gets the original characters.
        public string ReviewOriginal => ShowSpacing(OriginalText);

        // Match the two whole-word token families consumed by CapitalizationScanner.
        // Never derive an exception from descriptions, suggestions or a full definition.
        internal bool TryGetExclusion(out string word, out bool acronym)
        {
            word = OriginalText;
            acronym = RuleId == "cap.acronym_definition" &&
                (Subtype == "UndefinedAcronym" || Subtype == "DefinitionLag");
            bool casing = RuleId == "cap.casing_consistency" && Subtype == "CasingInconsistency";
            if (Type != "cap" || IsFixed || IsIgnored || (!acronym && !casing) ||
                string.IsNullOrEmpty(word) || Start < 0 || End <= Start || End - Start != word.Length ||
                word.Length < (acronym ? 2 : 3) || word.Length > (acronym ? 6 : 20)) return false;
            foreach (char c in word)
            {
                if (c >= 'A' && c <= 'Z') continue;
                if (acronym || c < 'a' || c > 'z') return false;
            }
            return true;
        }

        // Review-only suggestions may enter an explicit, unchecked batch.
        // A diagnostic description or an acronym expansion is never replacement text.
        public bool CanConfirmInBatch
        {
            get
            {
                if (CanAutoFix || IsFixed || IsIgnored || Start < 0 || End <= Start ||
                    string.IsNullOrEmpty(OriginalText) || OriginalText.Length != End - Start ||
                    string.IsNullOrEmpty(RecommendFix) || OriginalText.Length > 512 || RecommendFix.Length > 512)
                    return false;
                switch (RuleId)
                {
                    case "cap.casing_consistency":
                        if (!TryGetExclusion(out _, out _) || OriginalText == RecommendFix ||
                            !string.Equals(OriginalText, RecommendFix, StringComparison.OrdinalIgnoreCase)) return false;
                        foreach (char c in RecommendFix)
                            if (!(c >= 'a' && c <= 'z' || c >= 'A' && c <= 'Z')) return false;
                        return true;
                    case "dash.academic_hyphen_endash":
                        return Type == "dash" && Subtype == "HyphenToEnDash" && OriginalText.Contains("-") &&
                            RecommendFix == OriginalText.Replace("-", "–");
                    case "ital.variable_italic":
                        return Type == "ital" && Subtype == "VariableItalic" && OriginalText.Length == 1 &&
                            char.IsLetter(OriginalText[0]) && OriginalText == RecommendFix;
                    case "word.data_plural_agreement":
                        if (Type != "word" || Subtype != "DataPluralAgreement") return false;
                        int space = OriginalText.LastIndexOf(' ');
                        if (space < 0) return false;
                        string prefix = OriginalText.Substring(0, space);
                        if (!prefix.Equals("data", StringComparison.OrdinalIgnoreCase) &&
                            !prefix.Equals("the data", StringComparison.OrdinalIgnoreCase)) return false;
                        switch (OriginalText.Substring(space + 1).ToLowerInvariant())
                        {
                            case "is": return RecommendFix == prefix + " are";
                            case "has": return RecommendFix == prefix + " have";
                            case "was": return RecommendFix == prefix + " were";
                            default: return false;
                        }
                    default: return false;
                }
            }
        }

        public string ExclusionLabel => TryGetExclusion(out _, out bool acronym)
            ? (acronym ? "加入缩写排除词…" : "加入大小写排除词…") : "";
        public System.Windows.Visibility ExclusionVisibility => TryGetExclusion(out _, out _)
            ? System.Windows.Visibility.Visible : System.Windows.Visibility.Collapsed;

        internal string ShowSpacing(string value, bool includeContext = true)
        {
            if (Type != "cleanup" || value == null) return value;
            // A replacement may use a single anchor letter. Give it word context
            // in the comparison without widening the editable Word range.
            if (includeContext && (Subtype == "repeated_spaces" || Subtype == "before_punctuation") &&
                !string.IsNullOrEmpty(Context) && !string.IsNullOrEmpty(OriginalText))
            {
                string marker = "【" + OriginalText + "】";
                int index = Context.IndexOf(marker, StringComparison.Ordinal);
                if (index >= 0)
                {
                    int start = index, end = index + marker.Length, stop = end;
                    while (start > 0 && index - start < 10 && char.IsLetterOrDigit(Context[start - 1])) start--;
                    if (Subtype == "repeated_spaces")
                        while (stop < Context.Length && stop - end < 10 && char.IsLetterOrDigit(Context[stop])) stop++;
                    value = Context.Substring(start, index - start) + value + Context.Substring(end, stop - end);
                }
            }
            return value.Replace(" ", "·").Replace("\u00A0", "⍽");
        }
        public string RecommendFix { get; set; }
        public string Desc { get; set; }        // Diagnostic details
        public string Context { get; set; }     // Context snippet around the issue
        public bool? JournalItalic { get; set; }
        public bool IsJournalNote => Type == "custom" && string.IsNullOrEmpty(RecommendFix);
        internal bool JournalConflict { get; set; }
        internal string JournalRuleStamp { get; set; }
        public string TargetMark { get; set; }  // Highlight element identifier
        public bool CanAutoFix { get; set; } = true;
        public string AutoFixReason { get; set; }

        /// <summary>
        /// Whether this issue has been accepted and corrected.
        /// Drives the Visibility of the success card via binding.
        /// </summary>
        public bool IsFixed
        {
            get => _isFixed;
            set
            {
                if (_isFixed != value)
                {
                    _isFixed = value;
                    OnPropertyChanged(nameof(IsFixed));
                    OnPropertyChanged(nameof(ExclusionLabel));
                    OnPropertyChanged(nameof(ExclusionVisibility));
                    OnPropertyChanged(nameof(NormalStateVisibility));
                    OnPropertyChanged(nameof(CorrectedStateVisibility));
                    OnPropertyChanged(nameof(CardVisibility));
                }
            }
        }

        /// <summary>
        /// Whether this issue has been dismissed/ignored.
        /// </summary>
        public bool IsIgnored
        {
            get => _isIgnored;
            set
            {
                if (_isIgnored != value)
                {
                    _isIgnored = value;
                    OnPropertyChanged(nameof(IsIgnored));
                    OnPropertyChanged(nameof(ExclusionLabel));
                    OnPropertyChanged(nameof(ExclusionVisibility));
                    OnPropertyChanged(nameof(CardVisibility));
                }
            }
        }

        // Computed visibility properties for XAML binding
        public System.Windows.Visibility NormalStateVisibility
            => (_isFixed) ? System.Windows.Visibility.Collapsed : System.Windows.Visibility.Visible;

        public System.Windows.Visibility CorrectedStateVisibility
            => (_isFixed) ? System.Windows.Visibility.Visible : System.Windows.Visibility.Collapsed;

        public System.Windows.Visibility CardVisibility
            => (_isIgnored) ? System.Windows.Visibility.Collapsed : System.Windows.Visibility.Visible;

        public IssueItem()
        {
            IssueId = Guid.NewGuid().ToString();
        }

        protected void OnPropertyChanged(string name)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }
    }
}
