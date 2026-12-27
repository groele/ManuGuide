using System;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    // The same immutable text and settings underlie the text and font batches.
    // Match only when a potentially conflicting diagnostic is actually offered.
    internal sealed class JournalPrecedence
    {
        private const byte Italic = 1, Upright = 2, Wording = 4, InsidePhrase = 8;
        private readonly string text;
        private readonly Lazy<byte[]> positions;
        private readonly bool hasStyles, hasWording;

        private JournalPrecedence(DocumentSnapshot snapshot, PluginSettings settings,
            CancellationToken token, bool styles, bool wording)
        {
            text = snapshot.FullText;
            hasStyles = styles;
            hasWording = wording;
            positions = new Lazy<byte[]>(() => Build(snapshot, settings, token),
                LazyThreadSafetyMode.ExecutionAndPublication);
        }

        internal static JournalPrecedence Create(DocumentSnapshot snapshot, PluginSettings settings, CancellationToken token)
        {
            var journal = JournalStandards.ActiveForScan(settings);
            if (journal?.Rules == null || string.IsNullOrEmpty(snapshot?.FullText)) return null;
            bool styles = false, wording = false;
            foreach (var rule in journal.Rules)
            {
                if (rule?.Enabled != true) continue;
                styles |= rule.Italic.HasValue;
                wording |= !string.IsNullOrWhiteSpace(rule.Replacement);
                if (styles && wording) break;
            }
            return styles || wording ? new JournalPrecedence(snapshot, settings, token, styles, wording) : null;
        }

        private static byte[] Build(DocumentSnapshot snapshot, PluginSettings settings, CancellationToken token)
        {
            // One byte per text position, allocated only after the first match.
            // No hit list grows with the number of overlapping journal rules.
            byte[] mask = null;
            foreach (var match in JournalScanner.PrecedenceCandidates(snapshot.FullText,
                snapshot.ScannableRanges, settings, token))
            {
                var rule = match.Rule;
                byte flags = rule.Italic.HasValue ? (rule.Italic.Value ? Italic : Upright) : (byte)0;
                if (!string.IsNullOrWhiteSpace(rule.Replacement)) flags |= Wording;
                if (flags == 0) continue;
                if (mask == null) mask = new byte[snapshot.FullText.Length];
                mask[match.Start] |= flags;
                if ((flags & Wording) != 0) flags |= InsidePhrase;
                for (int i = match.Start + 1; i < match.End; ++i) mask[i] |= flags;
            }
            return mask;
        }

        internal bool Conflicts(string module, string subtype, string ruleKey, int start, int end, string replacement)
        {
            if (module == "custom" || start < 0 || end <= start || end > text.Length) return false;
            if (module == "ital")
            {
                if (!hasStyles) return false;
                byte conflict;
                if (subtype == "LatinUpright" || subtype == "MathFunctionUpright") conflict = Italic;
                else if (subtype == "VariableItalic") conflict = Upright;
                else return false; // Explicit manual review still lists existing italics.
                var styles = positions.Value;
                if (styles != null)
                    for (int i = start; i < end; ++i)
                        if ((styles[i] & conflict) != 0) return true;
                return false;
            }

            // Only suppress actual automatic text edits. Notes and independent
            // checks that merely include the journal phrase as context survive.
            if (!hasWording || string.IsNullOrEmpty(replacement) || end - start > 512 || replacement.Length > 512 ||
                DiagnosticRuleRegistry.FindByKey(ruleKey)?.AutoFixPolicy != AutoFixPolicy.Safe) return false;
            var mask = positions.Value;
            if (mask == null) return false;
            int length = end - start;
            if (length == replacement.Length)
            {
                for (int i = start; i < end; ++i)
                    if (text[i] != replacement[i - start] && (mask[i] & Wording) != 0) return true;
                return false;
            }

            // Mirror the unchanged prefix/suffix preserved by CorrectionTracker.
            int prefix = 0, tail = 0, limit = Math.Min(length, replacement.Length);
            while (prefix < limit && text[start + prefix] == replacement[prefix]) ++prefix;
            while (prefix + tail < limit && text[end - 1 - tail] == replacement[replacement.Length - 1 - tail]) ++tail;
            int left = start + prefix, right = end - tail;
            for (int i = left; i < right; ++i)
                if ((mask[i] & Wording) != 0) return true;
            if (left != right) return false;
            if (left < mask.Length && (mask[left] & InsidePhrase) != 0) return true;
            // Appending a separator outside a prescribed word is independent.
            // Extending its spelling (Fig -> Figure) is not.
            return (left > start && (mask[left - 1] & Wording) != 0 && char.IsLetterOrDigit(replacement[prefix])) ||
                (left < end && (mask[left] & Wording) != 0 && char.IsLetterOrDigit(replacement[replacement.Length - tail - 1]));
        }
    }
}
