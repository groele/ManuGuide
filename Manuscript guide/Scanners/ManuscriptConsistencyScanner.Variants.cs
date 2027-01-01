using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Manuscript_guide.Services;


namespace Manuscript_guide.Scanners
{
    public sealed partial class ManuscriptConsistencyScanner
    {
        private const int MaxVariantReportsPerFamily = 50;

        private static readonly Regex FigureStyleRegex = new Regex(
            @"(?<![A-Za-z0-9_])(?<label>Figures?|Figs?\.?)[ \t\u00A0\u202F]+S?[1-9][0-9]{0,2}(?![A-Za-z0-9_]|[.．][0-9])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex UnitVariantRegex = new Regex(
            @"(?<![A-Za-z0-9_])(?:\d+(?:\.\d+)?)(?<sp>[ \t\u00A0\u202F]?)(?<unit>mL|ml|μL|µL|uL|ul|nL|nl|dL|dl|hours|hour|hrs|hr|h|minutes|minute|mins|min|secs|sec|s|wt\.?\s*%|vol\.?\s*%|r/min|RPM|rpm)(?![A-Za-z0-9_/])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private sealed class SpellingInfo
        {
            public readonly bool IsUs;
            public readonly string Counterpart;
            public SpellingInfo(bool isUs, string counterpart)
            {
                IsUs = isUs;
                Counterpart = counterpart;
            }
        }

        private static readonly Dictionary<string, SpellingInfo> SpellingPairs = BuildSpellingPairs();

        private static Dictionary<string, SpellingInfo> BuildSpellingPairs()
        {
            var dict = new Dictionary<string, SpellingInfo>(StringComparer.Ordinal);
            string[,] pairs =
            {
                { "analyze", "analyse" }, { "analyzed", "analysed" }, { "analyzing", "analysing" },
                { "characterize", "characterise" }, { "characterized", "characterised" }, { "characterization", "characterisation" },
                { "optimize", "optimise" }, { "optimized", "optimised" }, { "optimization", "optimisation" },
                { "synthesize", "synthesise" }, { "synthesized", "synthesised" },
                { "utilize", "utilise" }, { "utilized", "utilised" },
                { "normalize", "normalise" }, { "normalized", "normalised" },
                { "stabilize", "stabilise" }, { "stabilized", "stabilised" },
                { "catalyze", "catalyse" }, { "catalyzed", "catalysed" },
                { "crystallize", "crystallise" }, { "crystallized", "crystallised" },
                { "vaporize", "vaporise" },
                { "oxidize", "oxidise" }, { "oxidized", "oxidised" },
                { "polymerize", "polymerise" }, { "polymerized", "polymerised" },
                { "homogenize", "homogenise" },
                { "behavior", "behaviour" },
                { "color", "colour" },
                { "favor", "favour" }, { "favorable", "favourable" },
                { "vapor", "vapour" },
                { "neighbor", "neighbour" }, { "neighboring", "neighbouring" },
                { "center", "centre" }, { "centered", "centred" },
                { "fiber", "fibre" },
                { "meter", "metre" }, { "micrometer", "micrometre" }, { "nanometer", "nanometre" }, { "millimeter", "millimetre" },
                { "liter", "litre" },
                { "modeling", "modelling" },
                { "labeled", "labelled" }, { "labeling", "labelling" },
                { "canceled", "cancelled" },
                { "gray", "grey" },
                { "aging", "ageing" },
                { "aluminum", "aluminium" },
                { "sulfur", "sulphur" }, { "sulfate", "sulphate" }, { "sulfide", "sulphide" }, { "sulfuric", "sulphuric" },
                { "artifact", "artefact" },
                { "analog", "analogue" },
                { "catalog", "catalogue" },
                { "defense", "defence" }
            };
            for (int i = 0; i < pairs.GetLength(0); i++)
            {
                string us = pairs[i, 0];
                string uk = pairs[i, 1];
                dict[us] = new SpellingInfo(true, uk);
                dict[uk] = new SpellingInfo(false, us);
            }
            return dict;
        }

        private static bool IsSentenceInitial(string text, int index)
        {
            int pos = index - 1;
            while (pos >= 0 && IsSpace(text[pos])) pos--;
            if (pos < 0) return true;
            char c = text[pos];
            return Array.IndexOf(LineEnds, c) >= 0 || c == '.' || c == '?' || c == '!' || c == '。' || c == '？' || c == '！' || c == '\f' || c == '\a';
        }

        private static void CheckFigureLabelConsistency(string text, Action<string, Marker, string> report)
        {
            var singular = new Dictionary<string, List<Marker>>(StringComparer.Ordinal);
            var plural = new Dictionary<string, List<Marker>>(StringComparer.Ordinal);
            var singularOrder = new List<string>();
            var pluralOrder = new List<string>();

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end - start < 5) continue;

                for (var match = FigureStyleRegex.Match(text, start, end - start); match.Success; match = match.NextMatch())
                {
                    DocumentScanContext.CheckCancellation();
                    if (IsCaption(text, match, false)) continue;

                    var labelGroup = match.Groups["label"];
                    string label = labelGroup.Value;
                    bool isPlural = label.StartsWith("Figs", StringComparison.Ordinal) || label.StartsWith("Figures", StringComparison.Ordinal);
                    bool sentenceStart = IsSentenceInitial(text, labelGroup.Index);
                    if (sentenceStart && (label == "Figure" || label == "Figures")) continue;

                    var bucket = isPlural ? plural : singular;
                    var order = isPlural ? pluralOrder : singularOrder;
                    if (!bucket.TryGetValue(label, out var list))
                    {
                        list = new List<Marker>();
                        bucket[label] = list;
                        order.Add(label);
                    }
                    list.Add(new Marker { Start = labelGroup.Index, Length = labelGroup.Length });
                }
            }

            ReportMajorityMismatch("figure_label_consistency", singular, singularOrder, report,
                (pref, prefCount, varName, varCount) =>
                    $"全文句中同时使用了 “{pref}”({prefCount} 处) 与 “{varName}”({varCount} 处)，建议统一图表引用格式。");
            ReportMajorityMismatch("figure_label_consistency", plural, pluralOrder, report,
                (pref, prefCount, varName, varCount) =>
                    $"全文句中同时使用了 “{pref}”({prefCount} 处) 与 “{varName}”({varCount} 处)，建议统一图表引用格式。");
        }

        private static bool TryNormalizeUnitVariant(string rawUnit, bool hasSpace, string text, int matchIndex, out string family, out string canonical)
        {
            family = null;
            canonical = null;
            switch (rawUnit)
            {
                case "mL": family = "vol_mL"; canonical = "mL"; return true;
                case "ml": family = "vol_mL"; canonical = "ml"; return true;
                case "μL":
                case "µL": family = "vol_uL"; canonical = "μL"; return true;
                case "uL": family = "vol_uL"; canonical = "uL"; return true;
                case "ul": family = "vol_uL"; canonical = "ul"; return true;
                case "nL": family = "vol_nL"; canonical = "nL"; return true;
                case "nl": family = "vol_nL"; canonical = "nl"; return true;
                case "dL": family = "vol_dL"; canonical = "dL"; return true;
                case "dl": family = "vol_dL"; canonical = "dl"; return true;
                case "h":
                    if (!hasSpace) return false;
                    family = "time_h"; canonical = "h"; return true;
                case "hr":
                case "hrs": family = "time_h"; canonical = "hr"; return true;
                case "hour":
                case "hours": family = "time_h"; canonical = "hour"; return true;
                case "min": family = "time_min"; canonical = "min"; return true;
                case "mins": family = "time_min"; canonical = "mins"; return true;
                case "minute":
                case "minutes": family = "time_min"; canonical = "minute"; return true;
                case "s":
                    if (!hasSpace) return false;
                    if (IsXpsOrbitalPrefix(text, matchIndex)) return false;
                    family = "time_s"; canonical = "s"; return true;
                case "sec":
                case "secs": family = "time_s"; canonical = "sec"; return true;
                case "rpm": family = "speed_rpm"; canonical = "rpm"; return true;
                case "RPM": family = "speed_rpm"; canonical = "RPM"; return true;
                case "r/min": family = "speed_rpm"; canonical = "r/min"; return true;
            }
            if (rawUnit.StartsWith("wt", StringComparison.Ordinal))
            {
                family = "pct_wt";
                canonical = rawUnit.Contains(".") ? "wt.%" : (rawUnit.Any(char.IsWhiteSpace) ? "wt %" : "wt%");
                return true;
            }
            if (rawUnit.StartsWith("vol", StringComparison.Ordinal))
            {
                family = "pct_vol";
                canonical = rawUnit.Contains(".") ? "vol.%" : (rawUnit.Any(char.IsWhiteSpace) ? "vol %" : "vol%");
                return true;
            }
            return false;
        }

        private static bool IsXpsOrbitalPrefix(string text, int numberStart)
        {
            int pos = numberStart - 1;
            while (pos >= 0 && IsSpace(text[pos])) pos--;
            if (pos < 0 || !IsLatin(text[pos])) return false;
            int end = pos;
            while (pos > 0 && IsLatin(text[pos - 1])) pos--;
            int len = end - pos + 1;
            if (len < 1 || len > 2) return false;
            // Element symbol followed by 1s/2s/3s orbital (e.g., C 1s, O 1s, Si 2s)
            if (char.IsUpper(text[pos]) && (len == 1 || char.IsLower(text[pos + 1])))
            {
                if (pos == 0 || !IsLatin(text[pos - 1])) return true;
            }
            return false;
        }

        private static void CheckUnitVariantConsistency(string text, Action<string, Marker, string> report)
        {
            var families = new Dictionary<string, (Dictionary<string, List<Marker>> Buckets, List<string> Order)>(StringComparer.Ordinal);

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end - start < 2) continue;

                for (var match = UnitVariantRegex.Match(text, start, end - start); match.Success; match = match.NextMatch())
                {
                    DocumentScanContext.CheckCancellation();
                    var unitGroup = match.Groups["unit"];
                    bool hasSpace = match.Groups["sp"].Length > 0;
                    if (!TryNormalizeUnitVariant(unitGroup.Value, hasSpace, text, match.Index, out string family, out string canonical))
                        continue;

                    if (!families.TryGetValue(family, out var entry))
                    {
                        entry = (new Dictionary<string, List<Marker>>(StringComparer.Ordinal), new List<string>());
                        families[family] = entry;
                    }
                    if (!entry.Buckets.TryGetValue(canonical, out var list))
                    {
                        list = new List<Marker>();
                        entry.Buckets[canonical] = list;
                        entry.Order.Add(canonical);
                    }
                    list.Add(new Marker { Start = unitGroup.Index, Length = unitGroup.Length });
                }
            }

            foreach (var entry in families.Values)
            {
                ReportMajorityMismatch("unit_variant_consistency", entry.Buckets, entry.Order, report,
                    (pref, prefCount, varName, varCount) =>
                        $"全文同时使用了单位写法 “{pref}”({prefCount} 处) 与 “{varName}”({varCount} 处)，建议全文统一。");
            }
        }

        private static void ReportMajorityMismatch(
            string rule,
            Dictionary<string, List<Marker>> buckets,
            List<string> order,
            Action<string, Marker, string> report,
            Func<string, int, string, int, string> formatReason)
        {
            if (buckets.Count < 2) return;
            string preferred = order[0];
            int preferredCount = buckets[preferred].Count;
            for (int i = 1; i < order.Count; i++)
            {
                string candidate = order[i];
                int count = buckets[candidate].Count;
                if (count > preferredCount)
                {
                    preferred = candidate;
                    preferredCount = count;
                }
            }

            int reported = 0;
            foreach (string variant in order)
            {
                if (string.Equals(variant, preferred, StringComparison.Ordinal)) continue;
                var markers = buckets[variant];
                string reason = formatReason(preferred, preferredCount, variant, markers.Count);
                foreach (var marker in markers)
                {
                    if (reported >= MaxVariantReportsPerFamily) return;
                    DocumentScanContext.CheckCancellation();
                    report(rule, marker, reason);
                    reported++;
                }
            }
        }

        private sealed class SpellingHit
        {
            public Marker Marker;
            public string Word;
            public string Counterpart;
        }

        private static void CheckSpellingVariantConsistency(string text, Action<string, Marker, string> report)
        {
            var usHits = new List<SpellingHit>();
            var ukHits = new List<SpellingHit>();

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                int i = start;
                while (i < end)
                {
                    if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                    if (!IsLatin(text[i])) { i++; continue; }
                    int wordStart = i;
                    while (i < end && IsLatin(text[i])) i++;
                    int len = i - wordStart;
                    if (len < 4 || len > 20) continue;
                    if ((wordStart > 0 && (char.IsDigit(text[wordStart - 1]) || text[wordStart - 1] == '_')) ||
                        (i < text.Length && (char.IsDigit(text[i]) || text[i] == '_'))) continue;

                    string raw = text.Substring(wordStart, len);
                    string lower = raw.ToLowerInvariant();
                    if (!SpellingPairs.TryGetValue(lower, out var info)) continue;

                    string counterpart = char.IsUpper(raw[0])
                        ? char.ToUpperInvariant(info.Counterpart[0]) + info.Counterpart.Substring(1)
                        : info.Counterpart;
                    var hit = new SpellingHit
                    {
                        Marker = new Marker { Start = wordStart, Length = len },
                        Word = raw,
                        Counterpart = counterpart
                    };
                    if (info.IsUs) usHits.Add(hit);
                    else ukHits.Add(hit);
                }
            }

            if (usHits.Count == 0 || ukHits.Count == 0) return;
            bool usMajority = usHits.Count >= ukHits.Count;
            var minority = usMajority ? ukHits : usHits;
            int majorCount = usMajority ? usHits.Count : ukHits.Count;
            int minorCount = minority.Count;
            string majorLabel = usMajority ? "美式" : "英式";
            string minorLabel = usMajority ? "英式" : "美式";

            int reported = 0;
            foreach (var hit in minority)
            {
                if (reported >= MaxVariantReportsPerFamily) break;
                DocumentScanContext.CheckCancellation();
                report("spelling_variant_consistency", hit.Marker,
                    $"全文以{majorLabel}拼写为主（{majorCount} 处），此处为{minorLabel}拼写 “{hit.Word}”（共 {minorCount} 处），建议统一为 “{hit.Counterpart}”。");
                reported++;
            }
        }
    }
}
