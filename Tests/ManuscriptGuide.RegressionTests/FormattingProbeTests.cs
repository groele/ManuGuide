using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunFormattingProbeTests()
        {
            Run("Journal preferences override reverse edits in full, targeted and scoped scans before result limits", () =>
            {
                var journal = new JournalStandard { Name = "Manuscript" };
                journal.Rules.Add(new JournalRule { Category = "Style", Source = "in situ", Italic = true, WholeWord = true });
                journal.Rules.Add(new JournalRule { Category = "Style", Source = "x", Italic = false, WholeWord = true });
                journal.Rules.Add(new JournalRule { Category = "Wording", Source = "to", Replacement = "in order to",
                    WholeWord = true, AllowFix = true });
                journal.Rules.Add(new JournalRule { Category = "Note", Source = "as is shown in", Note = "Review" });
                journal.Rules.Add(new JournalRule { Category = "Off", Source = "in vitro", Italic = true, Enabled = false });
                var settings = new PluginSettings { ActiveJournalId = journal.Id };
                settings.JournalStandards.Add(journal);
                const string text = "in situ, in vitro, where x = y, in order to test as is shown in Figure.";
                var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                var font = new FormattingIndex();
                font.AddRange(0, 7);
                font.AddRange(9, 17);
                font.SortAndMerge();
                snapshot.Italics = font;
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var scans = new List<ISpecializedScanner> { new ItalicsScanner(), new WordingGrammarScanner() };
                    var all = Read(snapshot, scans, null);
                    AssertTrue(!all.Any(i => i.OriginalText == "in situ" || i.OriginalText == "x" || i.OriginalText == "in order to") &&
                        all.Any(i => i.OriginalText == "in vitro") && all.Any(i => i.OriginalText == "y") &&
                        all.Any(i => i.OriginalText == "as is shown in"), "priority masked unrelated findings or missed a conflict");
                    var italic = new List<ISpecializedScanner> { new ItalicsScanner() };
                    AssertTrue(Read(snapshot, italic, new ReviewScope(0, 7)).Count == 0,
                        "scoped italic check reversed a journal style");
                    string dense = string.Concat(Enumerable.Repeat("in situ, ", 510)) + "in vitro";
                    var repeated = CreateSnapshot(dense, new SnapshotTextSpan { End = dense.Length });
                    var marked = new FormattingIndex();
                    marked.AddRange(0, dense.Length);
                    marked.SortAndMerge();
                    repeated.Italics = marked;
                    var remaining = Read(repeated, italic, null);
                    AssertTrue(remaining.Count == 1 && remaining[0].OriginalText == "in vitro",
                        "overridden suggestions consumed the result budget");
                    settings.ActiveJournalId = "";
                    var normal = Read(snapshot, scans, null);
                    AssertTrue(normal.Any(i => i.OriginalText == "in situ") && normal.Any(i => i.OriginalText == "x") &&
                        normal.Any(i => i.OriginalText == "in order to"), "journal preference leaked into a later scan");
                }

                List<IssueItem> Read(DocumentSnapshot source, List<ISpecializedScanner> modules, ReviewScope scope)
                {
                    var method = typeof(ScannerOrchestrator).GetMethod("ScanScopedBatchAsync",
                        System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
                    var task = (System.Threading.Tasks.Task)method.Invoke(null,
                        new object[] { source, modules, 0, null, CancellationToken.None, scope });
                    task.GetAwaiter().GetResult();
                    var batch = task.GetType().GetProperty("Result").GetValue(task);
                    AssertTrue(((List<string>)batch.GetType().GetField("Failed").GetValue(batch)).Count == 0 &&
                        (int)batch.GetType().GetField("Suppressed").GetValue(batch) == 0, "failed or truncated review");
                    return (List<IssueItem>)batch.GetType().GetField("Issues").GetValue(batch);
                }
            });
            Run("Journal priority respects case, exact boundaries, protected gaps and adjacent corrections", () =>
            {
                const string text = "Fig. Figured Fig, In situ in situ";
                var journal = new JournalStandard { Name = "Boundaries" };
                journal.Rules.Add(new JournalRule { Category = "Caption", Source = "Figure", Replacement = "Fig",
                    WholeWord = true, MatchCase = true });
                journal.Rules.Add(new JournalRule { Category = "Latin", Source = "in situ",
                    Italic = true, WholeWord = true, MatchCase = true });
                var settings = new PluginSettings { ActiveJournalId = journal.Id };
                settings.JournalStandards.Add(journal);
                var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = 13 }, new SnapshotTextSpan { Start = 16, End = text.Length });
                var priority = JournalPrecedence.Create(snapshot, settings, CancellationToken.None);
                bool Edit(int start, int end, string replacement) =>
                    priority.Conflicts("word", "RedundantInOrderTo", "word.redundant_in_order_to", start, end, replacement);
                AssertTrue(Edit(0, 3, "Figure") && Edit(0, 3, "F ig") && !Edit(0, 3, "Fig ") && !Edit(0, 4, "Fig,") &&
                    !Edit(5, 8, "Figure") && !Edit(13, 16, "Figure"), "priority extended beyond the exact journal term");
                int upper = text.IndexOf("In situ", StringComparison.Ordinal);
                int lower = text.IndexOf("in situ", StringComparison.Ordinal);
                AssertTrue(!priority.Conflicts("ital", "LatinUpright", "", upper, upper + 7, "In situ") &&
                    priority.Conflicts("ital", "LatinUpright", "", lower, lower + 7, "in situ") &&
                    !priority.Conflicts("ital", "ExistingItalicReview", "", lower, lower + 7, "in situ"),
                    "manual review or a case-sensitive exception was filtered");
                settings.ActiveJournalId = "";
                AssertTrue(JournalPrecedence.Create(snapshot, settings, CancellationToken.None) == null,
                    "inactive journal allocated an index");
            });
            Run("Journal formatting uses source and preferred phrases without probing protected or unrelated text", () =>
            {
                var journal = new JournalStandard { Name = "Typography" };
                var rule = new JournalRule { Category = "Style", Source = "film", Replacement = "thin film",
                    Italic = true, WholeWord = true, AllowFix = true };
                journal.Rules.Add(rule);
                // Several categories can govern the same text. Count font ranges, not rules.
                for (int i = 0; i < 40; i++)
                    journal.Rules.Add(new JournalRule { Category = "Style " + i, Source = "film", Replacement = "thin film",
                        Italic = true, WholeWord = true });
                string longPhrase = new string('a', 256);
                journal.Rules.Add(new JournalRule { Category = "Style", Source = "extended", Replacement = longPhrase,
                    Italic = false, WholeWord = true, AllowFix = true });
                journal.Rules.Add(new JournalRule { Category = "Text", Source = "text", Replacement = "prose" });
                journal.Rules.Add(new JournalRule { Category = "Off", Source = "disabled", Italic = false, Enabled = false });
                var settings = new PluginSettings { ActiveJournalId = journal.Id };
                settings.JournalStandards.Add(journal);
                string text = "film thin film filmmaker text disabled film " + longPhrase;
                int gap = text.LastIndexOf("film", StringComparison.Ordinal);
                var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = gap },
                    new SnapshotTextSpan { Start = gap + 4, End = text.Length });
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    AssertTrue((DiagnosticModuleRegistry.GetRequiredSnapshotFeatures("custom") & SnapshotFeatures.Italics) != 0,
                        "journal did not request italics");
                    foreach (string module in new[] { "custom", "all" })
                    {
                        var plan = FormattingQueryPlan.Create(snapshot, module, CancellationToken.None);
                        AssertTrue(!plan.FullIndex && plan.Italics.Any(s => s.Start == 0 && s.End >= 4) &&
                            plan.Italics.Any(s => s.Start <= 5 && s.End >= 14) &&
                            plan.Italics.Any(s => s.Start <= text.Length - 256 && s.End == text.Length) &&
                            plan.Italics.All(s => s.End <= gap || s.Start >= gap + 4), "missing or unsafe " + module + " candidate");
                        if (module == "custom")
                            AssertTrue(plan.Italics.Count == 3 && plan.Subscripts.Count == 0, "unrelated font query");
                    }
                    settings.ActiveJournalId = "";
                    var empty = FormattingQueryPlan.Create(snapshot, "custom", CancellationToken.None);
                    AssertTrue(!empty.FullIndex && empty.Italics.Count == 0 &&
                        (DiagnosticModuleRegistry.GetRequiredSnapshotFeatures("custom") & SnapshotFeatures.Italics) == 0,
                        "inactive journal requested a formatting sweep");
                }
            });
            Run("Only explicit journal styling requests attach a formatting action", () =>
            {
                var issue = new IssueItem { Type = "custom", OriginalText = "film", RecommendFix = "thin film" };
                // Embedded Word interop types cannot cross an assembly boundary as Action<Range>.
                object Resolve() => typeof(CorrectionActionResolver).GetMethod("Resolve").Invoke(null, new object[] { issue, null });
                AssertTrue(Resolve() == null, "text-only rule changed styling");
                issue.JournalItalic = true;
                AssertTrue(Resolve() != null, "replacement lost italics");
                issue.JournalItalic = false;
                issue.RecommendFix = issue.OriginalText;
                AssertTrue(Resolve() != null, "upright style-only edit was suppressed");
                issue.Type = "word";
                AssertTrue(Resolve() == null, "journal action leaked to another module");
            });
            Run("Nearby sparse formatting queries keep exact candidates and avoid protected gaps", () =>
            {
                string text = string.Concat(Enumerable.Repeat("Al12O3 ", 15));
                var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var plan = FormattingQueryPlan.Create(snapshot, "sub", CancellationToken.None);
                    AssertTrue(!plan.FullIndex && plan.Subscripts.Count == 30, "unexpected candidate list");
                    foreach (bool uniform in new[] { false, true })
                    {
                        var values = Enumerable.Repeat(uniform, text.Length).ToArray();
                        int queries = ProbeFixture(plan.Subscripts, snapshot.ScannableRanges, values);
                        AssertTrue(queries == 1, "one uniform block was split");
                    }
                    Console.WriteLine("      15 × Al12O3: 30 exact requests -> 1 uniform probe, on and off");
                }
                var partitions = new[] { new SnapshotTextSpan { End = 17 }, new SnapshotTextSpan { Start = 22, End = 40 } };
                var spans = new[] { 0, 4, 9, 16, 22, 26, 31, 39 }
                    .Select(i => new SnapshotTextSpan { Start = i, End = i + 1 }).ToArray();
                var mixed = Enumerable.Range(0, 40).Select(i => i < 17).ToArray();
                AssertTrue(ProbeFixture(spans, partitions, mixed) == 2, "probe crossed a protected gap");
                AssertTrue(ProbeFixture(spans, partitions, mixed, true) == 10, "COM failure suppressed exact fallback");
                var cancelled = new CancellationToken(true);
                var probe = new FormattingQueryPlan.UniformProbe(partitions, spans, (a, b) => throw new Exception("late cancellation"));
                try { probe.Resolve(0, new FormattingIndex(), cancelled); }
                catch (OperationCanceledException) { return; }
                throw new InvalidOperationException("cancelled probe accepted");
            });
            Run("Randomized probe indexes agree with pointwise formatting and bound fallback overhead", () =>
            {
                var random = new Random(104729);
                int exact = 0, calls = 0;
                for (int seed = 0; seed < 400; seed++)
                {
                    var values = new bool[1200];
                    var spans = new List<SnapshotTextSpan>();
                    var parts = new List<SnapshotTextSpan>();
                    int from = 0;
                    while (from < values.Length)
                    {
                        int end = Math.Min(values.Length, from + random.Next(12, 240));
                        parts.Add(new SnapshotTextSpan { Start = from, End = end });
                        bool mark = random.Next(2) == 0;
                        for (int i = from; i < end; i++)
                            values[i] = seed % 3 == 0 ? mark : random.Next(seed % 3 == 1 ? 16 : 2) == 1;
                        for (int i = from; i < end;)
                        {
                            int stop = Math.Min(end, i + random.Next(1, 9));
                            spans.Add(new SnapshotTextSpan { Start = i, End = stop });
                            i = stop + random.Next(1, 12);
                        }
                        from = end + random.Next(1, 15);
                    }
                    int actual = ProbeFixture(spans, parts, values);
                    AssertTrue(actual <= spans.Count + 2, "mixed formatting incurred unbounded extra probes");
                    exact += spans.Count;
                    calls += actual;
                }
                AssertTrue(calls < exact, "no savings on mixed workloads");
                Console.WriteLine($"      400 fixtures: {exact} exact queries, {calls} grouped + fallback calls");
            });
            Run("Full formatting shares matching ranges and independently retries unavailable or mixed subscripts", () =>
                RunDispatcherOperation(async () =>
                {
                    const int origin = 8;
                    var spans = new[] { new SnapshotTextSpan { End = 4 }, new SnapshotTextSpan { Start = 7, End = 11 } };
                    var source = CreateSnapshot("test---item", spans);
                    source.ContentStart = origin;
                    source.ContentEnd = origin + 11;
                    foreach (int mode in new[] { 0, 1, 2, 3 })
                    {
                        int calls = 0, fonts = 0, attempts = 0;
                        var doc = (Word.Document)new FontProbeProxy(typeof(Word.Document), request =>
                        {
                            if (request.MethodName != "Range") throw new InvalidOperationException("unexpected document call");
                            calls++;
                            int start = (int)request.Args[0] - origin;
                            int end = (int)request.Args[1] - origin;
                            if (!spans.Any(q => q.Start == start && q.End == end))
                                throw new InvalidOperationException("probe crossed a protected gap");
                            return new FontProbeProxy(typeof(Word.Range), range =>
                            {
                                if (range.MethodName != "get_Font") throw new InvalidOperationException("unexpected range call");
                                fonts++;
                                return new FontProbeProxy(typeof(Word.Font), font =>
                                {
                                    if (font.MethodName == "get_Italic") return start == 0 ? -1 : 0;
                                    if (font.MethodName != "get_Subscript") throw new InvalidOperationException("unexpected font call");
                                    if (start == 0) return 0;
                                    ++attempts;
                                    if (mode == 3 || (mode == 1 && attempts == 1)) throw new COMException("unavailable");
                                    if (mode == 2 && attempts == 1) return 9999999;
                                    return 1;
                                }).GetTransparentProxy();
                            }).GetTransparentProxy();
                        }).GetTransparentProxy();
                        var result = await DocumentSnapshotBuilder.CompleteFormattingAsync(doc, source,
                            SnapshotFeatures.Italics | SnapshotFeatures.Subscripts, null, null, CancellationToken.None);
                        AssertTrue(result.IsComplete == (mode != 3) && result.Italics.IsSpanFullyCovered(0, 4) &&
                            !result.Italics.HasAnyFormatting(4, 11) && !result.Subscripts.HasAnyFormatting(0, 7) &&
                            result.Subscripts.IsSpanFullyCovered(7, 11) == (mode != 3),
                            "invalid paired font answers " + string.Join(", ", result.Warnings));
                        AssertTrue(calls == (mode == 0 ? 2 : 3) && fonts == calls,
                            "unexpected number of font and range requests");
                    }
                }));
            Run("Paired font answers have a fixed bound and require both exact range edges", () =>
            {
                var reads = new DocumentSnapshotBuilder.UniformSubscripts();
                reads.Record(8, 10, -1);
                reads.Record(12, 14, 9999999);
                AssertTrue(!reads.TryGet(8, 9, out _) && !reads.TryGet(9, 10, out _) &&
                    !reads.TryGet(12, 14, out _) && reads.TryGet(8, 10, out int value) && value == -1,
                    "mismatched or mixed answer reused");
                for (int i = 100; i < 9000; ++i) reads.Record(i, i + 1, 0);
                AssertTrue(!reads.HasCapacity && !reads.TryGet(8999, 9000, out _), "unbounded paired reads");
            });
            Run("Cold snapshot miss avoids Word I/O", () =>
            {
                var spy = new ColdCacheDocument();
                var doc = (Word.Document)spy.GetTransparentProxy();
                bool hit = DocumentStateManager.TryGetReusableSnapshot(doc, SnapshotFeatures.StandardText,
                    Guid.NewGuid().ToString("N"), out var candidate);
                AssertTrue(!hit && candidate == null && spy.Calls == 0, "cold cache touched the live document");
            });
        }

        // One call counts one range-format probe. Exact-query fallback simulates
        // the existing mixed-range Find path pointwise, without opening Word.
        private static int ProbeFixture(IReadOnlyList<SnapshotTextSpan> spans, IReadOnlyList<SnapshotTextSpan> allowed,
            bool[] values, bool comFailure = false)
        {
            var expected = new bool[values.Length];
            foreach (var item in spans)
                for (int i = item.Start; i < item.End; i++) expected[i] = values[i];
            int calls = 0;
            var probe = new FormattingQueryPlan.UniformProbe(allowed, spans, (start, end) =>
            {
                calls++;
                AssertTrue(end > start && end - start <= 128 &&
                    allowed.Any(p => p.Start <= start && end <= p.End), "probe exceeded safe partition");
                if (comFailure) throw new COMException();
                for (int i = start + 1; i < end; i++)
                    if (values[i] != values[start]) return 9999999;
                return values[start] ? (start % 2 == 0 ? -1 : 1) : 0;
            });
            var index = new FormattingIndex();
            for (int i = 0; i < spans.Count;)
            {
                int next = probe.Resolve(i, index, CancellationToken.None);
                if (next > i) { i = next; continue; }
                calls++;
                var span = spans[i++];
                for (int j = span.Start; j < span.End; j++)
                    if (values[j]) index.AddRange(j, j + 1);
            }
            index.SortAndMerge();
            for (int i = 0; i < values.Length; i++)
                AssertTrue(index.HasAnyFormatting(i, i + 1) == expected[i], "formatting index changed or bridged a gap");
            return calls;
        }

        private sealed class FontProbeProxy : RealProxy
        {
            private readonly Func<IMethodCallMessage, object> read;
            internal FontProbeProxy(Type type, Func<IMethodCallMessage, object> read) : base(type) => this.read = read;
            public override IMessage Invoke(IMessage msg)
            {
                var call = (IMethodCallMessage)msg;
                try { return new ReturnMessage(read(call), call.Args, call.ArgCount, call.LogicalCallContext, call); }
                catch (Exception error) { return new ReturnMessage(error, call); }
            }
        }

        private sealed class ColdCacheDocument : RealProxy
        {
            public int Calls;
            internal ColdCacheDocument() : base(typeof(Word.Document)) { }
            public override IMessage Invoke(IMessage msg)
            {
                Calls++;
                return new ReturnMessage(new InvalidOperationException("Unexpected Word request"), (IMethodCallMessage)msg);
            }
        }
    }
}
