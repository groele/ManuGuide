using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using Manuscript_guide.Services;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionHostTests()
        {
            RunBlindSubmissionChecks();
            Run("Submission host returns unknowns when no Word document is available", () =>
            {
                var rows = SubmissionHost.Inspect(null, out var text);
                AssertTrue(text == null && rows.Count == 8 && rows.All(r => r.Level == SubmissionLevel.Unknown) &&
                    rows.Select(r => r.Title).Distinct().Count() == rows.Count, "missing host reported as clean");
            });

            Run("Submission bookmark checks require verified names and preserve uncertainty on partial lists", () =>
            {
                var rows = new List<SubmissionCheck>();
                var name = "mg_key_" + Guid.NewGuid().ToString("N");
                string[] names = Enumerable.Range(1, 40).Select(i => "mg_sub_author_" + i).ToArray();
                SubmissionHost.AddBookmarks(rows, 0, () => { throw new Exception("empty bulk"); },
                    _ => { throw new Exception("empty lookup"); });
                AssertEqual(SubmissionLevel.Info, rows.Single().Level, "empty bookmark collection");
                rows.Clear();
                SubmissionHost.AddBookmarks(rows, names.Length, () => names, _ => { throw new Exception("bulk fallback"); });
                AssertEqual(SubmissionLevel.Info, rows.Single().Level, "author lookalike reported");
                rows.Clear();
                names[0] = name;
                SubmissionHost.AddBookmarks(rows, names.Length, () => names, _ => { throw new Exception("bulk fallback"); });
                AssertTrue(rows.Single().Level == SubmissionLevel.Attention && !rows[0].Detail.Contains(name),
                    "bulk listing lost a plugin mark or exposed its identifier");
                rows.Clear();
                int calls = 0;
                SubmissionHost.AddBookmarks(rows, names.Length, () => Enumerable.Repeat(name, names.Length).ToArray(),
                    i => { ++calls; return names[i - 1]; }, () => false);
                AssertTrue(calls == SubmissionHost.ObjectLimit && rows.Any(r => r.Level == SubmissionLevel.Attention) &&
                    rows.Any(r => r.Level == SubmissionLevel.Unknown), "ambiguous listing or bounded fallback");
                rows.Clear();
                SubmissionHost.AddBookmarks(rows, 100000, () => { throw new Exception("unbounded bulk"); },
                    _ => { throw new COMException(); }, () => false);
                AssertEqual(SubmissionLevel.Unknown, rows.Single().Level, "failed inspection reported clean");
            });

            Run("Submission small bookmark sets use one validated lookup and fall back on incomplete Word listings", () =>
            {
                var rows = new List<SubmissionCheck>();
                var plugin = "mg_key_" + Guid.NewGuid().ToString("N");
                var names = Array.CreateInstance(typeof(string), new[] { 2 }, new[] { 1 });
                names.SetValue("ordinary", 1);
                names.SetValue(plugin, 2);
                int calls = 0;
                SubmissionHost.AddBookmarks(rows, 2, () => { ++calls; return names; },
                    i => { throw new Exception("unnecessary bookmark read"); });
                AssertTrue(calls == 1 && rows.Single().Level == SubmissionLevel.Attention, "one-based bulk lookup");
                rows.Clear();
                int individual = 0;
                SubmissionHost.AddBookmarks(rows, 2, () => new[] { "ordinary" },
                    i => { ++individual; return (string)names.GetValue(i); }, () => false);
                AssertTrue(individual == 2 && rows.Single().Level == SubmissionLevel.Attention, "incomplete list hid a bookmark");
                rows.Clear();
                SubmissionHost.AddBookmarks(rows, 1, () => { throw new Exception("single bookmark bulk call"); },
                    i => i == 1 ? "ordinary" : null, () => false);
                AssertTrue(rows.Single().Level == SubmissionLevel.Info, "single bookmark fast path");
            });

            Run("Submission object types distinguish links, embedded media and containers", () =>
            {
                var linked = SubmissionHost.ObjectKind.Linked;
                var other = SubmissionHost.ObjectKind.Other;
                var container = SubmissionHost.ObjectKind.Container;
                AssertTrue(SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLinkedPicture) == linked &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLinkedPictureHorizontalLine) == linked &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLinkedOLEObject) == linked &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoLinkedPicture) == linked &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoLinkedOLEObject) == linked &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapePicture) == other &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoEmbeddedOLEObject) == other &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoGroup) == container &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLockedCanvas) == container,
                    "incorrect direct-link or container classification");
            });

            Run("Submission object limits and failed reads never conceal a known dependency", () =>
            {
                var rows = new List<SubmissionCheck>();
                int calls = 0;
                SubmissionHost.AddObjects(rows, "test", 100000, i =>
                {
                    AssertEqual(++calls, i, "Word collections have one-based indices");
                    return SubmissionHost.ObjectKind.Other;
                }, () => false);
                AssertTrue(calls == SubmissionHost.ObjectLimit && rows.Single().Level == SubmissionLevel.Unknown,
                    "large collection scanned in full or reported complete");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 3, i => { throw new Exception("past deadline"); }, () => true);
                AssertTrue(rows.Single().Level == SubmissionLevel.Unknown, "missed object read deadline");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 3, i =>
                {
                    if (i == 2) throw new COMException("PRIVATE_SOURCE_NAME");
                    return SubmissionHost.ObjectKind.Linked;
                }, () => false);
                AssertTrue(rows.Count == 2 && rows.Any(r => r.Level == SubmissionLevel.Attention) &&
                    rows.Any(r => r.Level == SubmissionLevel.Unknown) &&
                    rows.All(r => !r.Detail.Contains("PRIVATE_SOURCE_NAME")), "lost dependency or exposed a source");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 1, i => SubmissionHost.ObjectKind.Container, () => false);
                AssertTrue(rows.Single().Level == SubmissionLevel.Unknown, "group members assumed checked");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 1, i => SubmissionHost.ObjectKind.Other, () => false);
                AssertTrue(rows.Single().Level == SubmissionLevel.Info, "ordinary embedded object reported linked");
            });
        }
    }
}
