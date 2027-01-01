using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    internal static partial class SubmissionHost
    {
        // A single bulk lookup is normally enough. Word's cross-reference
        // listing can omit names, so only trust a complete, distinct result.
        internal static void AddBookmarks(List<SubmissionCheck> checks, int total, Func<Array> bulk,
            Func<int, string> read, Func<bool> expired = null)
        {
            if (total < 0) throw new InvalidOperationException("Invalid bookmark count.");
            int seen = 0, matched = 0;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool Record(string name)
            {
                if (string.IsNullOrWhiteSpace(name) || name.Length > 40 || !names.Add(name)) return false;
                if (ShadingManager.IsPluginBookmark(name)) ++matched;
                ++seen;
                return true;
            }

            // Even two individual names require four COM calls. Keep the
            // one-item fast path and the bounded fallback for partial lists.
            if (total >= 2 && total <= 4096)
            {
                try
                {
                    var listed = bulk();
                    if (listed != null && listed.Rank == 1 && listed.Length == total)
                        foreach (object item in listed)
                            if (!Record(item as string)) break;
                }
                catch (Exception error) when (ReadFailure(error) || error is SafeArrayTypeMismatchException ||
                    error is SafeArrayRankMismatchException) { }
                if (seen != total)
                {
                    names.Clear();
                    seen = matched = 0;
                }
            }
            if (seen < total)
            {
                var timer = Stopwatch.StartNew();
                while (seen < total && seen < ObjectLimit &&
                    !(expired?.Invoke() ?? timer.ElapsedMilliseconds >= ObjectMilliseconds))
                {
                    try { if (!Record(read(seen + 1))) break; }
                    catch (Exception error) when (ReadFailure(error)) { break; }
                }
            }

            if (matched > 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Attention, BookmarkTitle,
                    $"发现{(seen == total ? "" : "至少")} {matched} 个符合插件命名的书签。请核对投稿副本中的底纹和标记，必要时在功能区的“修复与清理”组中清理。"));
            if (seen < total)
                checks.Add(new SubmissionCheck(SubmissionLevel.Unknown, matched > 0 ? BookmarkTitle + "检查范围" : BookmarkTitle,
                    $"已核对 {seen}/{total} 个书签，未能确认其余标记。请人工核对投稿副本。"));
            else if (matched == 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Info, BookmarkTitle,
                    "未发现符合插件命名的书签。未检查无书签的底纹或手动高亮。"));
        }

        internal enum ObjectKind { Other, Linked, Container }

        internal static ObjectKind Classify(Word.WdInlineShapeType type)
        {
            switch (type)
            {
                case Word.WdInlineShapeType.wdInlineShapeLinkedPicture:
                case Word.WdInlineShapeType.wdInlineShapeLinkedPictureHorizontalLine:
                case Word.WdInlineShapeType.wdInlineShapeLinkedOLEObject:
                case Word.WdInlineShapeType.wdInlineShapeWebVideo:
                    return ObjectKind.Linked;
                case Word.WdInlineShapeType.wdInlineShapeLockedCanvas:
                    return ObjectKind.Container;
                default:
                    return ObjectKind.Other;
            }
        }

        internal static ObjectKind Classify(Office.MsoShapeType type)
        {
            switch (type)
            {
                case Office.MsoShapeType.msoLinkedPicture:
                case Office.MsoShapeType.msoLinkedOLEObject:
                case Office.MsoShapeType.msoWebVideo:
                    return ObjectKind.Linked;
                case Office.MsoShapeType.msoGroup:
                case Office.MsoShapeType.msoCanvas:
                case Office.MsoShapeType.msoShapeTypeMixed:
                    return ObjectKind.Container;
                default:
                    return ObjectKind.Other;
            }
        }

        // Word collections stay on the caller's STA. Only value types survive a yield.
        // Re-read the count before resuming, and never report partial data as complete.
        internal sealed class ObjectBatch
        {
            private readonly string title;
            private int total = -1, inspected, linked, containers;
            private readonly Stopwatch elapsed = new Stopwatch();
            private bool done;
            internal ObjectBatch(string title) { this.title = title; }

            // The second collection can yield after the first one finished.
            // If the first count changed, never mix those object rows with a newer body.
            internal bool MatchesCount(Func<int> count)
            {
                if (!done) return false;
                if (total < 0) return true; // Already reported as unavailable.
                try { return total == count(); }
                catch (Exception error) when (ReadFailure(error)) { return false; }
            }

            internal bool Step(List<SubmissionCheck> rows, Func<int> count, Func<int, ObjectKind> read,
                CancellationToken token) => StepCollection(rows, () => count, getCount => getCount(),
                    (unused, index) => read(index), token);

            // Obtain a fresh collection for each synchronous slice. Both Count and
            // every indexed read use that one collection, never a previous slice's RCW.
            internal bool StepCollection<T>(List<SubmissionCheck> rows, Func<T> acquire, Func<T, int> count,
                Func<T, int, ObjectKind> read, CancellationToken token)
            {
                if (done) throw new InvalidOperationException("Object group already finished.");
                token.ThrowIfCancellationRequested();
                string reason = null;
                long start = elapsed.ElapsedMilliseconds;
                elapsed.Start();
                try
                {
                    T collection = acquire();
                    token.ThrowIfCancellationRequested();
                    int current = count(collection);
                    if (current < 0) throw new InvalidOperationException();
                    if (total < 0) total = current;
                    if (current != total) reason = "分批读取时对象数量发生变化，请重新核验。";
                    else
                    {
                        int limit = Math.Min(Math.Min(total, ObjectLimit), inspected + 8);
                        while (inspected < limit && elapsed.ElapsedMilliseconds < 600)
                        {
                            token.ThrowIfCancellationRequested();
                            ObjectKind kind = read(collection, inspected + 1);
                            inspected++;
                            if (kind == ObjectKind.Linked) linked++;
                            if (kind == ObjectKind.Container) containers++;
                            if (elapsed.ElapsedMilliseconds - start >= 24) break;
                        }
                        if (inspected < total && inspected < ObjectLimit && elapsed.ElapsedMilliseconds < 600)
                            return false;
                        if (inspected < total) reason = inspected >= ObjectLimit ?
                            "达到本组 32 个对象上限。" : "Word 对象读取用时较长，已停止本组检查。";
                    }
                }
                catch (Exception ex) when (ReadFailure(ex)) { reason = "Word 暂时无法读取对象，请稍后复查。"; }
                finally { elapsed.Stop(); }
                token.ThrowIfCancellationRequested();
                if (total < 0) rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, title, reason));
                else SummarizeObjects(rows, title, total, inspected, linked, containers, reason);
                return done = true;
            }
        }

        // Bound synchronous work between COM calls. A single busy Word call
        // cannot be interrupted. Never read LinkFormat, a URL or a source path.
        internal static void AddObjects(List<SubmissionCheck> checks, string title, int total,
            Func<int, ObjectKind> read, Func<bool> expired = null)
        {
            if (total < 0) throw new InvalidOperationException("Invalid Word object count.");
            if (expired == null)
            {
                var timer = Stopwatch.StartNew();
                expired = () => timer.ElapsedMilliseconds >= ObjectMilliseconds;
            }
            int inspected = 0, linked = 0, containers = 0;
            while (inspected < total && inspected < ObjectLimit && !expired())
            {
                ObjectKind kind;
                try { kind = read(inspected + 1); }
                catch (Exception error) when (ReadFailure(error)) { break; }
                inspected++;
                if (kind == ObjectKind.Linked) linked++;
                if (kind == ObjectKind.Container) containers++;
            }
            SummarizeObjects(checks, title, total, inspected, linked, containers, null);
        }

        private static void SummarizeObjects(List<SubmissionCheck> checks, string title, int total, int inspected,
            int linked, int containers, string reason)
        {
            if (linked > 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Attention, title,
                    $"发现 {linked} 个外链图片、链接对象或在线视频。请核对稿件脱离源文件后能否完整显示。"));
            if (reason != null || inspected < total || containers > 0)
            {
                string note = containers > 0 ? $"其中 {containers} 个组合或画布未展开。" : "";
                checks.Add(new SubmissionCheck(SubmissionLevel.Unknown, linked > 0 ? title + "检查范围" : title,
                    $"{reason}仅核对了 {inspected}/{total} 个顶层对象。{note}请人工核对其余内容及外链依赖。"));
            }
            else if (linked == 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Info, title, total == 0 ? "正文无此类对象。" :
                    $"已核对 {total} 个顶层对象，未发现常见外链类型。不检查域链接、超链接或图表数据源。"));
        }
    }
}
