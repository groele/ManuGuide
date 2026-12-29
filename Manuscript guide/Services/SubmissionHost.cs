using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // Called on Word's owning STA. No range or other COM object escapes this call.
    internal static class SubmissionHost
    {
        internal const string BodyTitle = "正文读取范围";
        internal const string SavedTitle = "保存状态";
        internal const string RevisionTitle = "正文未决修订";
        internal const string TrackingTitle = "修订开关";
        internal const string CommentTitle = "文档批注";
        internal const string BookmarkTitle = "校对标记书签";
        internal const string InlineTitle = "正文行内对象";
        internal const string FloatingTitle = "正文浮动对象";
        internal const int ObjectLimit = 32;
        private const int ObjectMilliseconds = 80;
        private static readonly char[] FieldMarkers = { '\u0013', '\u0014', '\u0015' };

        internal static List<SubmissionCheck> Inspect(Word.Document doc, out string text) =>
            Inspect(doc, out text, false);

        internal static List<SubmissionCheck> Inspect(Word.Document doc, out string text, bool blindReview)
        {
            var rows = Capture(doc, out text, blindReview, out var metadata);
            if (metadata != null) rows.Add(metadata.Result.GetAwaiter().GetResult());
            return rows;
        }

        internal sealed class PendingIdentity
        {
            internal string Path;
            internal Task<SubmissionCheck> Result;
        }

        // Export-only snapshot. Never retain an RCW or use old values on a new pass.
        // A change can leave the visible text identical (comments, track changes,
        // saving the document, toggling the privacy option or adding a bookmark).
        internal sealed class ExportState
        {
            internal bool? Saved, Tracking, Privacy;
            internal int? Revisions, Comments, Bookmarks, Paragraphs, Tables;

            internal static bool Matches<T>(T? observed, Func<T> current) where T : struct, IEquatable<T>
            {
                // An unavailable property is already marked unknown in the report.
                if (!observed.HasValue) return true;
                try { return observed.Value.Equals(current()); }
                catch (Exception error) when (ReadFailure(error)) { return false; }
            }

            internal bool IsCurrent(Word.Document doc) =>
                Matches(Saved, () => doc.Saved) &&
                Matches(Tracking, () => doc.TrackRevisions) &&
                Matches(Privacy, () => doc.RemovePersonalInformation) &&
                Matches(Revisions, () => doc.Revisions.Count) &&
                Matches(Comments, () => doc.Comments.Count) &&
                Matches(Bookmarks, () => doc.Bookmarks.Count) &&
                Matches(Paragraphs, () => doc.Paragraphs.Count) &&
                Matches(Tables, () => doc.Tables.Count);
        }

        // Two aggregate reads only. Never enumerate paragraphs, cells or formatting runs on the STA.
        private static DocumentEvidence Structure(Word.Document doc, ExportState export)
        {
            int? Count(Func<int> get)
            {
                try { int value = get(); return value < 0 ? (int?)null : value; }
                catch (Exception error) when (ReadFailure(error)) { return null; }
            }
            int? paragraphs = Count(() => doc.Paragraphs.Count);
            int? tables = Count(() => doc.Tables.Count);
            if (export != null) { export.Paragraphs = paragraphs; export.Tables = tables; }
            return new DocumentEvidence("Word", paragraphs, tables, null, null, null, null, null);
        }

        internal static string ReadVisibleText(Word.Document doc)
        {
            // Document.Content already returns a new range for this read. Never
            // change the active selection, the window or the caller's ranges.
            var body = doc.Content;
            var mode = body.TextRetrievalMode;
            mode.IncludeFieldCodes = false;
            mode.IncludeHiddenText = false;
            var value = body.Text;
            if (value == null || value.IndexOfAny(FieldMarkers) >= 0)
                throw new InvalidOperationException("未能读取主文档的可见域结果。");
            return value;
        }

        internal static List<SubmissionCheck> Capture(Word.Document doc, out string text,
            bool blindReview, out PendingIdentity metadata, bool deferObjects = false, ExportState export = null)
        {
            PendingIdentity pending = null;
            var checks = new List<SubmissionCheck>(blindReview ? 10 : 8);
            string visible = null;
            void Read(string title, Action action)
            {
                if (doc != null)
                {
                    try { action(); return; }
                    catch (Exception error) when (ReadFailure(error)) { }
                }
                checks.Add(new SubmissionCheck(SubmissionLevel.Unknown, title,
                    title == IdentityTitle || title == PrivacyTitle ? ManualProperties :
                    "未能从 Word 读取此项，请在文档中核对。"));
            }

            Read(BodyTitle, () =>
            {
                // Never enumerate or update individual fields.
                visible = ReadVisibleText(doc);
                var evidence = Structure(doc, export);
                checks.Add(new SubmissionCheck(evidence.Paragraphs.HasValue && evidence.Tables.HasValue
                    ? SubmissionLevel.Info : SubmissionLevel.Unknown, BodyTitle,
                    evidence.Summary + "含参考文献和域结果，排除隐藏文字、页眉页脚及脚注。未决修订可能影响统计。题注样式和语言标记请在保存后用多文件核对查看。"));
            });
            text = visible;

            // Capture once for this pass only. An unavailable state must never
            // authorize a disk inspection. The pane rechecks after awaits.
            bool? savedToFile = null;
            Read(SavedTitle, () =>
            {
                bool saved = doc.Saved;
                if (export != null) export.Saved = saved;
                bool hasPath = !string.IsNullOrWhiteSpace(doc.Path);
                savedToFile = saved && hasPath;
                checks.Add(new SubmissionCheck(savedToFile.Value ? SubmissionLevel.Info : SubmissionLevel.Review,
                    SavedTitle, !hasPath ? "文档尚未另存为文件，请核对要上传的版本。" :
                    saved ? "Word 显示当前版本已保存。未核实云端同步状态。" :
                    "存在未保存的更改，请核对要上传的版本。"));
            });
            // Start the bounded metadata read while Word is gathering other state.
            if (blindReview)
            {
                Read(IdentityTitle, () =>
                {
                    if (!savedToFile.HasValue)
                    {
                        checks.Add(UnknownProperties());
                        return;
                    }
                    if (!savedToFile.Value)
                    {
                        checks.Add(new SubmissionCheck(SubmissionLevel.Unknown, IdentityTitle,
                            "含未保存内容，磁盘副本不能代表当前文档。" + ManualProperties));
                        return;
                    }
                    string path = doc.FullName;
                    pending = new PendingIdentity { Path = path, Result = ReadIdentityAsync(path) };
                });
                Read(PrivacyTitle, () =>
                {
                    bool enabled = doc.RemovePersonalInformation;
                    if (export != null) export.Privacy = enabled;
                    checks.Add(new SubmissionCheck(enabled ? SubmissionLevel.Info : SubmissionLevel.Review,
                        PrivacyTitle, enabled ? "已开启此选项，仍需复核实际投稿文件。" :
                        "未开启此选项。请用 Word 的“检查文档”复核个人信息。"));
                });
            }
            Read(RevisionTitle, () =>
            {
                int count = doc.Revisions.Count;
                if (export != null) export.Revisions = count;
                checks.Add(new SubmissionCheck(count > 0 ? SubmissionLevel.Attention : SubmissionLevel.Info,
                    RevisionTitle, $"正文有 {count} 处未决修订。仅统计主文档，其他区域请另行核对。"));
            });
            Read(TrackingTitle, () =>
            {
                bool enabled = doc.TrackRevisions;
                if (export != null) export.Tracking = enabled;
                checks.Add(new SubmissionCheck(enabled ? SubmissionLevel.Review : SubmissionLevel.Info,
                    TrackingTitle, enabled ? "修订已开启，继续编辑时可能留下修改记录。" :
                    "修订已关闭。关闭开关不会移除已有修订。"));
            });
            Read(CommentTitle, () =>
            {
                int count = doc.Comments.Count;
                if (export != null) export.Comments = count;
                checks.Add(new SubmissionCheck(count > 0 ? SubmissionLevel.Attention : SubmissionLevel.Info,
                    CommentTitle, $"Word 报告 {count} 条批注。" + (count > 0 ? "请核对当前提交版本是否应保留批注。" : "")));
            });
            Read(BookmarkTitle, () =>
            {
                var bookmarks = doc.Bookmarks;
                int count = bookmarks.Count;
                if (export != null) export.Bookmarks = count;
                AddBookmarks(checks, count, () =>
                {
                    object type = Word.WdReferenceType.wdRefTypeBookmark;
                    return doc.GetCrossReferenceItems(ref type) as Array;
                }, i => bookmarks[i].Name);
            });
            if (!deferObjects) Read(InlineTitle, () =>
            {
                var items = doc.InlineShapes;
                AddObjects(checks, InlineTitle, items.Count, i => Classify(items[i].Type));
            });
            if (!deferObjects) Read(FloatingTitle, () =>
            {
                var items = doc.Shapes;
                AddObjects(checks, FloatingTitle, items.Count, i => Classify(items[i].Type));
            });
            metadata = pending;
            return checks;
        }

        internal const string IdentityTitle = "文档作者属性";
        internal const string PrivacyTitle = "保存时删除个人信息";
        internal const string EmailTitle = SubmissionBlind.EmailTitle;
        internal const string OrcidTitle = SubmissionBlind.OrcidTitle;
        internal const string AffiliationTitle = SubmissionBlind.AffiliationTitle;
        private const string ManualProperties = "请在投稿副本中打开“文件 → 信息 → 检查问题 → 检查文档”，核对文档属性和个人信息。";
        private const int CoreLimit = 65536;
        private static readonly SemaphoreSlim MetadataReader = new SemaphoreSlim(1, 1);

        private static SubmissionCheck UnknownProperties() => new SubmissionCheck(SubmissionLevel.Unknown,
            IdentityTitle, "未能核验已保存的本机 Word 文件属性。" + ManualProperties);

        // Some Word builds dirty the open original when BuiltInDocumentProperties
        // is requested. Inspect only the saved local package, never the live collection.
        private static async Task<SubmissionCheck> ReadIdentityAsync(string path)
        {
            if (!IsLocalPackageName(path) || !MetadataReader.Wait(0)) return UnknownProperties();
            // Pass no Word objects to the worker. A late read cannot publish
            // results or accumulate further queued requests behind a slow disk.
            var pending = Task.Run(() =>
            {
                try { return ReadLocalProperties(path); }
                catch (Exception error) when (!(error is OutOfMemoryException)) { return UnknownProperties(); }
                finally { MetadataReader.Release(); }
            });
            if (await Task.WhenAny(pending, Task.Delay(150)).ConfigureAwait(false) != pending)
                return UnknownProperties();
            return await pending.ConfigureAwait(false);
        }

        internal static bool IsLocalPackageName(string path)
        {
            if (string.IsNullOrEmpty(path) || path.Length < 4 || path[1] != ':' ||
                (path[2] != '\\' && path[2] != '/') || !char.IsLetter(path[0]) || path.IndexOf(':', 2) >= 0)
                return false;
            return path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".docm", StringComparison.OrdinalIgnoreCase);
        }

        private static SubmissionCheck ReadLocalProperties(string path)
        {
            path = Path.GetFullPath(path);
            string root = Path.GetPathRoot(path);
            if (new DriveInfo(root).DriveType != DriveType.Fixed) return UnknownProperties();
            foreach (string variable in new[] { "OneDrive", "OneDriveCommercial", "OneDriveConsumer" })
            {
                string cloud = Environment.GetEnvironmentVariable(variable);
                if (!string.IsNullOrEmpty(cloud) &&
                    path.StartsWith(cloud.TrimEnd('\\', '/') + "\\", StringComparison.OrdinalIgnoreCase))
                    return UnknownProperties();
            }

            // Check ancestors before descendants to avoid following junctions
            // and cloud placeholders. Never open external package relationships.
            const FileAttributes unavailable = FileAttributes.Offline | FileAttributes.ReparsePoint |
                (FileAttributes)0x40000 | (FileAttributes)0x400000;
            string current = root;
            foreach (string part in path.Substring(root.Length).Split('\\'))
            {
                current = Path.Combine(current, part);
                if ((File.GetAttributes(current) & unavailable) != 0) return UnknownProperties();
            }

            var stamp = File.GetLastWriteTimeUtc(path);
            using (var file = new FileStream(path, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete, 4096, FileOptions.RandomAccess))
            {
                if (file.Length > 64L * 1024 * 1024) return UnknownProperties();
                using (var zip = new ZipArchive(file, ZipArchiveMode.Read))
                {
                    var core = zip.GetEntry("docProps/core.xml");
                    if (core == null || core.Length > CoreLimit || core.CompressedLength > CoreLimit)
                        return UnknownProperties();
                    using (var stream = core.Open())
                    {
                        var result = InspectCoreProperties(stream);
                        return stamp == File.GetLastWriteTimeUtc(path) ? result : UnknownProperties();
                    }
                }
            }
        }

        internal static SubmissionCheck InspectCoreProperties(Stream source)
        {
            const string cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
            const string dc = "http://purl.org/dc/elements/1.1/";
            bool author = false, editor = false;
            try
            {
                using (var reader = XmlReader.Create(source, new XmlReaderSettings
                {
                    XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit,
                    IgnoreWhitespace = true, MaxCharactersInDocument = CoreLimit
                }))
                {
                    if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "coreProperties" ||
                        reader.NamespaceURI != cp) return UnknownProperties();
                    while (reader.Read())
                    {
                        if (reader.Depth != 1 || reader.NodeType != XmlNodeType.Element || reader.IsEmptyElement) continue;
                        bool creator = reader.LocalName == "creator" && reader.NamespaceURI == dc;
                        if (!creator && !(reader.LocalName == "lastModifiedBy" && reader.NamespaceURI == cp)) continue;
                        // Check for content without copying the identifying value.
                        using (var property = reader.ReadSubtree())
                            while (property.Read())
                            {
                                if (property.NodeType != XmlNodeType.Text && property.NodeType != XmlNodeType.CDATA) continue;
                                if (creator) author = true;
                                else editor = true;
                            }
                    }
                }
            }
            catch (Exception error) when (error is XmlException || error is IOException || error is InvalidDataException)
            {
                return UnknownProperties();
            }
            if (!author && !editor)
                return new SubmissionCheck(SubmissionLevel.Info, IdentityTitle,
                    "已保存副本的作者和最后保存者字段未见内容。未核验其他属性。");
            string fields = author && editor ? "作者及最后保存者" : author ? "作者" : "最后保存者";
            return new SubmissionCheck(SubmissionLevel.Attention, IdentityTitle, fields + "字段有内容。" + ManualProperties);
        }

        internal static List<SubmissionCheck> InspectBlindText(string text) =>
            SubmissionBlind.InspectBlindText(text, CancellationToken.None);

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

        private static bool ReadFailure(Exception error) =>
            error is COMException || error is InvalidComObjectException || error is InvalidOperationException ||
            error is InvalidCastException || error is ArgumentException || error is NotSupportedException ||
            error is NullReferenceException || error is UnauthorizedAccessException;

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
