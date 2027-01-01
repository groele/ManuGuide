using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Threading;
using Microsoft.Office.Interop.Word;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static partial class ProtectedRangeService
    {
        private static readonly string[] ReferenceBookmarkPrefixes =
        {
            "ZOTERO_BKM_",
            "ZOTERO_TEMP",
            "ZOTERO_BIBL",
            "MENDELEY_",
            "CSL_CITATION",
            "CSL_BIBLIOGRAPHY",
            "EN_CITE",
            "EN_REFLIST",
            "REFWORKS_",
            "READCUBE_",
            "PAPERS_",
            "JABREF_",
            "CITAVI_"
        };

        private static readonly string[] ReferenceControlMarkers =
        {
            "MENDELEY",
            "ZOTERO",
            "CSL_CITATION",
            "CSL_BIBLIOGRAPHY",
            "ENDNOTE",
            "REFWORKS",
            "CITAVI",
            "JABREF",
            "READCUBE",
            "PAPERPILE",
            "CITATION",
            "BIBLIOGRAPHY"
        };

        internal static bool IsReferenceBookmarkName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            string trimmed = name.TrimStart();
            foreach (string prefix in ReferenceBookmarkPrefixes)
            {
                if (trimmed.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        internal static bool IsProtectedContentControlMetadata(
            string tag,
            string title,
            bool lockContents,
            string controlTypeName,
            bool protectReferences,
            bool protectFormulae,
            out string source)
        {
            if (lockContents)
            {
                source = "locked-content-control";
                return true;
            }

            string combined = ((tag ?? string.Empty) + "\n" + (title ?? string.Empty)).ToUpperInvariant();
            string typeName = controlTypeName ?? string.Empty;

            if (protectFormulae &&
                (typeName.IndexOf("Equation", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 combined.Contains("EQUATION") ||
                 combined.Contains("FORMULA")))
            {
                source = "formula-content-control";
                return true;
            }

            if (protectReferences)
            {
                if (typeName.IndexOf("Bibliography", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    typeName.IndexOf("Citation", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    source = "citation-content-control";
                    return true;
                }
                foreach (string marker in ReferenceControlMarkers)
                {
                    if (combined.Contains(marker))
                    {
                        source = "citation-content-control";
                        return true;
                    }
                }
            }

            source = null;
            return false;
        }

        private static void TryCollectContentControlAndBookmarkRanges(
            Document doc,
            int contentStart,
            int contentEnd,
            bool protectReferences,
            bool protectFormulae,
            List<ProtectedTextRange> ranges)
        {
            try
            {
                var controls = doc.ContentControls;
                int controlCount = controls.Count;
                for (int i = 1; i <= controlCount; i++)
                {
                    var cc = controls[i];
                    if (IsProtectedContentControlMetadata(
                            cc.Tag,
                            cc.Title,
                            cc.LockContents,
                            cc.Type.ToString(),
                            protectReferences,
                            protectFormulae,
                            out string source))
                    {
                        var r = cc.Range;
                        if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                            r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                        {
                            ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = source });
                        }
                    }
                }
            }
            catch
            {
            }

            if (!protectReferences) return;
            try
            {
                var bookmarks = doc.Bookmarks;
                int bookmarkCount = bookmarks.Count;
                for (int i = 1; i <= bookmarkCount; i++)
                {
                    var bm = bookmarks[i];
                    if (!IsReferenceBookmarkName(bm.Name)) continue;
                    var r = bm.Range;
                    if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                        r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                    {
                        ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = "reference-bookmark" });
                    }
                }
            }
            catch
            {
            }
        }

        private static async Task CollectContentControlAndBookmarkRangesAsync(
            Document doc,
            int contentStart,
            int contentEnd,
            bool protectReferences,
            bool protectFormulae,
            List<ProtectedTextRange> ranges,
            CancellationToken cancellationToken,
            ICollection<string> warnings)
        {
            try
            {
                var controls = doc.ContentControls;
                int controlCount = controls.Count;
                Stopwatch sliceWatch = Stopwatch.StartNew();
                for (int i = 1; i <= controlCount; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var cc = controls[i];
                    if (IsProtectedContentControlMetadata(
                            cc.Tag,
                            cc.Title,
                            cc.LockContents,
                            cc.Type.ToString(),
                            protectReferences,
                            protectFormulae,
                            out string source))
                    {
                        var r = cc.Range;
                        if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                            r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                        {
                            ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = source });
                        }
                    }
                    if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                    {
                        await YieldToWordAsync(cancellationToken);
                        sliceWatch.Restart();
                    }
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                warnings?.Add("内容控件保护区索引未完整建立：" + ex.Message);
            }

            if (!protectReferences) return;
            try
            {
                var bookmarks = doc.Bookmarks;
                int bookmarkCount = bookmarks.Count;
                Stopwatch sliceWatch = Stopwatch.StartNew();
                for (int i = 1; i <= bookmarkCount; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var bm = bookmarks[i];
                    if (IsReferenceBookmarkName(bm.Name))
                    {
                        var r = bm.Range;
                        if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                            r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                        {
                            ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = "reference-bookmark" });
                        }
                    }
                    if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                    {
                        await YieldToWordAsync(cancellationToken);
                        sliceWatch.Restart();
                    }
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                warnings?.Add("文献书签保护区索引未完整建立：" + ex.Message);
            }
        }
    }
}
