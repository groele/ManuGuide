using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunAuditRemediationTests()
        {
            Run("DataValueScanner blocks dimension/orbital/decade/CAS/span-edge false positives and catches em-dash ranges", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    AssertEqual(0, ScanText("data", "Dimensions are 2 x 100 µm, 4 x 1000 rpm, and 2 x 1024 pixels.").Count(i => i.Subtype == "ScientificNotation"),
                        "ordinary multiplication misclassified as scientific notation");
                    AssertTrue(ScanText("data", "Density is 5.2x10^12 and 1.5*10⁻⁴.").Count(i => i.Subtype == "ScientificNotation") == 2,
                        "valid scientific notation lost");

                    AssertEqual(0, ScanText("data", "In the 1990s and 2020s, XPS C 1s and O 1s peaks on 3M tape at 10pm; see Fig. 1A and 2A.").Count(i => i.Subtype == "ValueUnitSpacing"),
                        "decade, orbital, brand, time or compound figure falsely flagged");

                    var emRange = ScanText("data", "Temperature range 10—300 K.").Where(i => i.Subtype == "RangeEnDash").ToList();
                    AssertTrue(emRange.Count == 1 && emRange[0].RecommendFix == "10–300", "tight em-dash range missed");

                    var fromMultiSpace = ScanText("data", "varies from  10-20 K");
                    AssertTrue(fromMultiSpace.Count(i => i.Subtype == "RangeExpression") == 1 &&
                        fromMultiSpace.Count(i => i.Subtype == "RangeEnDash") == 0, "multi-space from-range duplicated");

                    AssertEqual(0, ScanText("data", "Ethanol (CAS 64-17-5), pp. 120-135 in ref.").Count(i => i.Subtype == "RangeEnDash"),
                        "CAS number or page range falsely flagged");

                    // NegativeNumberRegex must not treat a ScannableSpan slice edge after a protected span as start-of-line.
                    const string afterFormula = "X-1,4-glucan";
                    var snap = CreateSnapshot(afterFormula, new SnapshotTextSpan { Start = 1, End = afterFormula.Length });
                    using (DocumentScanContext.Begin(null, snap))
                        AssertEqual(0, new DataValueScanner().Scan(null).Count(i => i.Subtype == "NegativeMinusSign"),
                            "hyphen after protected span misclassified as standalone negative number");
                }
            });

            Run("PunctuationScanner preserves Chinese prose and scientific locants/ratios", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    AssertEqual(0, ScanText("punc", "在 300 K 下测得 MoS2 的 PL 谱，如图 1 所示。").Count(i => i.RuleId == "punc.fullwidth_punctuation" || i.Subtype.StartsWith("全角")),
                        "Chinese punctuation inside mixed prose corrupted");
                    AssertTrue(ScanText("punc", "The sample shows high mobility，and stability。").Count >= 2,
                        "English full-width punctuation missed");
                    AssertEqual(0, ScanText("punc", "N,N-dimethylformamide, D,L-alanine, C:N ratio, MoS2:WSe2, arXiv:cond-mat.").Count(i => i.Subtype == "MissingSpaceAfterPunctuation"),
                        "scientific locant/ratio/identifier punctuation broken");
                }
            });

            Run("SubscriptScanner protects snake_case, URLs, kilobytes and biomedical acronyms while keeping real formulas", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings { UseNativeSubscript = true }))
                {
                    AssertEqual(0, ScanText("sub", "Variables p_value, batch_size, train_validation_loss, x_{1 and https://github.com/org/my_repo_name.")
                        .Count(i => i.Subtype == "LaTeXStyleClean"), "snake_case, unbalanced brace or URL corrupted");
                    AssertEqual(0, ScanText("sub", "Memory usage was 256 kB and 10 kB.").Count(i => i.Subtype == "DescriptiveSubscript"),
                        "kilobyte unit misclassified as Boltzmann constant");
                    AssertEqual(0, ScanText("sub", "Strains HIV1, HPV16, H1N1, CoV2, IC50, PC1, PC2, SP2, UV2, NF1.")
                        .Count(i => i.Subtype == "ChemicalSubscriptMissing"), "non-chemical acronym misclassified as chemical formula");
                    AssertTrue(ScanText("sub", "Film Al2O3 has E_g and V_{th}.").Count >= 3, "valid chemical/LaTeX subscripts lost");
                }
            });

            Run("ItalicsScanner matches abbreviated Latin phrases and respects ContentStart on protected ranges", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    const string text = "Smith et al. (2024) used e.g., i.e., vs. and ca. 300 K.";
                    var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                    var italic = new FormattingIndex();
                    italic.AddRange(0, text.Length);
                    italic.SortAndMerge();
                    snap.Italics = italic;
                    using (DocumentScanContext.Begin(null, snap))
                    {
                        var found = new ItalicsScanner().Scan(null).Where(i => i.Subtype == "LatinUpright")
                            .Select(i => i.OriginalText).ToArray();
                        AssertTrue(found.SequenceEqual(new[] { "et al.", "e.g.", "i.e.", "vs.", "ca." }),
                            "abbreviated Latin phrases missed: " + string.Join(", ", found));
                    }

                    // Non-zero ContentStart must align with ProtectedRangeIndex document coordinates.
                    var shifted = CreateSnapshot("300K", new SnapshotTextSpan { End = 4 });
                    shifted.ContentStart = 100;
                    shifted.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange> { new ProtectedTextRange { Start = 100, End = 104, Source = "word-field" } });
                    using (DocumentScanContext.Begin(null, shifted))
                        AssertEqual(0, new DataValueScanner().Scan(null).Count, "ContentStart offset mismatch bypassed protection");
                }
            });

            Run("WordingGrammar, DashSpacing and Capitalization scanners preserve sentence case, mixed spacing and definition bounds", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var wording = ScanText("word", "In order to verify this, As is shown in Fig. 1, the data is valid.");
                    AssertEqual("To", wording.Single(i => i.Subtype == "RedundantInOrderTo").RecommendFix, "sentence-initial In order to lowercased");
                    AssertEqual("As shown in", wording.Single(i => i.Subtype == "RedundantAsIsShown").RecommendFix, "sentence-initial As is shown in lowercased");

                    var dash = ScanText("dash", "在300K下测试了薄膜性能");
                    AssertTrue(dash.Any(i => i.OriginalText == "在3") && dash.Any(i => i.OriginalText == "K下"),
                        "mixed spacing near unit suppressed by overly broad exclusion window");

                    var cap = ScanText("cap", "We used scanning electron microscopy (SEM) and again scanning electron microscopy (SEM). See table\r1 and table S1.");
                    var redundant = cap.Single(i => i.Subtype == "RedundantDefinition");
                    AssertEqual("scanning electron microscopy (SEM)", redundant.OriginalText, "greedy prefix leaked into acronym definition");
                    var refs = cap.Where(i => i.Subtype == "CrossRefCapitalization").Select(i => i.OriginalText).ToArray();
                    AssertTrue(refs.SequenceEqual(new[] { "table S1" }), "cross-ref matched across newline or missed supplementary label");
                }
            });

            Run("ProtectedRangeService isolates $$ blocks, currency pairs, EQ fields and table Reference headers", () =>
            {
                var ranges = new List<ProtectedTextRange>();
                const string text = "$$a$$ and 300K $$b$$\rIt costs $12 compared to $450.\rReference\a\rBody 300K\rReferences\r[1] Test.";
                ProtectedRangeService.CompleteTextProtection(ranges, text, 0, true, true, CancellationToken.None);
                var index = new ProtectedRangeIndex(ranges);
                int first300 = text.IndexOf("300K", StringComparison.Ordinal);
                int body300 = text.LastIndexOf("300K", StringComparison.Ordinal);
                int compared = text.IndexOf("compared", StringComparison.Ordinal);
                int refItem = text.IndexOf("[1]", StringComparison.Ordinal);
                AssertTrue(!index.Intersects(first300, first300 + 4), "prose between $$ blocks swallowed");
                AssertTrue(!index.Intersects(compared, compared + 8), "prose between currency $ swallowed");
                AssertTrue(!index.Intersects(body300, body300 + 4), "table cell Reference blinded manuscript");
                AssertTrue(index.Intersects(refItem, refItem + 3), "real References section not protected");
                AssertTrue(ProtectedRangeService.IsFormulaCode(" EQ \\f(1,2)") &&
                    !ProtectedRangeService.IsFormulaCode(" SEQ Figure \\* ARABIC"), "EQ field classification wrong");
            });

            Run("Orphaned lock files recover automatically in SettingsStore and BackupDetails", () =>
            {
                string dir = Path.Combine(Path.GetTempPath(), "mg-lock-recover-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(dir);
                try
                {
                    string settingsPath = Path.Combine(dir, "settings-v4.json");
                    File.WriteAllBytes(settingsPath + ".lock", Array.Empty<byte>());
                    var saved = SettingsStore.Commit(settingsPath, new PluginSettings(), null);
                    AssertTrue(saved != null && File.Exists(settingsPath) && !File.Exists(settingsPath + ".lock"),
                        "SettingsStore permanently deadlocked on orphaned lock file");

                    string backupDir = Path.Combine(dir, "backup");
                    Directory.CreateDirectory(backupDir);
                    File.WriteAllBytes(Path.Combine(backupDir, "write.lock"), Array.Empty<byte>());
                    using (BackupDetails.Lock(backupDir)) { }
                    AssertTrue(!File.Exists(Path.Combine(backupDir, "write.lock")),
                        "BackupDetails.Lock permanently deadlocked on orphaned write.lock");
                }
                finally { try { Directory.Delete(dir, true); } catch { } }
            });

            Run("DocxPrivacy and HeaderFooterPrivacy catch extended metadata, footnotes, links, textboxes and header revisions", () =>
            {
                const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                const string rels = "http://schemas.openxmlformats.org/package/2006/relationships";
                using (var buffer = new MemoryStream())
                {
                    using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, true))
                    {
                        void Put(string name, string xml)
                        {
                            using (var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)))
                                writer.Write(xml);
                        }
                        Put("docProps/app.xml", "<Properties xmlns='http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'><Company>SECRET Lab</Company><Template>SECRET.dotm</Template></Properties>");
                        Put("docProps/custom.xml", "<Properties xmlns='http://schemas.openxmlformats.org/officeDocument/2006/custom-properties'><property fmtid='{D5CDD505-2E9C-101B-9397-08002B2CF9AE}' pid='2' name='AuthorId'><vt:lpwstr xmlns:vt='http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'>SECRET</vt:lpwstr></property></Properties>");
                        Put("word/commentsExtended.xml", "<w15:commentsEx xmlns:w15='http://schemas.microsoft.com/office/word/2012/wordml'><w15:commentEx w15:paraId='00000001'/></w15:commentsEx>");
                        Put("word/settings.xml", $"<w:settings xmlns:w='{w}'><w:docVars><w:docVar w:name='EN' w:val='C:\\Users\\SECRET\\lib.enl'/></w:docVars></w:settings>");
                        Put("word/_rels/settings.xml.rels", $"<Relationships xmlns='{rels}'><Relationship Id='rId1' Type='{r}/attachedTemplate' Target='file:///C:/Users/SECRET/lab.dotm' TargetMode='External'/></Relationships>");
                        Put("word/footnotes.xml", $"<w:footnotes xmlns:w='{w}'><w:footnote w:id='1'><w:p><w:r><w:t>Contact SECRET@example.org</w:t></w:r></w:p></w:footnote></w:footnotes>");
                        Put("word/_rels/document.xml.rels", $"<Relationships xmlns='{rels}'><Relationship Id='rId1' Type='{r}/hyperlink' Target='file:///C:/Users/SECRET/data.xlsx' TargetMode='External'/></Relationships>");
                        Put("word/document.xml", $"<w:document xmlns:w='{w}'><w:body><w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Corresponding author: SECRET@example.org</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p></w:body></w:document>");
                        Put("word/header1.xml", $"<w:hdr xmlns:w='{w}'><w:p><w:ins w:id='1' w:author='SECRET Author'><w:r><w:t>Running head</w:t></w:r></w:ins></w:p></w:hdr>");
                        Put("word/_rels/header1.xml.rels", $"<Relationships xmlns='{rels}'><Relationship Id='rId1' Type='{r}/hyperlink' Target='file:///C:/Users/SECRET/ref.pdf' TargetMode='External'/></Relationships>");
                    }
                    buffer.Position = 0;
                    using (var zip = new ZipArchive(buffer, ZipArchiveMode.Read, true))
                    {
                        var docRows = DocxPrivacy.Inspect(zip, CancellationToken.None);
                        var hfRows = HeaderFooterPrivacy.Inspect(zip, CancellationToken.None);
                        var all = docRows.Concat(hfRows).ToList();
                        var report = new PackageResult(1, 1, all).ToHtml();
                        AssertTrue(!report.Contains("SECRET"), "private value leaked in extended privacy report");
                        foreach (string title in new[] { "扩展文档属性", "自定义文档属性", "批注扩展记录", "文档设置与模板线索",
                            "脚注或尾注身份线索", "正文超链接身份线索", "文本框身份线索", "页眉身份线索" })
                            AssertTrue(all.Any(x => x.Level == "Review" && x.Title == title), "missing privacy finding: " + title);
                    }
                }
            });

            Run("ManuscriptWordCounts resets structured-abstract boundary across bilingual abstracts", () =>
            {
                const string bilingual =
                    "摘要\r方法\r中文摘要方法说明。\r关键词：材料；器件\r" +
                    "Abstract\rEnglish summary paragraph without keywords.\r" +
                    "Results\rThis main body section contains twenty distinct English words to verify main body counting works reliably after a bilingual abstract.\r" +
                    "Discussion\rFurther analysis of the measured experimental data.\r" +
                    "References\r[1] Test, 2026.";
                var insights = ManuscriptInsights.Read(bilingual, false, false, CancellationToken.None);
                AssertTrue(insights.HasBody && insights.Total(ManuscriptInsights.Part.Main).Words >= 20,
                    "Results/Discussion swallowed into second abstract after bilingual abstract");
            });

            Run("ProtectedRangeService recognizes modern reference-manager ContentControls and bookmarks", () =>
            {
                foreach (string name in new[] { "ZOTERO_BKM_abc123", "MENDELEY_CITATION_1", "EN_CITE_2", "CSL_BIBLIOGRAPHY" })
                    AssertTrue(ProtectedRangeService.IsReferenceBookmarkName(name), "expected reference bookmark: " + name);
                foreach (string name in new[] { "Section1", "Fig1", "_Ref12345", "" })
                    AssertTrue(!ProtectedRangeService.IsReferenceBookmarkName(name), "unexpected reference bookmark: " + name);

                AssertTrue(ProtectedRangeService.IsProtectedContentControlMetadata("", "", true, "wdContentControlText", false, false, out string lockedSource)
                    && lockedSource == "locked-content-control", "locked content control not protected");
                AssertTrue(ProtectedRangeService.IsProtectedContentControlMetadata("MENDELEY_CITATION_v3", "", false, "wdContentControlRichText", true, false, out string mendeleySource)
                    && mendeleySource == "citation-content-control", "Mendeley content control not protected");
                AssertTrue(ProtectedRangeService.IsProtectedContentControlMetadata("ZOTERO_ITEM", "", false, "wdContentControlRichText", true, false, out string zoteroSource)
                    && zoteroSource == "citation-content-control", "Zotero content control not protected");
                AssertTrue(ProtectedRangeService.IsProtectedContentControlMetadata("", "", false, "wdContentControlBibliography", true, false, out string bibSource)
                    && bibSource == "citation-content-control", "Bibliography content control not protected");
                AssertTrue(ProtectedRangeService.IsProtectedContentControlMetadata("", "", false, "wdContentControlCitation", true, false, out string citeSource)
                    && citeSource == "citation-content-control", "Citation content control not protected");
                AssertTrue(ProtectedRangeService.IsProtectedContentControlMetadata("", "Equation 1", false, "wdContentControlRichText", false, true, out string eqSource)
                    && eqSource == "formula-content-control", "Equation content control not protected");
                AssertTrue(!ProtectedRangeService.IsProtectedContentControlMetadata("body_note", "Introduction", false, "wdContentControlRichText", true, true, out _),
                    "ordinary editable content control unexpectedly protected");
            });

            Run("ManuscriptIgnoreStore persists per-manuscript ignores across same-volume renames and filters matching issues", () =>
            {
                string root = Path.Combine(Path.GetTempPath(), "mg-ignore-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(root);
                try
                {
                    AssertTrue(!ManuscriptIgnoreStore.CanPersistForPath("Document1"), "unsaved document should not persist ignores");
                    string docPath = Path.Combine(root, "paper.docx");
                    string recovery = Path.Combine(root, "Recovery");
                    File.WriteAllBytes(docPath, new byte[] { 1, 2, 3, 4 });
                    AssertTrue(ManuscriptIgnoreStore.CanPersistForPath(docPath), "saved local docx should persist ignores");

                    // Register file identity so same-volume rename preserves the ignore store key.
                    var identity = BackupIdentity.Resolve(docPath, recovery);
                    identity.Remember();

                    var itemUpper = new IssueItem { RuleId = "data.unit_spacing", Subtype = "UnitSpace", OriginalText = "mL" };
                    var itemLower = new IssueItem { RuleId = "data.unit_spacing", Subtype = "UnitSpace", OriginalText = "ml" };
                    var itemDifferentRule = new IssueItem { RuleId = "cap.casing_consistency", Subtype = "Casing", OriginalText = "mL" };
                    AssertTrue(ManuscriptIgnoreStore.Add(docPath, itemUpper, recovery), "initial add should succeed");
                    AssertTrue(!ManuscriptIgnoreStore.Add(docPath, itemUpper, recovery), "duplicate add should return false");
                    AssertEqual(1, ManuscriptIgnoreStore.Load(docPath, recovery).Count, "expected one persisted entry");

                    var batch = new List<IssueItem>
                    {
                        new IssueItem { RuleId = "DATA.UNIT_SPACING", OriginalText = "mL" },
                        itemLower,
                        itemDifferentRule
                    };
                    AssertEqual(1, ManuscriptIgnoreStore.FilterIgnored(docPath, batch, recovery), "only exact text + case-insensitive rule should match");
                    AssertEqual(2, batch.Count, "non-matching issues should remain");

                    string renamed = Path.Combine(root, "paper-renamed.docx");
                    File.Move(docPath, renamed);
                    AssertEqual(1, ManuscriptIgnoreStore.Load(renamed, recovery).Count, "same-volume rename should retain ignore list");
                    AssertTrue(ManuscriptIgnoreStore.Remove(renamed, "data.unit_spacing", "mL", recovery), "remove should delete existing entry");
                    AssertEqual(0, ManuscriptIgnoreStore.Load(renamed, recovery).Count, "ignore list should be empty after remove");

                    AssertTrue(ManuscriptIgnoreStore.Add(renamed, itemLower, recovery), "re-add after remove should succeed");
                    AssertEqual(1, ManuscriptIgnoreStore.Clear(renamed, recovery), "clear should return removed entry count");
                    AssertEqual(0, ManuscriptIgnoreStore.Load(renamed, recovery).Count, "ignore list should be empty after clear");
                }
                finally
                {
                    if (Directory.Exists(root)) Directory.Delete(root, true);
                }
            });

            Run("ManuscriptConsistencyScanner detects first-citation order, figure label style, unit variants and US/UK spelling mixes", () =>
            {
                // 1. First-citation order
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var outOfOrder = ScanText("consistency", "See Fig. 3 and then Fig. 1. Later Fig. 2 is shown.\rFigure 1. A\rFigure 2. B\rFigure 3. C\r");
                    var firstOrderHits = outOfOrder.Where(i => i.Subtype == "citation_first_order").Select(i => i.OriginalText).ToArray();
                    AssertTrue(firstOrderHits.SequenceEqual(new[] { "Fig. 1", "Fig. 2" }),
                        "expected Fig. 1 and Fig. 2 out-of-order, got: " + string.Join(", ", firstOrderHits));
                    AssertEqual(0, ScanText("consistency", "See Fig. 1, Fig. 2, and Fig. 3.\rFigure 1. A\rFigure 2. B\rFigure 3. C\r")
                        .Count(i => i.Subtype == "citation_first_order"), "ascending citations should not flag");
                }

                // 2. Mid-sentence figure label consistency
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var styleHits = ScanText("consistency", "Figure 1 shows the setup. As seen in Fig. 1 and Fig. 2, the trend in Figure 3 is clear.")
                        .Where(i => i.Subtype == "figure_label_consistency").ToArray();
                    AssertEqual(1, styleHits.Length, "only mid-sentence minority Figure 3 should flag");
                    AssertEqual("Figure", styleHits[0].OriginalText, "expected minority label Figure");
                    AssertTrue(styleHits[0].Desc.Contains("Fig."), "expected majority suggestion Fig.");
                }

                // 3. Unit variant consistency (plus XPS C 1s and decade 1990s guards)
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var unitHits = ScanText("consistency", "We added 5 mL, 10 mL, and 2 ml of solvent for 2 h, 4 h, and 3 hr.")
                        .Where(i => i.Subtype == "unit_variant_consistency").Select(i => i.OriginalText).ToArray();
                    AssertTrue(unitHits.Contains("ml") && unitHits.Contains("hr") && unitHits.Length == 2,
                        "expected ml and hr unit mismatches, got: " + string.Join(", ", unitHits));
                    AssertEqual(0, ScanText("consistency", "In the 1990s, C 1s peaks were measured after 2 sec and 4 sec in 5 mL and 10 mL for 2 h and 4 h.")
                        .Count(i => i.Subtype == "unit_variant_consistency"), "consistent units, decades and XPS orbitals should not flag");
                }

                // 4. US/UK spelling consistency
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var spellingHits = ScanText("consistency", "We analyze the behavior and characterize the color, whereas another group studied characterisation.")
                        .Where(i => i.Subtype == "spelling_variant_consistency").ToArray();
                    AssertEqual(1, spellingHits.Length, "only minority UK spelling should flag");
                    AssertEqual("characterisation", spellingHits[0].OriginalText, "expected characterisation hit");
                    AssertTrue(spellingHits[0].Desc.Contains("characterization"), "expected US counterpart suggestion");
                    AssertEqual(0, ScanText("consistency", "We analyze the behavior and characterize the color.")
                        .Count(i => i.Subtype == "spelling_variant_consistency"), "pure US spelling should not flag");
                    AssertEqual(0, ScanText("consistency", "We analyse the behaviour and characterise the colour.")
                        .Count(i => i.Subtype == "spelling_variant_consistency"), "pure UK spelling should not flag");
                }

                // 5. Individual rule switches
                var disabled = new PluginSettings();
                disabled.EnabledRules["consistency.citation_first_order"] = false;
                disabled.EnabledRules["consistency.figure_label_consistency"] = false;
                disabled.EnabledRules["consistency.unit_variant_consistency"] = false;
                disabled.EnabledRules["consistency.spelling_variant_consistency"] = false;
                using (SettingsManager.UseReadSnapshot(disabled))
                {
                    var combined = ScanText("consistency",
                        "Figure 1 shows it. See Fig. 3, Fig. 1, and Figure 2. Added 5 mL and 2 ml for 2 h and 3 hr. We analyze and characterise.");
                    AssertTrue(!combined.Any(i =>
                        i.Subtype == "citation_first_order" ||
                        i.Subtype == "figure_label_consistency" ||
                        i.Subtype == "unit_variant_consistency" ||
                        i.Subtype == "spelling_variant_consistency"),
                        "disabled internal consistency rule still fired");
                }
            });

            Run("ManuscriptConsistencyScanner detects main, supplementary and subfigure numbering omissions", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    // 1. Main, Supporting/SI, Chinese 支撑材料, and Extended Data citation sequence gaps
                    var mainGap = ScanText("consistency", "See Fig. 1 and Fig. 3.")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(mainGap.Length == 1 && mainGap[0].Desc.Contains("2"),
                        "expected main figure gap 2");

                    var siGap = ScanText("consistency", "See Supporting Fig. 1 and SI Fig. 3.")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(siGap.Length == 1 && siGap[0].Desc.Contains("S2"),
                        "expected Supporting/SI figure gap S2");

                    var cnSuppGap = ScanText("consistency", "见支撑材料图 1 与 支撑图 3。")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(cnSuppGap.Length == 1 && cnSuppGap[0].Desc.Contains("S2"),
                        "expected Chinese supporting figure gap S2");

                    var extGap = ScanText("consistency", "See Extended Data Fig. 1 and Extended Data Fig. 3.")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(extGap.Length == 1 && extGap[0].Desc.Contains("Extended Data 2"),
                        "expected Extended Data figure gap 2");

                    AssertEqual(0, ScanText("consistency", "See Supporting Fig. 1, SI Fig. 2, and Fig. S3.")
                        .Count(i => i.Subtype == "citation_sequence_gap"),
                        "consistent Supporting/SI/Fig. S series should not flag");

                    // 2. Subfigure / panel omissions in body and captions
                    var bodySubGap = ScanText("consistency", "As shown in Fig. 1a, c and Fig. S1(a), (b), (d), the results agree.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(bodySubGap.Any(i => i.Desc.Contains("Fig. 1") && i.Desc.Contains("(b)")) &&
                        bodySubGap.Any(i => i.Desc.Contains("Fig. S1") && i.Desc.Contains("(c)")),
                        "expected body subfigure gaps (b) for Fig. 1 and (c) for Fig. S1");

                    var cnSubGap = ScanText("consistency", "如图 1(a) 和图 1(c) 所示。")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(cnSubGap.Length == 1 && cnSubGap[0].Desc.Contains("(b)"),
                        "expected Chinese subfigure gap (b)");

                    var capSubGap = ScanText("consistency", "Figure 1. (a) SEM; (c) XRD.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(capSubGap.Length == 1 && capSubGap[0].Desc.Contains("(b)"),
                        "expected caption internal subfigure gap (b)");

                    var uncitedPanel = ScanText("consistency", "See Fig. 1a and Fig. 1b.\rFigure 1. (a) SEM; (b) TEM; (c) XPS.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(uncitedPanel.Length == 1 && uncitedPanel[0].Desc.Contains("(c)"),
                        "expected uncited caption panel (c)");

                    var missingPanelInCap = ScanText("consistency", "See Fig. 1a, b, d.\rFigure 1. (a) SEM; (b) TEM; (c) XPS.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(missingPanelInCap.Any(i => i.Desc.Contains("(d)")) &&
                        missingPanelInCap.Any(i => i.Desc.Contains("(c)")),
                        "expected caption-missing panel (d) and uncited panel (c)");

                    AssertEqual(0, ScanText("consistency", "See Fig. 1.\rFigure 1. (a) SEM; (b) TEM.")
                        .Count(i => i.Subtype == "subfigure_sequence"),
                        "whole-figure citation should not trigger uncited panel warnings");

                    AssertEqual(0, ScanText("consistency", "See Fig. 1(a–c) and Fig. S1a–d.\rFigure 1. (a) A; (b) B; (c) C.")
                        .Count(i => i.Subtype == "subfigure_sequence"),
                        "continuous panels should not flag");
                }

                // 3. Independent rule switches
                var disabled = new PluginSettings();
                disabled.EnabledRules["consistency.citation_sequence_gap"] = false;
                disabled.EnabledRules["consistency.subfigure_sequence"] = false;
                using (SettingsManager.UseReadSnapshot(disabled))
                {
                    var hits = ScanText("consistency", "See Fig. 1 and Fig. 3. Also Fig. 1a, c.\rFigure 1. (a) SEM; (c) XRD.");
                    AssertTrue(!hits.Any(i => i.Subtype == "citation_sequence_gap" || i.Subtype == "subfigure_sequence"),
                        "disabled omission rules still fired");
                }
            });

            Run("ManuscriptInsights builds 6-series figure/subfigure numbering board and renders interactive chips", () =>
            {
                const string sample =
                    "See Fig. 1(a), (b) and Fig. 3. Also check Supporting Fig. 1 and SI Fig. 3. See Extended Data Fig. 1.\r" +
                    "Figure 1. (a) SEM; (b) TEM; (c) XPS.\r" +
                    "Figure 3. Summary.\r" +
                    "Extended Data Figure 1. Overview.\r";
                var data = ManuscriptInsights.Read(sample, true, false, CancellationToken.None);
                AssertEqual(3, data.FigureBoards.Count, "expected 3 active series boards (main, supporting, extended data)");

                var mainBoard = data.FigureBoards.Single(b => b.SeriesName == "主图");
                AssertEqual(3, mainBoard.Slots.Count, "expected main slots 1, 2(gap), 3");
                AssertTrue(mainBoard.Slots[0].Number == 1 && mainBoard.Slots[0].Status == ManuscriptInsights.FigureSlotStatus.Warning &&
                    mainBoard.Slots[0].BadgeText == "子图!" && mainBoard.Slots[0].Subfigures.UncitedCaptionPanels.Contains('c'),
                    "expected Fig. 1 subfigure uncited warning for (c)");
                AssertTrue(mainBoard.Slots[1].Number == 2 && mainBoard.Slots[1].IsGap &&
                    mainBoard.Slots[1].Status == ManuscriptInsights.FigureSlotStatus.Missing && mainBoard.Slots[1].BadgeText == "缺",
                    "expected Fig. 2 gap slot");
                AssertTrue(mainBoard.Slots[2].Number == 3 && mainBoard.Slots[2].Status == ManuscriptInsights.FigureSlotStatus.Complete,
                    "expected Fig. 3 complete slot");

                var suppBoard = data.FigureBoards.Single(b => b.SeriesName == "支撑图");
                AssertEqual(3, suppBoard.Slots.Count, "expected supporting slots S1, S2(gap), S3");
                AssertTrue(suppBoard.Slots[1].DisplayLabel == "S2" && suppBoard.Slots[1].IsGap,
                    "expected S2 gap slot in supporting board");

                var extBoard = data.FigureBoards.Single(b => b.SeriesName == "Extended Data 图");
                AssertTrue(extBoard.Slots.Count == 1 && extBoard.Slots[0].DisplayLabel == "ED 1" &&
                    extBoard.Slots[0].Status == ManuscriptInsights.FigureSlotStatus.Complete,
                    "expected ED 1 complete slot");

                AssertEqual(2, data.BoardMissingCount, "expected 2 missing gap slots (Fig. 2 + S2)");
                AssertEqual(1, data.SubfigureIssueCount, "expected 1 subfigure issue (Fig. 1 uncited c)");
                AssertTrue(data.Problems.Any(p => p.Title.Contains("子图") && p.Title.Contains("(c)")),
                    "expected uncited subfigure problem entry");
                AssertTrue(data.Problems.Any(p => p.Title.Contains("S2")),
                    "expected supporting gap S2 problem entry");

                // Exercise WPF XAML layout, board chip generation, and subfigure detail panel on an STA thread.
                Exception wpfError = null;
                var sta = new System.Threading.Thread(() =>
                {
                    try
                    {
                        var pane = new Manuscript_guide.UI.TaskPaneWPFControl();
                        try
                        {
                            pane.DisplayFiguresForTest(data);
                            var boardRows = (System.Windows.Controls.StackPanel)pane.FindName("figuresBoardRows");
                            var detail = (System.Windows.Controls.Border)pane.FindName("figuresSlotDetail");
                            var kpiMissing = (System.Windows.Controls.TextBlock)pane.FindName("figuresKpiMissing");
                            var kpiWarn = (System.Windows.Controls.TextBlock)pane.FindName("figuresKpiWarning");
                            var panelsHost = (System.Windows.Controls.StackPanel)pane.FindName("figuresSlotPanelsHost");
                            AssertEqual(3, boardRows.Children.Count, "expected 3 rendered series board cards");
                            AssertEqual("2", kpiMissing.Text, "KPI missing count mismatch");
                            AssertEqual("1", kpiWarn.Text, "KPI warning count mismatch");
                            AssertTrue(detail.Visibility == System.Windows.Visibility.Visible, "auto-selected issue slot detail should be visible");

                            // Click Fig. 1 chip to verify subfigure panel chips render.
                            var firstCard = (System.Windows.Controls.Border)boardRows.Children[0];
                            var cardStack = (System.Windows.Controls.StackPanel)firstCard.Child;
                            var wrap = (System.Windows.Controls.WrapPanel)cardStack.Children[1];
                            var fig1Chip = (System.Windows.Controls.Button)wrap.Children[0];
                            fig1Chip.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
                            var panelsWrap = (System.Windows.Controls.WrapPanel)pane.FindName("figuresSlotPanels");
                            AssertTrue(panelsHost.Visibility == System.Windows.Visibility.Visible && panelsWrap.Children.Count == 3,
                                "expected 3 clickable subfigure panel chips (a)(b)(c) for Fig. 1");
                        }
                        finally { pane.Shutdown(); }
                    }
                    catch (Exception ex) { wpfError = ex; }
                });
                sta.SetApartmentState(System.Threading.ApartmentState.STA);
                sta.Start();
                sta.Join();
                if (wpfError != null) throw new InvalidOperationException("WPF figure board test failed: " + wpfError.Message, wpfError);
            });

            Run("Statistical p-value, plus-minus precision, percent/thousand consistency and degree homoglyphs", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var pHits = ScanText("data", "Results showed p = 0.000, p = 1.4, p<0.05, and P < 0.01 vs p < 0.01, plus power P = 100 W.")
                        .Where(i => i.Subtype == "StatisticalPValue").ToArray();
                    AssertTrue(pHits.Any(i => i.OriginalText == "p = 0.000" && i.Desc.Contains("0.001")), "missing p = 0.000 warning");
                    AssertTrue(pHits.Any(i => i.OriginalText == "p = 1.4" && i.Desc.Contains("[0, 1]")), "missing p > 1 warning");
                    AssertTrue(pHits.Any(i => i.OriginalText == "p<0.05"), "missing p<0.05 spacing warning");
                    AssertTrue(!pHits.Any(i => i.OriginalText.Contains("100")), "physics power P = 100 W misflagged as p-value");

                    var pmHits = ScanText("data", "Mean values were 12.5 ± 0.34 and 15 ± 0.2, while 12.5 ± 0.3 is aligned.")
                        .Where(i => i.Subtype == "PlusMinusPrecision").Select(i => i.OriginalText).ToArray();
                    AssertTrue(pmHits.Contains("12.5 ± 0.34") && pmHits.Contains("15 ± 0.2") && !pmHits.Contains("12.5 ± 0.3"),
                        "plus-minus precision mismatch check failed: " + string.Join(", ", pmHits));

                    var pctHits = ScanText("data", "Yield was 10–20%, 30–40%, and once 50%–60%.")
                        .Where(i => i.Subtype == "PercentRangeConsistency").ToArray();
                    AssertTrue(pctHits.Length == 1 && pctHits[0].OriginalText == "50%–60%", "expected minority percent range 50%–60%");

                    var thHits = ScanText("data", "Counts reached 10,000, 20,000, and 50000.")
                        .Where(i => i.Subtype == "ThousandSeparatorConsistency").ToArray();
                    AssertTrue(thHits.Length == 1 && thHits[0].OriginalText == "50000", "expected minority ungrouped number 50000");

                    var degHits = ScanText("punc", "The angle was 90º and temperature was 25 ºC and 300℃ in air.")
                        .Where(i => i.Subtype == "DegreeHomoglyph").ToArray();
                    AssertTrue(degHits.Count(i => i.RecommendFix == "\u00B0") == 2 &&
                        degHits.Any(i => i.OriginalText == "℃" && i.RecommendFix == "°C"),
                        "expected degree homoglyph fixes for º and ℃");
                }
            });

            Run("Abstract acronym independence and abstract citation ban", () =>
            {
                const string text =
                    "Abstract\r" +
                    "We used scanning electron microscopy (SEM) and atomic force microscopy (AFM) in this work. SEM images were clear. See Fig. 1 and [1].\r" +
                    "Keywords: microscopy\r" +
                    "Introduction\r" +
                    "Here SEM is applied again without redefinition.\r";
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var capHits = ScanText("cap", text).Where(i => i.Subtype == "AbstractAcronymIndependence").ToArray();
                    AssertTrue(capHits.Any(i => i.OriginalText.Contains("(AFM)") && i.Desc.Contains("仅出现 1 次")),
                        "expected single-use abstract acronym AFM warning");
                    AssertTrue(capHits.Any(i => i.OriginalText == "SEM" && i.Desc.Contains("重新定义")),
                        "expected missing body redefinition warning for SEM");

                    var banHits = ScanText("consistency", text).Where(i => i.Subtype == "abstract_citation_ban").ToArray();
                    AssertTrue(banHits.Any(i => i.OriginalText == "[1]") && banHits.Any(i => i.OriginalText == "Fig. 1"),
                        "expected abstract citation ban warnings for [1] and Fig. 1");
                }
            });

            Run("Equation numbering closure/board, bracket citation compression and duplicate bibliography detection", () =>
            {
                const string eqText =
                    "As shown in Eq. (1), Eq. (2), Eq. 4, and Eq. (5):\r" +
                    "E = m c^2\t(1)\r" +
                    "F = m a\t(3)\r" +
                    "V = I R\t(3)\r" +
                    "G = k T\t(4)\r" +
                    "See also [1, 2, 3] and [5, 2, 8] and [1, 2].\r" +
                    "References\r" +
                    "[1] Smith A. Highly accurate synthesis of layered transition metal dichalcogenides. Nature. 2024.\r" +
                    "[2] Smith A. Highly accurate synthesis of layered transition metal dichalcogenides. Nature. 2024.\r";
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var issues = ScanText("consistency", eqText);
                    var eqHits = issues.Where(i => i.Subtype == "equation_numbering").ToArray();
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("重复")), "expected duplicate equation (3)");
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("跳至")), "expected skipped equation (1)->(3)");
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("(5)")), "expected missing equation (5)");
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("混用")), "expected mixed Eq. (n) vs Eq. n style");

                    var citeHits = issues.Where(i => i.Subtype == "citation_bracket_format").ToArray();
                    AssertTrue(citeHits.Any(i => i.OriginalText == "[1, 2, 3]" && i.Desc.Contains("[1–3]")),
                        "expected [1, 2, 3] -> [1–3] compression warning");
                    AssertTrue(citeHits.Any(i => i.OriginalText == "[5, 2, 8]" && i.Desc.Contains("[2, 5, 8]")),
                        "expected [5, 2, 8] -> [2, 5, 8] sort warning");
                    AssertTrue(!citeHits.Any(i => i.OriginalText == "[1, 2]"), "[1, 2] pair should not be flagged");

                    var dupHits = ManuscriptConsistencyScanner.FindDuplicateBibliographyEntries(eqText, CancellationToken.None);
                    AssertTrue(dupHits.Count == 1 && dupHits[0].FirstNum == 1 && dupHits[0].DupNum == 2 && !dupHits[0].SameDoi,
                        "expected title-based duplicate bibliography entry [1] & [2]");

                    var insights = ManuscriptInsights.Read(eqText, true, false, CancellationToken.None);
                    AssertTrue(insights.FigureBoards.Any(b => b.SeriesName == "公式" &&
                        b.Slots.Any(s => s.Number == 2 && s.BadgeText == "无式") &&
                        b.Slots.Any(s => s.Number == 3 && s.BadgeText == "重") &&
                        b.Slots.Any(s => s.Number == 5 && s.BadgeText == "无式")),
                        "expected equation board with missing-equation slots (2),(5) and duplicate slot (3)");
                    AssertTrue(insights.Citations.Any(c => c.Title.Contains("重复收录")),
                        "expected duplicate bibliography finding in ManuscriptInsights citations");
                }
            });

            Run("TaskPane manuscript ignore drawer lists entries and removes individual items without clearing others", () =>
            {
                string root = Path.Combine(Path.GetTempPath(), "mg-drawer-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(root);
                try
                {
                    string docPath = Path.Combine(root, "manuscript.docx");
                    string recovery = Path.Combine(root, "Recovery");
                    File.WriteAllBytes(docPath, new byte[] { 1, 2, 3, 4 });
                    ManuscriptIgnoreStore.Add(docPath, new IssueItem { RuleId = "data.value_unit_spacing", OriginalText = "3M" }, recovery);
                    ManuscriptIgnoreStore.Add(docPath, new IssueItem { RuleId = "cap.acronym_definition", OriginalText = "MOF" }, recovery);

                    Exception wpfError = null;
                    var sta = new System.Threading.Thread(() =>
                    {
                        try
                        {
                            var pane = new Manuscript_guide.UI.TaskPaneWPFControl();
                            try
                            {
                                pane.DisplayManuscriptIgnoresForTest(docPath, recovery);
                                var drawer = (System.Windows.Controls.Border)pane.FindName("panelManuscriptIgnoredDrawer");
                                var rows = (System.Windows.Controls.StackPanel)pane.FindName("manuscriptIgnoredRows");
                                var toggleBtn = (System.Windows.Controls.Button)pane.FindName("btnClearManuscriptIgnored");
                                AssertTrue(drawer.Visibility == System.Windows.Visibility.Visible && rows.Children.Count == 2,
                                    "expected drawer visible with 2 entries");
                                AssertTrue(((string)toggleBtn.Content).Contains("(2)"), "expected toggle count (2)");

                                // Click remove on the first row only.
                                var firstRow = (System.Windows.Controls.DockPanel)rows.Children[0];
                                var removeBtn = firstRow.Children.OfType<System.Windows.Controls.Button>().Single();
                                removeBtn.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));

                                AssertEqual(1, rows.Children.Count, "expected 1 remaining row after single remove");
                                AssertEqual(1, ManuscriptIgnoreStore.Load(docPath, recovery).Count, "expected 1 remaining persisted entry");
                            }
                            finally { pane.Shutdown(); }
                        }
                        catch (Exception ex) { wpfError = ex; }
                    });
                    sta.SetApartmentState(System.Threading.ApartmentState.STA);
                    sta.Start();
                    sta.Join();
                    if (wpfError != null) throw new InvalidOperationException("WPF ignore drawer test failed: " + wpfError.Message, wpfError);
                }
                finally
                {
                    if (Directory.Exists(root)) Directory.Delete(root, true);
                }
            });
        }
    }
}
