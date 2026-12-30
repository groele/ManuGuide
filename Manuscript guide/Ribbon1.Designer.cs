namespace Manuscript_guide
{
    partial class Ribbon1 : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        private System.ComponentModel.IContainer components = null;

        public Ribbon1()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                ReleaseRibbonResources();
                components?.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Ribbon1));
            this.ManuCheck = this.Factory.CreateRibbonTab();
            this.groupManuscript = this.Factory.CreateRibbonGroup();
            this.btnFormatting = this.Factory.CreateRibbonButton();
            this.btnCleanup = this.Factory.CreateRibbonButton();
            this.btnConsistency = this.Factory.CreateRibbonButton();
            this.groupReview = this.Factory.CreateRibbonGroup();
            this.btnDetectAll = this.Factory.CreateRibbonButton();
            this.btnReview = this.Factory.CreateRibbonButton();
            this.btnRescan = this.Factory.CreateRibbonButton();
            this.btnExport = this.Factory.CreateRibbonButton();
            this.btnCancel = this.Factory.CreateRibbonButton();
            this.groupDiagnostics = this.Factory.CreateRibbonGroup();
            this.btnPunc = this.Factory.CreateRibbonButton();
            this.btnCap = this.Factory.CreateRibbonButton();
            this.btnDash = this.Factory.CreateRibbonButton();
            this.btnWord = this.Factory.CreateRibbonButton();
            this.groupScience = this.Factory.CreateRibbonGroup();
            this.btnScience = this.Factory.CreateRibbonButton();
            this.btnData = this.Factory.CreateRibbonButton();
            this.btnItal = this.Factory.CreateRibbonButton();
            this.btnSub = this.Factory.CreateRibbonButton();
            this.groupStatistics = this.Factory.CreateRibbonGroup();
            this.btnStatistics = this.Factory.CreateRibbonButton();
            this.groupFigures = this.Factory.CreateRibbonGroup();
            this.btnFigures = this.Factory.CreateRibbonButton();
            this.btnSelectionStats = this.Factory.CreateRibbonButton();
            this.btnChapterStats = this.Factory.CreateRibbonButton();
            this.btnLengthGoal = this.Factory.CreateRibbonButton();
            this.btnCaptionIndex = this.Factory.CreateRibbonButton();
            this.btnCrossLinks = this.Factory.CreateRibbonButton();
            this.btnLiterature = this.Factory.CreateRibbonButton();
            this.groupKeywordSearch = this.Factory.CreateRibbonGroup();
            this.btnKeyword = this.Factory.CreateRibbonButton();
            this.btnPrevious = this.Factory.CreateRibbonButton();
            this.btnNext = this.Factory.CreateRibbonButton();
            this.btnAutoOnly = this.Factory.CreateRibbonToggleButton();
            this.groupCorrections = this.Factory.CreateRibbonGroup();
            this.btnFixVisible = this.Factory.CreateRibbonButton();
            this.btnFixAll = this.Factory.CreateRibbonButton();
            this.btnRestoreIgnored = this.Factory.CreateRibbonButton();
            this.btnClear = this.Factory.CreateRibbonButton();
            this.groupToolsSetup = this.Factory.CreateRibbonGroup();
            this.btnBackup = this.Factory.CreateRibbonButton();
            this.btnBackups = this.Factory.CreateRibbonButton();
            this.btnExportSettings = this.Factory.CreateRibbonButton();
            this.btnSettings = this.Factory.CreateRibbonButton();
            this.ManuCheck.SuspendLayout();
            this.groupManuscript.SuspendLayout();
            this.groupReview.SuspendLayout();
            this.groupDiagnostics.SuspendLayout();
            this.groupScience.SuspendLayout();
            this.groupStatistics.SuspendLayout();
            this.groupFigures.SuspendLayout();
            this.groupKeywordSearch.SuspendLayout();
            this.groupCorrections.SuspendLayout();
            this.groupToolsSetup.SuspendLayout();
            this.SuspendLayout();
            //
            // ManuCheck
            //
            this.ManuCheck.Groups.Add(this.groupReview);
            this.ManuCheck.Groups.Add(this.groupManuscript);
            this.ManuCheck.Groups.Add(this.groupDiagnostics);
            this.ManuCheck.Groups.Add(this.groupScience);
            this.ManuCheck.Groups.Add(this.groupStatistics);
            this.ManuCheck.Groups.Add(this.groupFigures);
            this.ManuCheck.Groups.Add(this.groupKeywordSearch);
            this.ManuCheck.Groups.Add(this.groupCorrections);
            this.ManuCheck.Groups.Add(this.groupToolsSetup);
            this.ManuCheck.KeyTip = "MG";
            this.ManuCheck.Label = "ManuCheck";
            this.ManuCheck.Name = "ManuCheck";
            //
            // groupReview
            //
            this.groupReview.Items.Add(this.btnDetectAll);
            this.groupReview.Items.Add(this.btnReview);
            this.groupReview.Items.Add(this.btnRescan);
            this.groupReview.Items.Add(this.btnExport);
            this.groupReview.Items.Add(this.btnCancel);
            this.groupReview.KeyTip = "G1";
            this.groupReview.Label = "全文校对";
            this.groupReview.Name = "groupReview";
            ConfigurePaneLauncher(this.groupReview, "3", Services.ReviewCommand.OpenReview);
            //
            // btnDetectAll
            //
            this.btnDetectAll.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDetectAll.Image = ((System.Drawing.Image)(resources.GetObject("btnDetectAll.Image")));
            this.btnDetectAll.KeyTip = "A";
            this.btnDetectAll.Label = "全文检测";
            this.btnDetectAll.Name = "btnDetectAll";
            this.btnDetectAll.ScreenTip = "检查全文";
            this.btnDetectAll.ShowImage = true;
            this.btnDetectAll.SuperTip = "按已启用的规则检查全文，在校对面板中列出建议。检测不会自动应用修复。";
            this.btnDetectAll.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.BtnDetectAll_Click);
            //
            // btnReview
            //
            this.btnReview.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnReview.Image = ((System.Drawing.Image)(resources.GetObject("btnReview.Image")));
            this.btnReview.KeyTip = "R";
            this.btnReview.Label = "校对结果";
            this.btnReview.Name = "btnReview";
            this.btnReview.ScreenTip = "查看校对结果";
            this.btnReview.ShowImage = true;
            this.btnReview.SuperTip = "查看当前进度和校对建议，在原文中定位、核对或逐条处理。";
            this.btnReview.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnRescan
            //
            this.btnRescan.Enabled = false;
            this.btnRescan.Image = ((System.Drawing.Image)(resources.GetObject("btnRescan.Image")));
            this.btnRescan.KeyTip = "S";
            this.btnRescan.Label = "重新检查";
            this.btnRescan.Name = "btnRescan";
            this.btnRescan.ScreenTip = "重新检查当前范围";
            this.btnRescan.ShowImage = true;
            this.btnRescan.SuperTip = "沿用上次的检查范围和筛选条件，更新校对建议。";
            this.btnRescan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnExport
            //
            this.btnExport.Enabled = false;
            this.btnExport.Image = ((System.Drawing.Image)(resources.GetObject("btnExport.Image")));
            this.btnExport.KeyTip = "E";
            this.btnExport.Label = "导出清单";
            this.btnExport.Name = "btnExport";
            this.btnExport.ScreenTip = "导出校对清单";
            this.btnExport.ShowImage = true;
            this.btnExport.SuperTip = "将校对建议另存为清单，便于逐项复核或与合作者讨论。清单可能包含原文片段。";
            this.btnExport.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnCancel
            //
            this.btnCancel.Enabled = false;
            this.btnCancel.Image = ((System.Drawing.Image)(resources.GetObject("btnCancel.Image")));
            this.btnCancel.KeyTip = "X";
            this.btnCancel.Label = "停止任务";
            this.btnCancel.Name = "btnCancel";
            this.btnCancel.ScreenTip = "停止当前任务";
            this.btnCancel.ShowImage = true;
            this.btnCancel.SuperTip = "请求停止检测、修复或清理。Word 完成当前操作后停止，已应用的修改不会自动撤销。";
            this.btnCancel.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // groupManuscript
            //
            this.groupManuscript.Label = "稿件调整";
            this.groupManuscript.KeyTip = "G7";
            this.groupManuscript.Name = "groupManuscript";
            ConfigurePaneLauncher(this.groupManuscript, "4", Services.ReviewCommand.OpenManuscript);
            this.groupManuscript.Items.Add(this.btnFormatting);
            this.btnFormatting.Image = ((System.Drawing.Image)(resources.GetObject("btnFormatting.Image")));
            this.btnFormatting.Label = "选区排版";
            this.btnFormatting.Name = "btnFormatting";
            this.btnFormatting.KeyTip = "Y";
            this.btnFormatting.ScreenTip = "选区排版";
            this.btnFormatting.SuperTip = "先选中正文，再预览字体、行距、段间距、缩进和分页调整。应用后可用 Word 撤销。";
            this.btnFormatting.ShowImage = true;
            this.btnFormatting.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            this.groupManuscript.Items.Add(this.btnCleanup);
            this.btnCleanup.Image = ((System.Drawing.Image)(resources.GetObject("btnCleanup.Image")));
            this.btnCleanup.Label = "空格清理";
            this.btnCleanup.Name = "btnCleanup";
            this.btnCleanup.KeyTip = "1";
            this.btnCleanup.ScreenTip = "空格清理";
            this.btnCleanup.SuperTip = "检查多余空格及标点前空格。可在设置中开启单位和编号防断行。";
            this.btnCleanup.ShowImage = true;
            this.btnCleanup.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            this.groupManuscript.Items.Add(this.btnConsistency);
            this.btnConsistency.Image = ((System.Drawing.Image)(resources.GetObject("btnConsistency.Image")));
            this.btnConsistency.Label = "图表与交稿";
            this.btnConsistency.Name = "btnConsistency";
            this.btnConsistency.KeyTip = "2";
            this.btnConsistency.ScreenTip = "图表与交稿";
            this.btnConsistency.SuperTip = "核对题注编号、正文引用和待处理的占位内容。只提示，不自动改写。";
            this.btnConsistency.ShowImage = true;
            this.btnConsistency.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            // groupDiagnostics
            this.groupDiagnostics.Items.Add(this.btnPunc);
            this.groupDiagnostics.Items.Add(this.btnCap);
            this.groupDiagnostics.Items.Add(this.btnDash);
            this.groupDiagnostics.Items.Add(this.btnWord);
            this.groupDiagnostics.KeyTip = "G2";
            this.groupDiagnostics.Label = "文字规范";
            this.groupDiagnostics.Name = "groupDiagnostics";
            ConfigurePaneLauncher(this.groupDiagnostics, "5", Services.ReviewCommand.OpenLanguage);
            //
            // btnPunc
            //
            this.btnPunc.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnPunc.Image = ((System.Drawing.Image)(resources.GetObject("btnPunc.Image")));
            this.btnPunc.KeyTip = "P";
            this.btnPunc.Label = "标点空格";
            this.btnPunc.Name = "btnPunc";
            this.btnPunc.ScreenTip = "检查标点与空格";
            this.btnPunc.ShowImage = true;
            this.btnPunc.SuperTip = "检查中英文标点、标点两侧的空格及公式周围的标点用法。";
            this.btnPunc.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // btnCap
            //
            this.btnCap.Image = ((System.Drawing.Image)(resources.GetObject("btnCap.Image")));
            this.btnCap.KeyTip = "C";
            this.btnCap.Label = "大小写与缩写";
            this.btnCap.Name = "btnCap";
            this.btnCap.ScreenTip = "检查大小写与缩写";
            this.btnCap.ShowImage = true;
            this.btnCap.SuperTip = "核对缩写的首次定义、同一术语的大小写和图表引用的首字母。";
            this.btnCap.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // btnDash
            //
            this.btnDash.Image = ((System.Drawing.Image)(resources.GetObject("btnDash.Image")));
            this.btnDash.KeyTip = "D";
            this.btnDash.Label = "横线与间距";
            this.btnDash.Name = "btnDash";
            this.btnDash.ScreenTip = "检查横线与中英文混排";
            this.btnDash.ShowImage = true;
            this.btnDash.SuperTip = "检查复合词中的连字符、连接并列术语的横线和中英文之间的空格。";
            this.btnDash.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // btnWord
            //
            this.btnWord.Image = ((System.Drawing.Image)(resources.GetObject("btnWord.Image")));
            this.btnWord.KeyTip = "W";
            this.btnWord.Label = "措辞检查";
            this.btnWord.Name = "btnWord";
            this.btnWord.ScreenTip = "检查语病与措辞";
            this.btnWord.ShowImage = true;
            this.btnWord.SuperTip = "查找英文论文中的常见语病和冗余表达，结合上下文判断是否改写。";
            this.btnWord.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // groupScience
            //
            this.groupScience.Items.Add(this.btnScience);
            this.groupScience.Items.Add(this.btnData);
            this.groupScience.Items.Add(this.btnSub);
            this.groupScience.Items.Add(this.btnItal);
            this.groupScience.KeyTip = "G3";
            this.groupScience.Label = "科学排版";
            this.groupScience.Name = "groupScience";
            ConfigurePaneLauncher(this.groupScience, "6", Services.ReviewCommand.OpenScience);
            //
            // btnScience
            //
            this.btnScience.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnScience.Image = ((System.Drawing.Image)(resources.GetObject("btnScience.Image")));
            this.btnScience.KeyTip = "GK";
            this.btnScience.Label = "科学核对";
            this.btnScience.Name = "btnScience";
            this.btnScience.ScreenTip = "一次核对三类科学排版问题";
            this.btnScience.ShowImage = true;
            this.btnScience.SuperTip = "按已启用的规则检查全文的数值与单位、上下标和变量斜体。查看建议后再修改。仅检查选区请打开本组右下角的窗格。";
            this.btnScience.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // btnData
            //
            this.btnData.Image = ((System.Drawing.Image)(resources.GetObject("btnData.Image")));
            this.btnData.KeyTip = "U";
            this.btnData.Label = "数值与单位";
            this.btnData.Name = "btnData";
            this.btnData.ScreenTip = "检查数值与单位";
            this.btnData.ShowImage = true;
            this.btnData.SuperTip = "核对数值和单位之间的空格、科学计数法、数值范围、负号及正负号。";
            this.btnData.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // btnItal
            //
            this.btnItal.Image = ((System.Drawing.Image)(resources.GetObject("btnItal.Image")));
            this.btnItal.KeyTip = "I";
            this.btnItal.Label = "变量斜体";
            this.btnItal.Name = "btnItal";
            this.btnItal.ScreenTip = "检查变量与斜体";
            this.btnItal.ShowImage = true;
            this.btnItal.SuperTip = "检查单字母变量的斜体、数学函数的正体及常用拉丁短语的排版。";
            this.btnItal.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // btnSub
            //
            this.btnSub.Image = ((System.Drawing.Image)(resources.GetObject("btnSub.Image")));
            this.btnSub.KeyTip = "T";
            this.btnSub.Label = "上下标";
            this.btnSub.Name = "btnSub";
            this.btnSub.ScreenTip = "检查上下标与化学式";
            this.btnSub.ShowImage = true;
            this.btnSub.SuperTip = "核对化学式、单位幂次和描述性下标，按设置给出 Word 原生角标或 Unicode 角标建议。";
            this.btnSub.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DiagnosticButton_Click);
            //
            // groupStatistics
            //
            this.groupStatistics.Items.Add(this.btnStatistics);
            this.groupStatistics.Items.Add(this.btnSelectionStats);
            this.groupStatistics.Items.Add(this.btnChapterStats);
            this.groupStatistics.Items.Add(this.btnLengthGoal);
            this.groupStatistics.KeyTip = "G8";
            this.groupStatistics.Label = "文档统计";
            this.groupStatistics.Name = "groupStatistics";
            ConfigurePaneLauncher(this.groupStatistics, "GC", Services.ReviewCommand.OpenStatistics);
            //
            // btnStatistics
            //
            this.btnStatistics.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnStatistics.Image = ((System.Drawing.Image)(resources.GetObject("btnStatistics.Image")));
            this.btnStatistics.KeyTip = "GA";
            this.btnStatistics.Label = "全文统计";
            this.btnStatistics.Name = "btnStatistics";
            this.btnStatistics.ScreenTip = "按章节统计篇幅";
            this.btnStatistics.ShowImage = true;
            this.btnStatistics.SuperTip = "查看汉字、英文词、段落和图表题注等统计，或在窗格中仅统计选区。";
            this.btnStatistics.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // groupFigures
            //
            this.groupFigures.Items.Add(this.btnFigures);
            this.groupFigures.Items.Add(this.btnCaptionIndex);
            this.groupFigures.Items.Add(this.btnCrossLinks);
            this.groupFigures.Items.Add(this.btnLiterature);
            this.groupFigures.KeyTip = "G9";
            this.groupFigures.Label = "图表与引用";
            this.groupFigures.Name = "groupFigures";
            ConfigurePaneLauncher(this.groupFigures, "GD", Services.ReviewCommand.OpenFigures);
            //
            // btnFigures
            //
            this.btnFigures.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnFigures.Image = ((System.Drawing.Image)(resources.GetObject("btnFigures.Image")));
            this.btnFigures.KeyTip = "GB";
            this.btnFigures.Label = "图表核对";
            this.btnFigures.Name = "btnFigures";
            this.btnFigures.ScreenTip = "核对图表与文献";
            this.btnFigures.ShowImage = true;
            this.btnFigures.SuperTip = "核对题注编号、正文引用、交叉引用报错和参考文献。只读取当前稿件，不更新域。";
            this.btnFigures.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnSelectionStats
            //
            this.btnSelectionStats.Image = ((System.Drawing.Image)(resources.GetObject("btnSelectionStats.Image")));
            this.btnSelectionStats.KeyTip = "GE";
            this.btnSelectionStats.Label = "选区统计";
            this.btnSelectionStats.Name = "btnSelectionStats";
            this.btnSelectionStats.ScreenTip = "选区统计";
            this.btnSelectionStats.ShowImage = true;
            this.btnSelectionStats.SuperTip = "只统计正文选区，保留当前选择。";
            this.btnSelectionStats.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnChapterStats
            //
            this.btnChapterStats.Image = ((System.Drawing.Image)(resources.GetObject("btnChapterStats.Image")));
            this.btnChapterStats.KeyTip = "GF";
            this.btnChapterStats.Label = "章节分布";
            this.btnChapterStats.Name = "btnChapterStats";
            this.btnChapterStats.ScreenTip = "章节分布";
            this.btnChapterStats.ShowImage = true;
            this.btnChapterStats.SuperTip = "按英文字数或汉字数查看各章占比，定位到其标题。";
            this.btnChapterStats.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnLengthGoal
            //
            this.btnLengthGoal.Image = ((System.Drawing.Image)(resources.GetObject("btnLengthGoal.Image")));
            this.btnLengthGoal.KeyTip = "GG";
            this.btnLengthGoal.Label = "篇幅目标";
            this.btnLengthGoal.Name = "btnLengthGoal";
            this.btnLengthGoal.ScreenTip = "篇幅目标";
            this.btnLengthGoal.ShowImage = true;
            this.btnLengthGoal.SuperTip = "设置英文词或汉字目标，查看还可写多少或超出多少。";
            this.btnLengthGoal.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnCaptionIndex
            //
            this.btnCaptionIndex.Image = ((System.Drawing.Image)(resources.GetObject("btnCaptionIndex.Image")));
            this.btnCaptionIndex.KeyTip = "GH";
            this.btnCaptionIndex.Label = "题注目录";
            this.btnCaptionIndex.Name = "btnCaptionIndex";
            this.btnCaptionIndex.ScreenTip = "题注目录";
            this.btnCaptionIndex.ShowImage = true;
            this.btnCaptionIndex.SuperTip = "按图、表、补充图表浏览编号并定位题注。";
            this.btnCaptionIndex.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnCrossLinks
            //
            this.btnCrossLinks.Image = ((System.Drawing.Image)(resources.GetObject("btnCrossLinks.Image")));
            this.btnCrossLinks.KeyTip = "GI";
            this.btnCrossLinks.Label = "交叉引用";
            this.btnCrossLinks.Name = "btnCrossLinks";
            this.btnCrossLinks.ScreenTip = "交叉引用";
            this.btnCrossLinks.ShowImage = true;
            this.btnCrossLinks.SuperTip = "核对引用与题注的对应关系，从引用跳转到题注，检查失效域提示。";
            this.btnCrossLinks.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnLiterature
            //
            this.btnLiterature.Image = ((System.Drawing.Image)(resources.GetObject("btnLiterature.Image")));
            this.btnLiterature.KeyTip = "GJ";
            this.btnLiterature.Label = "文献核对";
            this.btnLiterature.Name = "btnLiterature";
            this.btnLiterature.ScreenTip = "文献核对";
            this.btnLiterature.ShowImage = true;
            this.btnLiterature.SuperTip = "检查编号制或作者年份制引文与文末参考文献的对应关系。";
            this.btnLiterature.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // groupKeywordSearch
            //
            this.groupKeywordSearch.Items.Add(this.btnKeyword);
            this.groupKeywordSearch.Items.Add(this.btnPrevious);
            this.groupKeywordSearch.Items.Add(this.btnNext);
            this.groupKeywordSearch.Items.Add(this.btnAutoOnly);
            this.groupKeywordSearch.KeyTip = "G4";
            this.groupKeywordSearch.Label = "检索与定位";
            this.groupKeywordSearch.Name = "groupKeywordSearch";
            ConfigurePaneLauncher(this.groupKeywordSearch, "7", Services.ReviewCommand.OpenSearch);
            //
            // btnKeyword
            //
            this.btnKeyword.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnKeyword.Image = ((System.Drawing.Image)(resources.GetObject("btnKeyword.Image")));
            this.btnKeyword.KeyTip = "K";
            this.btnKeyword.Label = "术语检索";
            this.btnKeyword.Name = "btnKeyword";
            this.btnKeyword.ScreenTip = "检索并标记术语";
            this.btnKeyword.ShowImage = true;
            this.btnKeyword.SuperTip = "输入需要查找的术语，设置大小写和整词匹配方式，在文档中标记命中位置。";
            this.btnKeyword.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.BtnKeyword_Click);
            //
            // btnPrevious
            //
            this.btnPrevious.Enabled = false;
            this.btnPrevious.Image = ((System.Drawing.Image)(resources.GetObject("btnPrevious.Image")));
            this.btnPrevious.KeyTip = "B";
            this.btnPrevious.Label = "上一处";
            this.btnPrevious.Name = "btnPrevious";
            this.btnPrevious.ScreenTip = "定位上一处建议";
            this.btnPrevious.ShowImage = true;
            this.btnPrevious.SuperTip = "定位当前列表中的上一条建议。侧栏快捷键为 Shift+F8。";
            this.btnPrevious.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnNext
            //
            this.btnNext.Enabled = false;
            this.btnNext.Image = ((System.Drawing.Image)(resources.GetObject("btnNext.Image")));
            this.btnNext.KeyTip = "N";
            this.btnNext.Label = "下一处";
            this.btnNext.Name = "btnNext";
            this.btnNext.ScreenTip = "定位下一处建议";
            this.btnNext.ShowImage = true;
            this.btnNext.SuperTip = "定位当前列表中的下一条建议。侧栏快捷键为 F8。";
            this.btnNext.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnAutoOnly
            //
            this.btnAutoOnly.Enabled = false;
            this.btnAutoOnly.Image = ((System.Drawing.Image)(resources.GetObject("btnAutoOnly.Image")));
            this.btnAutoOnly.KeyTip = "F";
            this.btnAutoOnly.Label = "仅可修复";
            this.btnAutoOnly.Name = "btnAutoOnly";
            this.btnAutoOnly.ScreenTip = "仅显示可修复建议";
            this.btnAutoOnly.ShowImage = true;
            this.btnAutoOnly.SuperTip = "按下时只显示可自动修复的建议。再次单击恢复全部状态，保留关键词和规则筛选。";
            this.btnAutoOnly.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.AutoOnly_Click);
            //
            // groupCorrections
            //
            this.groupCorrections.Items.Add(this.btnFixVisible);
            this.groupCorrections.Items.Add(this.btnFixAll);
            this.groupCorrections.Items.Add(this.btnRestoreIgnored);
            this.groupCorrections.Items.Add(this.btnClear);
            this.groupCorrections.KeyTip = "G5";
            this.groupCorrections.Label = "修复与清理";
            this.groupCorrections.Name = "groupCorrections";
            ConfigurePaneLauncher(this.groupCorrections, "8", Services.ReviewCommand.OpenRepairs);
            //
            // btnFixVisible
            //
            this.btnFixVisible.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnFixVisible.Enabled = false;
            this.btnFixVisible.Image = ((System.Drawing.Image)(resources.GetObject("btnFixVisible.Image")));
            this.btnFixVisible.KeyTip = "L";
            this.btnFixVisible.Label = "修复筛选项";
            this.btnFixVisible.Name = "btnFixVisible";
            this.btnFixVisible.ScreenTip = "修复当前列表";
            this.btnFixVisible.ShowImage = true;
            this.btnFixVisible.SuperTip = "仅修复当前列表中可自动处理的建议。要先挑选规则，请点击本组右下角的箭头。";
            this.btnFixVisible.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnFixAll
            //
            this.btnFixAll.Image = ((System.Drawing.Image)(resources.GetObject("btnFixAll.Image")));
            this.btnFixAll.KeyTip = "V";
            this.btnFixAll.Label = "全文修复";
            this.btnFixAll.Name = "btnFixAll";
            this.btnFixAll.ScreenTip = "重新检测并修复全文";
            this.btnFixAll.ShowImage = true;
            this.btnFixAll.SuperTip = "重新检查全文，确认后批量修复。此操作忽略当前列表筛选。";
            this.btnFixAll.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.BtnFixAll_Click);
            //
            // btnRestoreIgnored
            //
            this.btnRestoreIgnored.Enabled = false;
            this.btnRestoreIgnored.Image = ((System.Drawing.Image)(resources.GetObject("btnRestoreIgnored.Image")));
            this.btnRestoreIgnored.KeyTip = "J";
            this.btnRestoreIgnored.Label = "恢复忽略";
            this.btnRestoreIgnored.Name = "btnRestoreIgnored";
            this.btnRestoreIgnored.ScreenTip = "恢复上次忽略的建议";
            this.btnRestoreIgnored.ShowImage = true;
            this.btnRestoreIgnored.SuperTip = "恢复本次扫描中最后一条手动忽略的建议。重新扫描后，忽略记录会清空。";
            this.btnRestoreIgnored.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnClear
            //
            this.btnClear.Image = ((System.Drawing.Image)(resources.GetObject("btnClear.Image")));
            this.btnClear.KeyTip = "H";
            this.btnClear.Label = "清除标记";
            this.btnClear.Name = "btnClear";
            this.btnClear.ScreenTip = "清除插件标记";
            this.btnClear.ShowImage = true;
            this.btnClear.SuperTip = "清理插件的书签和底纹。手动高亮是否保留取决于高级设置。此操作不会撤销正文修改。";
            this.btnClear.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.BtnClear_Click);
            //
            // groupToolsSetup
            //
            this.groupToolsSetup.Items.Add(this.btnSettings);
            this.groupToolsSetup.Items.Add(this.btnBackup);
            this.groupToolsSetup.Items.Add(this.btnBackups);
            this.groupToolsSetup.Items.Add(this.btnExportSettings);
            this.groupToolsSetup.KeyTip = "G6";
            this.groupToolsSetup.Label = "备份与设置";
            this.groupToolsSetup.Name = "groupToolsSetup";
            ConfigurePaneLauncher(this.groupToolsSetup, "9", Services.ReviewCommand.OpenTools);
            //
            // btnBackup
            //
            this.btnBackup.Image = ((System.Drawing.Image)(resources.GetObject("btnBackup.Image")));
            this.btnBackup.KeyTip = "M";
            this.btnBackup.Label = "保存副本";
            this.btnBackup.Name = "btnBackup";
            this.btnBackup.ScreenTip = "备份当前文档";
            this.btnBackup.ShowImage = true;
            this.btnBackup.SuperTip = "单独保存当前文档副本，不改写原稿。未保存的编辑仅支持普通 .docx 快照。新文档需先保存。";
            this.btnBackup.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnBackups
            //
            this.btnBackups.Image = ((System.Drawing.Image)(resources.GetObject("btnBackups.Image")));
            this.btnBackups.KeyTip = "O";
            this.btnBackups.Label = "恢复时间线";
            this.btnBackups.Name = "btnBackups";
            this.btnBackups.ScreenTip = "查看和恢复历史备份";
            this.btnBackups.ShowImage = true;
            this.btnBackups.SuperTip = "在侧边栏中浏览本稿备份，比较正文差异，或将所选备份恢复为新稿。";
            this.btnBackups.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnExportSettings
            //
            this.btnExportSettings.Image = ((System.Drawing.Image)(resources.GetObject("btnExportSettings.Image")));
            this.btnExportSettings.KeyTip = "Q";
            this.btnExportSettings.Label = "导出设置";
            this.btnExportSettings.Name = "btnExportSettings";
            this.btnExportSettings.ScreenTip = "导出当前校对配置";
            this.btnExportSettings.ShowImage = true;
            this.btnExportSettings.SuperTip = "将当前校对规则、白名单和其他设置保存为配置文件，便于备份或在其他电脑上使用。";
            this.btnExportSettings.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewButton_Click);
            //
            // btnSettings
            //
            this.btnSettings.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnSettings.Image = ((System.Drawing.Image)(resources.GetObject("btnSettings.Image")));
            this.btnSettings.KeyTip = "Z";
            this.btnSettings.Label = "校对设置";
            this.btnSettings.Name = "btnSettings";
            this.btnSettings.ScreenTip = "打开校对设置";
            this.btnSettings.ShowImage = true;
            this.btnSettings.SuperTip = "选择要启用的校对规则，调整白名单、判断阈值、标记颜色和备份选项。";
            this.btnSettings.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.BtnSettings_Click);
            //
            // Ribbon1
            //
            this.Name = "Ribbon1";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.ManuCheck);
            this.Close += new System.EventHandler(this.Ribbon1_Close);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
            this.ManuCheck.ResumeLayout(false);
            this.ManuCheck.PerformLayout();
            this.groupManuscript.ResumeLayout(false);
            this.groupManuscript.PerformLayout();
            this.groupReview.ResumeLayout(false);
            this.groupReview.PerformLayout();
            this.groupDiagnostics.ResumeLayout(false);
            this.groupDiagnostics.PerformLayout();
            this.groupScience.ResumeLayout(false);
            this.groupScience.PerformLayout();
            this.groupStatistics.ResumeLayout(false);
            this.groupStatistics.PerformLayout();
            this.groupFigures.ResumeLayout(false);
            this.groupFigures.PerformLayout();
            this.groupKeywordSearch.ResumeLayout(false);
            this.groupKeywordSearch.PerformLayout();
            this.groupCorrections.ResumeLayout(false);
            this.groupCorrections.PerformLayout();
            this.groupToolsSetup.ResumeLayout(false);
            this.groupToolsSetup.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab ManuCheck;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupReview;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDetectAll;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnReview;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnRescan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnExport;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCancel;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupDiagnostics;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupManuscript;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFormatting;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCleanup;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnConsistency;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPunc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCap;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDash;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnWord;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupScience;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnScience;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnData;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnItal;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSub;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupStatistics;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnStatistics;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupFigures;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFigures;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSelectionStats;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChapterStats;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLengthGoal;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCaptionIndex;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCrossLinks;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLiterature;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupKeywordSearch;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKeyword;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPrevious;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnNext;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAutoOnly;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupCorrections;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFixVisible;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFixAll;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnRestoreIgnored;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnClear;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupToolsSetup;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnBackup;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnBackups;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnExportSettings;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSettings;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon1 Ribbon1
        {
            get { return this.GetRibbon<Ribbon1>(); }
        }
    }
}
