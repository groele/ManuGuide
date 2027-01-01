using System;
using System.Net;
using Manuscript_guide.Services;

namespace ManuGuide
{
    /// <summary>Anonymous diagnostics. Does not retain a profile, sample, comparison or local path.</summary>
    public sealed class ProfileInspection
    {
        public int FormatVersion { get; }
        public int WarningCount { get; }
        public int ReviewCount { get; }
        public int UnknownCount { get; }
        public bool TrialPerformed { get; }
        public bool Compared { get; }
        public int AddedReviews { get; }
        public int ContinuingReviews { get; }
        public int NoLongerTriggered { get; }
        public int OutsideScope { get; }
        public int Indeterminate { get; }
        public string Summary { get; }
        public string Details { get; }
        public string Html { get; }

        internal ProfileInspection(JournalPreflight profile, JournalTrialResult trial, DocumentEvidence evidence)
        {
            FormatVersion = profile.FileVersion;
            WarningCount = profile.WarningCount;
            TrialPerformed = trial != null;
            Compared = trial?.Delta != null;
            AddedReviews = trial?.Delta?.Added ?? 0;
            ContinuingReviews = trial?.Delta?.Continuing ?? 0;
            NoLongerTriggered = trial?.Delta?.Cleared ?? 0;
            OutsideScope = trial?.Delta?.Outside ?? 0;
            Indeterminate = trial?.Delta?.Indeterminate ?? 0;
            ReviewCount = (trial?.ReviewCount ?? 0) + (evidence?.Revisions > 0 ? 1 : 0);
            UnknownCount = evidence?.Partial == true ? 1 : trial?.UnknownCount ?? 0;
            string status = trial != null ? trial.Summary : evidence?.Partial == true
                ? "试跑未完成，无法确认样稿的正文范围。" : "仅检查规范，未提供样稿。";
            Summary = profile.Summary + Environment.NewLine + status;
            Details = profile.Details;
            if (evidence != null) Details += Environment.NewLine + Environment.NewLine + evidence.Summary;
            if (evidence?.Revisions > 0)
            {
                Summary += Environment.NewLine + "样稿含未决修订，请复核。";
                Details += Environment.NewLine + DocumentEvidence.RevisionNotice;
            }
            if (trial != null) Details += Environment.NewLine + Environment.NewLine + trial.Details;
            Details += Environment.NewLine + Environment.NewLine +
                "离线预检不会导入或启用规范。未核验 Word 字体可用性、实际版式或修复效果。";
            Html = "<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
                "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none';style-src 'unsafe-inline'\">" +
                "<title>ManuGuide 期刊规范预检</title><style>:root{color-scheme:light dark}" +
                "body{max-width:46rem;margin:2rem auto;padding:0 1.2rem;font:16px/1.75 'Segoe UI','Microsoft YaHei UI',sans-serif}" +
                "header{border-top:3px solid #3679bc;padding-top:1rem}h1{font-size:1.5rem;margin:.2rem 0}" +
                "p{white-space:pre-wrap;overflow-wrap:anywhere}main{border-top:1px solid #8888}" +
                "@media print{:root{color-scheme:light}body{font-size:11pt;margin:0}}</style></head>" +
                "<body><header>ManuGuide<h1>期刊规范预检</h1><p>" + WebUtility.HtmlEncode(Summary) +
                "</p></header><main><p>" + WebUtility.HtmlEncode(Details) + "</p></main></body></html>";
        }
    }
}
