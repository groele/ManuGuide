using System;
using System.Globalization;
using System.IO;
using System.Windows;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private async void JournalAudit_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || !IsPickedActive) return;
            if (HasScriptDraft) { ShowToast("请先保存脚本，再按最新投稿要求核验。"); return; }
            await RunSubmissionAsync();
        }

        private void EditSubmissionPolicy_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || displayedJournal == null) return;
            try
            {
                string source = journalScriptSource.Text;
                var journal = displayedJournal;
                var edited = ReferenceEquals(sender, btnManuscriptProfile)
                    ? new ManuscriptProfileForm(source).ShowEditor(this)
                    : new SubmissionPolicyForm(source).ShowEditor(this);
                if (edited == null || edited == source || operations.IsClosed) return;
                if (!ReferenceEquals(journal, displayedJournal) || source != journalScriptSource.Text)
                {
                    ShowToast("当前期刊或脚本已切换，请重新编辑投稿要求。");
                    return;
                }
                journalScriptSource.SelectAll();
                journalScriptSource.SelectedText = edited;
                journalScriptSource.CaretIndex = edited.Length;
                if (!string.IsNullOrWhiteSpace(edited)) PreviewScript();
                ShowToast("已更新脚本草稿，保存后生效。");
            }
            catch (InvalidDataException error) { ShowScriptError(error); }
            catch (Exception) { ShowToast("无法打开投稿要求，请检查当前期刊和脚本。"); }
        }
    }
}
