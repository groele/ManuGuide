using System;
using System.IO;
using System.Windows;
using Manuscript_guide.Services;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        internal static bool SavedVersionSource(Word.Document document, string path)
        {
            try
            {
                return document != null && document.Saved && !string.IsNullOrEmpty(document.Path) &&
                    string.Equals(document.FullName, path, StringComparison.OrdinalIgnoreCase);
            }
            catch (System.Runtime.InteropServices.COMException) { return false; }
        }

        private void ManuscriptVersions_Click(object sender, RoutedEventArgs args)
        {
            if (!IsIdle) return;
            try
            {
                string path;
                bool lookup = sender == btnVersionLookup;
                if (lookup)
                {
                    var picker = new OpenFileDialog { Title = "选取或输入原来的 DOCX 路径，可查找已移动或丢失的稿件",
                        Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx",
                        CheckFileExists = false, CheckPathExists = false, Multiselect = false, AddExtension = true };
                    if (picker.ShowDialog() != true || !IsIdle) return;
                    path = picker.FileName;
                }
                else
                {
                    var doc = GetActiveDocument();
                    if (doc == null || string.IsNullOrEmpty(doc.Path))
                    { ShowToast("请先在 Word 中将稿件保存为本机 DOCX。"); return; }
                    path = doc.FullName;
                }
                var store = new ManuscriptVersionStore(path);
                bool Ready() => IsIdle && SavedVersionSource(GetActiveDocument(), path);
                new ManuscriptVersionDialog(path, Ready, store).ShowFor(this);
            }
            catch (InvalidOperationException e) { ShowToast(e.Message); }
            catch (Exception) { ShowToast("无法打开稿件版本，请检查本机文件路径和权限。"); }
        }
    }
}
