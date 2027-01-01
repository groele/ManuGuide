using System.Globalization;

namespace Manuscript_guide.Services
{
    internal interface IBackupSource
    {
        string FullName { get; }
        string Name { get; }
        bool Saved { get; }
        bool ReadOnly { get; }
        bool CanExportDocx { get; }
        string ExportFlatOpc();
    }
}
