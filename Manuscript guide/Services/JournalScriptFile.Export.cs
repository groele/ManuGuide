using System.Text;

namespace Manuscript_guide.Services
{
    internal static partial class JournalScriptFile
    {
        internal static void Write(string path, string source)
        {
            ValidateSource(source);
            SettingsStore.WriteExport(path, Utf8.GetBytes(source));
        }
    }
}
