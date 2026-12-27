using System;
using System.IO;
using System.Text;

namespace Manuscript_guide.Services
{
    // .mgs contains UTF-8 source only. Write permission is a local journal
    // preference and is never inferred from a script file or a pasted "fix".
    internal static partial class JournalScriptFile
    {
        internal const int MaxLength = JournalScriptCompiler.MaxSourceLength;
        private static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);

        internal static void ValidateSource(string source)
        {
            if (source == null || source.Length > MaxLength)
                throw new InvalidDataException("规则脚本最多 32,768 个字符。");
            foreach (char c in source)
                if ((char.IsControl(c) && c != '\n' && c != '\r' && c != '\t') ||
                    c == '\u2028' || c == '\u2029' || c == '\ufeff')
                    throw new InvalidDataException("脚本包含不可识别的控制符，请使用普通换行和制表符。");
            try { Utf8.GetByteCount(source); }
            catch (EncoderFallbackException ex) { throw new InvalidDataException("脚本包含无效字符。", ex); }
        }

        internal static string Read(string path)
        {
            string source = PortableInput.ReadText(path, MaxLength * 3 + 3, "规则脚本");
            ValidateSource(source);
            return source;
        }

    }
}
