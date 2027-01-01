using System.Globalization;
using System.IO;
using System.Text;

namespace Manuscript_guide.Services
{
    internal static class PortableInput
    {
        private static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);
        internal static string ReadText(string path, int limit, string label) =>
            Decode(ReadBytes(path, limit, label), label);

        internal static byte[] ReadBytes(string path, int limit, string label)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (stream.Length > limit)
                    throw new InvalidDataException(limit < 1024 * 1024
                        ? $"{label}不能超过 {limit / 1024} KiB。"
                        : $"{label}不能超过 {limit / (1024 * 1024)} MiB。");
                var bytes = new byte[(int)stream.Length];
                for (int offset = 0; offset < bytes.Length;)
                {
                    int count = stream.Read(bytes, offset, bytes.Length - offset);
                    if (count == 0) throw new EndOfStreamException();
                    offset += count;
                }
                return bytes;
            }
        }

        internal static string Decode(byte[] bytes, string label)
        {
            int start = bytes.Length >= 3 && bytes[0] == 0xef && bytes[1] == 0xbb && bytes[2] == 0xbf ? 3 : 0;
            try { return Utf8.GetString(bytes, start, bytes.Length - start); }
            catch (DecoderFallbackException ex) { throw new InvalidDataException(label + "必须使用 UTF-8 编码。", ex); }
        }

    }
}
