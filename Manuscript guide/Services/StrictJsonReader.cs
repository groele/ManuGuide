using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Manuscript_guide.Services
{
    // JavaScriptSerializer is intentionally write-only. Its object reader accepts
    // duplicate members and can interpret __type or date strings before validation.
    internal sealed class StrictJsonReader
    {
        private static readonly Regex Number = new Regex(@"\G-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?",
            RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        private readonly string text;
        private int pos, nodes;
        private static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);
        private readonly int maxNodes;
        private readonly string label;

        internal StrictJsonReader(string text, string label, int maxNodes = 100000)
        {
            this.text = text;
            this.label = label;
            this.maxNodes = maxNodes;
        }

        private InvalidDataException Invalid() =>
            new InvalidDataException(label + "不是有效的 JSON，或包含重复字段、无效字符或过多嵌套。");

        internal object Read()
        {
            object value = Value(0);
            Skip();
            if (pos != text.Length) throw Invalid();
            return value;
        }

        private void Skip()
        {
            while (pos < text.Length && " \t\r\n".IndexOf(text[pos]) >= 0) pos++;
        }

        private bool Take(char c)
        {
            Skip();
            if (pos == text.Length || text[pos] != c) return false;
            pos++;
            return true;
        }

        private object Value(int depth)
        {
            if (depth > 8 || ++nodes > maxNodes) throw Invalid();
            if (Take('{'))
            {
                var map = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                if (Take('}')) return map;
                do
                {
                    string key = Quoted();
                    if (string.Equals(key, "__type", StringComparison.OrdinalIgnoreCase) ||
                        map.ContainsKey(key) || !Take(':')) throw Invalid();
                    map.Add(key, Value(depth + 1));
                } while (Take(','));
                if (!Take('}')) throw Invalid();
                return map;
            }
            if (Take('['))
            {
                var list = new List<object>();
                if (Take(']')) return list;
                do { list.Add(Value(depth + 1)); } while (Take(','));
                if (!Take(']')) throw Invalid();
                return list;
            }
            if (pos == text.Length) throw Invalid();
            if (text[pos] == '"') return Quoted();
            if (string.CompareOrdinal(text, pos, "true", 0, 4) == 0) { pos += 4; return true; }
            if (string.CompareOrdinal(text, pos, "false", 0, 5) == 0) { pos += 5; return false; }
            if (string.CompareOrdinal(text, pos, "null", 0, 4) == 0) { pos += 4; return null; }
            var token = Number.Match(text, pos);
            if (!token.Success || token.Length > 48) throw Invalid();
            pos += token.Length;
            string raw = token.Value;
            if (int.TryParse(raw, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var integer)) return integer;
            if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
                !double.IsNaN(number) && !double.IsInfinity(number) &&
                (number != 0 || !raw.Split('e', 'E')[0].Any(c => c >= '1' && c <= '9'))) return number;
            throw Invalid();
        }

        private string Quoted()
        {
            if (!Take('"')) throw Invalid();
            var value = new StringBuilder();
            while (pos < text.Length)
            {
                char c = text[pos++];
                if (c == '"')
                {
                    string decoded = value.ToString();
                    try { Utf8.GetByteCount(decoded); }
                    catch (EncoderFallbackException) { throw Invalid(); }
                    return decoded;
                }
                if (c < ' ') throw Invalid();
                if (c == '\\')
                {
                    if (pos == text.Length) throw Invalid();
                    char escape = text[pos++];
                    if (escape == 'u')
                    {
                        if (pos > text.Length - 4 || !ushort.TryParse(text.Substring(pos, 4), NumberStyles.AllowHexSpecifier,
                            CultureInfo.InvariantCulture, out var code)) throw Invalid();
                        c = (char)code;
                        pos += 4;
                    }
                    else
                    {
                        int i = "\"\\/bfnrt".IndexOf(escape);
                        if (i < 0) throw Invalid();
                        c = "\"\\/\b\f\n\r\t"[i];
                    }
                }
                value.Append(c);
            }
            throw Invalid();
        }
    }
}
