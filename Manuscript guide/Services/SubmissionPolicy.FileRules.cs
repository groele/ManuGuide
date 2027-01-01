using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Services
{
    internal sealed partial class SubmissionPolicy
    {
        private readonly Dictionary<PackageRole, (int Min, int Max)> fileRules =
            new Dictionary<PackageRole, (int Min, int Max)>();
        internal IReadOnlyDictionary<PackageRole, (int Min, int Max)> FileRules => fileRules;

        internal void AddFile(string role, string min, string max, int line)
        {
            PackageRole kind;
            switch (role)
            {
                case "captions": kind = PackageRole.Captions; break;
                case "supplement": kind = PackageRole.Supplement; break;
                case "response": kind = PackageRole.Response; break;
                default: throw new InvalidDataException("文件角色支持 captions、supplement、response。主稿固定为一份。");
            }
            if (fileRules.ContainsKey(kind)) throw new InvalidDataException("每种文件角色只能设置一次。");
            const int limit = PackageAudit.MaxFiles - 1;
            int ParseCount(string raw)
            {
                if (string.IsNullOrEmpty(raw) || raw.Length > 2 || raw.Any(c => c < '0' || c > '9') ||
                    !int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int value) || value > limit)
                    throw new InvalidDataException($"文件份数应为 0 至 {limit} 的整数。");
                return value;
            }
            int low = ParseCount(min), high = ParseCount(max);
            if (low > high) throw new InvalidDataException("文件最少份数不能大于最多份数。");
            if (fileRules.Values.Sum(range => range.Min) + low > limit)
                throw new InvalidDataException($"除一份主稿外，各类附件的最少份数合计不能超过 {limit} 份。");
            var label = PackageRequirements.Describe(kind, low, high);
            fileRules.Add(kind, (low, high));
            entries.Add(new Entry
            {
                Key = "file-" + role, Line = line, Label = label, BlindLabel = label,
                Statement = "file " + role + " " + low.ToString(CultureInfo.InvariantCulture) + " " +
                    high.ToString(CultureInfo.InvariantCulture)
            });
        }
    }
}
