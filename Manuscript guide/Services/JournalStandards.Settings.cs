using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace Manuscript_guide.Services
{
    internal static partial class JournalStandards
    {
        internal static JournalStandard ActiveForScan(PluginSettings settings) => Effective(Active(settings));

        internal static JournalStandard Active(PluginSettings settings) =>
            string.IsNullOrEmpty(settings?.ActiveJournalId) ? null :
                settings.JournalStandards?.FirstOrDefault(x => x?.Id == settings.ActiveJournalId);

        internal static void ValidateAll(PluginSettings settings, bool checkFonts)
        {
            if (settings.JournalStandards == null || settings.JournalStandards.Count > 100)
                throw new InvalidDataException("期刊列表无效，最多保存 100 个期刊。");
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var journal in settings.JournalStandards)
            {
                Validate(journal, checkFonts);
                if (!ids.Add(journal.Id) || !names.Add(journal.Name))
                    throw new InvalidDataException("期刊名称或标识重复，请换一个名称。");
            }
            if (settings.ActiveJournalId == null || (settings.ActiveJournalId != "" && Active(settings) == null))
                throw new InvalidDataException("已启用的期刊不在列表中。");
        }

        internal static JournalStandard ImportCopy(PluginSettings settings, JournalStandard source)
        {
            Validate(source, true);
            var result = source.Copy();
            result.ClearRepairPermissions();
            result.Id = Guid.NewGuid().ToString("N");
            foreach (var rule in result.Rules) rule.Id = Guid.NewGuid().ToString("N");
            var names = new HashSet<string>(settings.JournalStandards.Select(x => x.Name), StringComparer.OrdinalIgnoreCase);
            for (int i = 2; names.Contains(result.Name); ++i)
            {
                string suffix = " (" + i + ")";
                int n = Math.Min(60 - suffix.Length, source.Name.Length);
                if (char.IsHighSurrogate(source.Name[n - 1])) n--;
                result.Name = source.Name.Substring(0, n).TrimEnd() + suffix;
            }
            settings.JournalStandards.Add(result);
            return result;
        }
    }
}
