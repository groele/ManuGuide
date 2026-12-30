using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    // Only names and stable rule identifiers are persisted. A profile never
    // contains manuscript text, issue locations, replacement text or a scope.
    internal sealed class BatchRuleProfiles
    {
        internal sealed class Profile
        {
            public string Name { get; }
            internal readonly string Revision;
            internal readonly string[] Keys;

            internal Profile(string name, string revision, string[] keys)
            {
                Name = name;
                Revision = revision;
                Keys = keys;
            }
        }

        private const int MaxProfiles = 64, MaxRules = 600, MaxBytes = 1024 * 1024;
        private readonly string folder;
        private string PathName => Path.Combine(folder, "rules.xml");
        private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;

        internal BatchRuleProfiles(string directory = null)
        {
            folder = directory ?? Path.Combine(Environment.GetFolderPath(
                Environment.SpecialFolder.LocalApplicationData), "ManuscriptGuide", "BatchProfiles");
        }

        internal static string KeyFor(IGrouping<string, IssueItem> group)
        {
            if (string.IsNullOrWhiteSpace(group.Key)) return null;
            if (!group.Key.StartsWith("custom.", StringComparison.Ordinal)) return group.Key;

            // Custom categories can have the same caption across journals, or
            // represent several rules. Only reuse the exact same set of rule IDs.
            string journal = SettingsManager.Current.ActiveJournalId;
            if (string.IsNullOrWhiteSpace(journal) || journal.Contains("\u001f") ||
                group.Any(i => string.IsNullOrWhiteSpace(i.Subtype) || i.Subtype.Contains("\u001f") ||
                    i.JournalRuleStamp?.StartsWith(journal + "\u001f", StringComparison.Ordinal) != true))
                return null;
            var ids = group.Select(i => i.Subtype).Distinct(StringComparer.Ordinal).OrderBy(id => id, StringComparer.Ordinal);
            return "journal." + Digest(journal) + "." + Digest(journal + "\u001f" + string.Join("\u001f", ids));
        }

        private static string Digest(string value)
        {
            using (var sha = SHA256.Create())
                return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(value)));
        }

        // A mixed profile may also contain common built-in rules. Do not
        // silently select those if its journal ownership cannot be established.
        internal static bool MatchesJournal(Profile profile, IEnumerable<string> available)
        {
            string prefix = "journal." + Digest(SettingsManager.Current.ActiveJournalId ?? "") + ".";
            var legacy = new HashSet<string>(available.Where(k => k?.StartsWith(prefix, StringComparison.Ordinal) == true)
                .Select(k => "journal." + k.Substring(prefix.Length)), StringComparer.Ordinal);
            return profile.Keys.All(key => !key.StartsWith("journal.", StringComparison.Ordinal) ||
                key.StartsWith(prefix, StringComparison.Ordinal) || legacy.Contains(key));
        }

        internal static bool TakeKey(HashSet<string> remaining, string key)
        {
            if (key == null) return false;
            if (remaining.Remove(key)) return true;
            return key.StartsWith("journal.", StringComparison.Ordinal) &&
                remaining.Remove("journal." + key.Substring(key.LastIndexOf('.') + 1));
        }

        internal static string UnmatchedReason(string key)
        {
            if (key.StartsWith("journal.", StringComparison.Ordinal)) return "期刊或本次命中的规则组合不同";
            if (key == "cleanup.selection_english") return "英文连续空格 · 当前选区无可修复项";
            if (key == "cleanup.selection_han") return "汉字间空格 · 当前选区无可修复项";
            if (key == "cleanup.selection_mark") return "中文标点空格 · 当前选区无可修复项";
            var rule = DiagnosticRuleRegistry.FindByKey(key);
            if (rule == null) return key + " · 规则已不可用";
            if (rule.AutoFixPolicy != AutoFixPolicy.Safe) return rule.Title + " · 需人工核对";
            if (!SettingsManager.IsRuleEnabled(rule.ModuleType, rule.RuleId)) return rule.Title + " · 已停用";
            return rule.Title + " · 当前范围无可修复项";
        }

        private static bool ValidName(string name) => !string.IsNullOrWhiteSpace(name) &&
            name.Length <= 40 && name == name.Trim() && !name.Any(char.IsControl);

        private static bool ValidKeys(string[] keys) => keys.Length > 0 && keys.Length <= MaxRules &&
            keys.All(k => !string.IsNullOrWhiteSpace(k) && k.Length <= 128 && !k.Any(char.IsControl)) &&
            keys.Distinct(StringComparer.Ordinal).Count() == keys.Length;

        internal List<Profile> Read()
        {
            var items = new List<Profile>();
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = MaxBytes
            };
            try
            {
                using (var stream = File.Open(PathName, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                {
                    if (stream.Length > MaxBytes) throw new InvalidDataException();
                    using (var reader = XmlReader.Create(stream, settings))
                    {
                        var root = XElement.Load(reader);
                        if (root.Name != "profiles" || (string)root.Attribute("version") != "1")
                            throw new InvalidDataException();
                        var names = new HashSet<string>(Names);
                        foreach (var node in root.Elements())
                        {
                            string name = (string)node.Attribute("name");
                            string revision = (string)node.Attribute("revision");
                            string[] keys = node.Elements().Select(x => x.Name == "rule" ? (string)x.Attribute("key") : null).ToArray();
                            if (node.Name != "profile" || !Guid.TryParseExact(revision, "N", out _) ||
                                !ValidName(name) || !names.Add(name) || !ValidKeys(keys) || items.Count == MaxProfiles)
                                throw new InvalidDataException();
                            items.Add(new Profile(name, revision, keys));
                        }
                    }
                }
            }
            catch (FileNotFoundException) { }
            catch (DirectoryNotFoundException) { }
            return items.OrderBy(p => p.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
        }

        private static void CheckCurrent(List<Profile> items, Profile expected)
        {
            if (expected != null && !items.Any(p => Names.Equals(p.Name, expected.Name) && p.Revision == expected.Revision))
                throw new InvalidOperationException("方案已在其他窗口更改。请重新打开常用方案。");
        }

        internal void Verify(Profile expected) => CheckCurrent(Read(), expected);

        internal Profile Save(string name, IEnumerable<string> keys, Profile previous = null)
        {
            name = name?.Trim();
            if (!ValidName(name)) throw new InvalidOperationException("请输入 1 至 40 个字符的方案名称。");
            string[] selected = keys.OrderBy(k => k, StringComparer.Ordinal).ToArray();
            if (!ValidKeys(selected)) throw new InvalidOperationException("请选择可复用的规则。");
            var next = new Profile(name, Guid.NewGuid().ToString("N"), selected);
            Change(previous, next);
            return next;
        }

        internal void Delete(Profile previous) => Change(previous ?? throw new ArgumentNullException(nameof(previous)), null);

        private void Change(Profile previous, Profile next)
        {
            Directory.CreateDirectory(folder);
            PackageReader.ValidateLocal(folder);
            using (new FileStream(Path.Combine(folder, "write.lock"), FileMode.CreateNew, FileAccess.Write,
                FileShare.None, 1, FileOptions.DeleteOnClose))
            {
                var items = Read();
                CheckCurrent(items, previous);
                if (previous != null) items.RemoveAll(p => Names.Equals(p.Name, previous.Name));
                if (next != null)
                {
                    if (items.Any(p => Names.Equals(p.Name, next.Name)))
                        throw new InvalidOperationException("名称已存在，请换个名称或选择该方案后点“更新”。");
                    if (items.Count == MaxProfiles) throw new InvalidOperationException("已保存 64 个方案，请先删除不用的方案。");
                    items.Add(next);
                }
                var document = new XElement("profiles", new XAttribute("version", "1"),
                    items.Select(p => new XElement("profile", new XAttribute("name", p.Name),
                        new XAttribute("revision", p.Revision), p.Keys.Select(k => new XElement("rule", new XAttribute("key", k))))));
                string temp = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    using (var stream = File.Open(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        document.Save(stream);
                        if (stream.Length > MaxBytes) throw new InvalidOperationException("方案文件已满，请先删除不用的方案。");
                        stream.Flush(true);
                    }
                    if (File.Exists(PathName)) File.Replace(temp, PathName, null);
                    else File.Move(temp, PathName);
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
        }
    }
}
