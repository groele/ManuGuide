using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Services
{
    // A single portable journal. The payload cannot change application settings or resolve CLR types.
    internal static partial class JournalFile
    {
        private const int Limit = 2 * 1024 * 1024;
        private const string Schema = "ManuGuide.JournalStandard";
        private static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);
        private static readonly string[] LegacyRuleFields =
            { "Id", "Category", "Source", "Replacement", "Note", "Enabled", "MatchCase", "WholeWord", "AllowFix" };
        private static readonly string[] RuleFields = LegacyRuleFields.Concat(new[] { "Italic" }).ToArray();

        // Use the same representation for a journal inside settings and in
        // a standalone file. Plain journals and scripts retain their v1 / v2 forms.
        private static readonly string[] JournalFields = { "Id", "Name", "Rules", "Formats" };
        private static readonly string[] ScriptFields = { "RuleScript", "ScriptEnabled", "ScriptAllowFix" };

        internal static int PortableVersion(bool hasScript, bool hasProvenance) =>
            hasProvenance ? 3 : hasScript ? 2 : 1;

        internal static Dictionary<string, object> Definition(JournalStandard value)
        {
            var data = new Dictionary<string, object>
            {
                ["Id"] = value.Id, ["Name"] = value.Name, ["Rules"] = value.Rules, ["Formats"] = value.Formats
            };
            if (!string.IsNullOrEmpty(value.RuleScript))
            {
                data["RuleScript"] = value.RuleScript;
                data["ScriptEnabled"] = value.ScriptEnabled;
                data["ScriptAllowFix"] = value.ScriptAllowFix;
            }
            if (value.HasProvenance)
                data["Provenance"] = new Dictionary<string, object>
                {
                    ["Source"] = value.GuidelineSource, ["Revision"] = value.GuidelineRevision,
                    ["ReviewedOn"] = value.ReviewedOn
                };
            return data;
        }

        internal static JournalStandard Read(string path) =>
            ReadWithFontValidation(path, true);

        internal static JournalStandard ReadWithFontValidation(string path, bool checkFonts) =>
            ReadWithFontValidation(path, checkFonts, out _);

        internal static JournalStandard ReadWithFontValidation(string path, bool checkFonts, out int fileVersion) =>
            Parse(PortableInput.ReadText(path, Limit, "期刊规范文件"), checkFonts, out fileVersion);

        private static InvalidDataException TooLarge() => new InvalidDataException("期刊规范文件不能超过 2 MiB。");
        private static InvalidDataException Invalid() => new InvalidDataException("期刊规范文件损坏，或包含缺失、重复、未知或格式错误的字段。");

        private static Dictionary<string, object> Map(object value, params string[] fields)
        {
            if (!(value is Dictionary<string, object> map) ||
                (fields.Length > 0 && (map.Count != fields.Length || map.Keys.Any(k => !fields.Contains(k))))) throw Invalid();
            return map;
        }

        private static JournalStandard Parse(string json, bool checkFonts) => Parse(json, checkFonts, out _);

        private static JournalStandard Parse(string json, bool checkFonts, out int fileVersion)
        {
            var root = Map(new StrictJsonReader(json, "期刊规范文件").Read(), "Schema", "Version", "Journal");
            if (!(root["Schema"] is string schema) || schema != Schema) throw Invalid();
            if (!(root["Version"] is int version) || (version < 1 || version > 3))
                throw new InvalidDataException("不支持此期刊规范文件的版本。");
            fileVersion = version;
            var definition = Map(root["Journal"]);
            if (version != PortableVersion(definition.ContainsKey("RuleScript"), definition.ContainsKey("Provenance")))
                throw Invalid();
            var journal = ReadDefinition(definition, checkFonts);
            journal.ScriptAllowFix = false;
            return journal;
        }

        internal static JournalStandard ReadDefinition(object data, bool checkFonts)
        {
            var definition = Map(data);
            bool hasScript = definition.ContainsKey("RuleScript");
            bool hasProvenance = definition.TryGetValue("Provenance", out var provenance);
            var required = new List<string>(JournalFields);
            if (hasScript) required.AddRange(ScriptFields);
            if (hasProvenance) required.Add("Provenance");
            Map(data, required.ToArray());
            if (!(definition["Rules"] is IList<object> rules) || rules.Count > JournalStandards.RuleLimit) throw Invalid();
            var result = new JournalStandard
            {
                Id = Text(definition["Id"]), Name = Text(definition["Name"]),
                RuleScript = hasScript ? Text(definition["RuleScript"]) : "",
                ScriptEnabled = hasScript && Flag(definition["ScriptEnabled"]),
                ScriptAllowFix = hasScript && Flag(definition["ScriptAllowFix"]),
                Rules = new List<JournalRule>(),
                Formats = new Dictionary<string, Dictionary<string, object>>(StringComparer.OrdinalIgnoreCase)
            };
            if (hasProvenance)
            {
                var info = Map(provenance, "Source", "Revision", "ReviewedOn");
                result.GuidelineSource = Text(info["Source"]);
                result.GuidelineRevision = Text(info["Revision"]);
                result.ReviewedOn = Text(info["ReviewedOn"]);
                if (!result.HasProvenance) throw Invalid();
            }
            foreach (var row in rules)
            {
                // Version 1 predates the optional italic override. Missing and null both preserve the font.
                var r = Map(row);
                Map(r, r.TryGetValue("Italic", out var italic) ? RuleFields : LegacyRuleFields);
                result.Rules.Add(new JournalRule
                {
                    Id = Text(r["Id"]), Category = Text(r["Category"]), Source = Text(r["Source"]),
                    Replacement = Text(r["Replacement"]), Note = Text(r["Note"]), Enabled = Flag(r["Enabled"]),
                    MatchCase = Flag(r["MatchCase"]), WholeWord = Flag(r["WholeWord"]), AllowFix = Flag(r["AllowFix"]),
                    Italic = italic == null ? (bool?)null : Flag(italic)
                });
            }
            foreach (var format in Map(definition["Formats"]))
            {
                var properties = Map(format.Value);
                if (properties.Values.Any(v => !(v is bool || v is int || v is double || v is decimal || v is float || v is string)))
                    throw Invalid();
                if (result.Formats.ContainsKey(format.Key)) throw Invalid();
                result.Formats.Add(format.Key, new Dictionary<string, object>(properties, StringComparer.Ordinal));
            }
            JournalStandards.Validate(result, checkFonts);
            return result;
        }

        private static string Text(object value) => value as string ?? throw Invalid();
        private static bool Flag(object value) => value is bool flag ? flag : throw Invalid();
    }
}
