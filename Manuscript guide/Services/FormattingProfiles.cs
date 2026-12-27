using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    // Profile values are named primitives. An absent key means "do not touch".
    internal static class FormattingProfiles
    {
        internal static ProfileMap Copy(ProfileMap source)
        {
            var result = new ProfileMap(StringComparer.OrdinalIgnoreCase);
            if (source != null)
                foreach (var pair in source)
                    result.Add(pair.Key, new Dictionary<string, object>(pair.Value));
            return result;
        }

        internal static string Name(string value)
        {
            string name = (value ?? "").Trim();
            if (name.Length == 0 || name.Length > 40 || name.Any(char.IsControl))
                throw new InvalidOperationException("请填写 1–40 个字符的方案名称，不能包含换行或制表符。");
            if (string.Equals(name, "__type", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("此名称由 JSON 配置保留，请使用其他方案名称。");
            return name;
        }

        internal static void Save(ProfileMap profiles, string name, SelectionFormatOptions options, bool overwrite)
        {
            name = Name(name);
            if (!overwrite && profiles.ContainsKey(name))
                throw new InvalidOperationException("存在同名方案，请确认覆盖或修改名称。");
            options.Validate();
            var values = new Dictionary<string, object>();
            foreach (var property in typeof(SelectionFormatOptions).GetProperties())
            {
                object value = property.GetValue(options);
                if (value != null) values.Add(property.Name, value is SelectionAlignment alignment ? (int)alignment : value);
            }
            profiles[name] = values;
        }

        internal static SelectionFormatOptions Read(ProfileMap profiles, string name, bool checkFonts = true)
        {
            if (!profiles.TryGetValue(name, out var values) || values == null || values.Count == 0)
                throw new InvalidDataException("排版方案不存在或没有可用的设置。");
            var options = new SelectionFormatOptions();
            foreach (var pair in values)
            {
                var property = typeof(SelectionFormatOptions).GetProperty(pair.Key);
                object value = pair.Value;
                if (property != null && property.CanWrite && value != null)
                {
                    var target = Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType;
                    if (target == typeof(float) && (value is int || value is float || value is double || value is decimal))
                        value = Convert.ToSingle(value, CultureInfo.InvariantCulture);
                    else if (target == typeof(SelectionAlignment) && value is int index)
                        value = (SelectionAlignment)index;
                    if (target.IsInstanceOfType(value) && (!(value is string text) ||
                        (!string.IsNullOrWhiteSpace(text) && text.Length <= 128 && !text.Any(char.IsControl))))
                    {
                        property.SetValue(options, value);
                        continue;
                    }
                }
                throw new InvalidDataException($"方案“{name}”的项目“{pair.Key}”无效。");
            }
            // A font removed after saving must not prevent loading other preferences.
            var validation = options.Copy();
            if (!checkFonts)
            {
                validation.LatinFont = validation.EastAsianFont = null;
                if (!validation.HasFont && !validation.HasParagraph) return options;
            }
            try { validation.Validate(); }
            catch (InvalidOperationException ex)
            {
                throw new InvalidDataException($"方案“{name}”无法使用。{ex.Message}", ex);
            }
            return options;
        }

        internal static ProfileMap Parse(object raw, bool checkFonts)
        {
            if (!(raw is IDictionary<string, object> map))
                throw new InvalidDataException("排版方案应为具名的设置集合。");
            var profiles = Copy(null);
            foreach (var pair in map)
            {
                string name = Name(pair.Key);
                if (profiles.ContainsKey(name) || !(pair.Value is Dictionary<string, object> values))
                    throw new InvalidDataException($"排版方案“{name}”重复或格式不正确。");
                profiles.Add(name, values);
                Read(profiles, name, checkFonts);
            }
            return profiles;
        }
    }
}
