using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Web.Script.Serialization;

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

    internal static partial class JournalFile
    {
        internal static void Write(string path, JournalStandard value)
        {
            if (value == null) throw Invalid();
            JournalStandards.Validate(value, false);
            var payload = new
            {
                Schema, Version = PortableVersion(value.RuleScript.Length != 0, value.HasProvenance),
                Journal = Definition(value)
            };
            string json = new JavaScriptSerializer { MaxJsonLength = Limit, RecursionLimit = 12 }.Serialize(payload);
            byte[] bytes = Utf8.GetBytes(json);
            if (bytes.Length > Limit) throw TooLarge();
            // Confirm the exact encoded representation is importable before touching the destination.
            Parse(json, false);
            SettingsStore.WriteExport(path, bytes);
        }
    }
}
