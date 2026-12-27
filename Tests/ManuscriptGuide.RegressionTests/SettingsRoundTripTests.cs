using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSettingsRoundTripTests()
        {
            Run("Legacy settings retain startup choice and fill only missing rules", () =>
            {
                var prior = new PluginSettings { OpenPaneOnStartup = false, CompactReview = true, AdvanceReview = true };
                var legacy = SettingsManager.ParseSettings(
                    "{\"AutoBackup\":false,\"PreserveUserHighlights\":false,\"EquationPunctuation\":false," +
                    "\"EnabledRules\":{\"punc.equation_spacing\":true},\"Colors\":{\"cap\":\"#112233\"}}", prior);
                AssertTrue(!legacy.OpenPaneOnStartup && legacy.AdvanceReview && legacy.CompactReview && !legacy.EnabledRules["global.auto_backup_before_bulk_fix"] &&
                    !legacy.EnabledRules["global.preserve_user_highlights"] &&
                    legacy.EnabledRules["punc.equation_spacing"] && !legacy.EnabledRules["punc.equation_terminal_punctuation"] &&
                    legacy.Colors["cap"] == "#112233" && legacy.Colors.ContainsKey("cleanup") &&
                    legacy.Colors.ContainsKey("consistency"), "migration overwrote explicit or legacy preferences");
                var minimal = SettingsManager.ParseSettings("{\"VariableLock\":false}", prior);
                AssertTrue(!minimal.EnabledRules["cap.physical_variable_casing_lock"] &&
                    !prior.OpenPaneOnStartup && prior.EnabledRules.Count == 0, "legacy import changed active settings");
                foreach (var text in new[] { "null", "{}", "{\"unrelated\":true}", "{\"OpenPaneOnStartup\":null}", "{\"CompactReview\":1}", "{\"AdvanceReview\":\"false\"}" })
                {
                    try { SettingsManager.ParseSettings(text, prior); }
                    catch (InvalidDataException) { continue; }
                    throw new InvalidOperationException("invalid settings silently reset preferences");
                }
            });
            RunBackupTest("Settings round trip and failed atomic replacement preserve the last good file", root =>
            {
                string path = Path.Combine(root, "settings.json");
                var current = new PluginSettings();
                var candidate = new PluginSettings { OpenPaneOnStartup = false, CompactReview = true, AdvanceReview = true, WhitelistCasing = "Raman, 稿件" };
                candidate.EnabledRules["cleanup.unit_nbsp"] = true;
                CheckBackup(SettingsManager.TryCommit(path, candidate, ref current, out var error) && error == null,
                    "initial save");
                candidate.EnabledRules["cleanup.unit_nbsp"] = false;
                var restored = SettingsManager.ParseSettings(File.ReadAllText(path), new PluginSettings());
                CheckBackup(!restored.OpenPaneOnStartup && restored.AdvanceReview && restored.CompactReview && restored.WhitelistCasing == "Raman, 稿件" &&
                    restored.EnabledRules["cleanup.unit_nbsp"] && current.EnabledRules["cleanup.unit_nbsp"],
                    "round trip or draft isolation");
                byte[] before = File.ReadAllBytes(path);
                var committed = current;
                candidate.OpenPaneOnStartup = true;
                using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    CheckBackup(!SettingsManager.TryCommit(path, candidate, ref current, out error) &&
                        !string.IsNullOrWhiteSpace(error), "replaced a locked file");
                }
                CheckBackup(ReferenceEquals(current, committed) && !current.OpenPaneOnStartup &&
                    File.ReadAllBytes(path).SequenceEqual(before) && Directory.GetFiles(root).Length == 1,
                    "failed save changed prior data or leaked temporary file");
                CheckBackup(SettingsManager.TryCommit(path, candidate, ref current, out error) &&
                    SettingsManager.ParseSettings(File.ReadAllText(path), committed).OpenPaneOnStartup &&
                    Directory.GetFiles(root).Length == 1, "replacement after unlocking");
                return Task.CompletedTask;
            });
        }
    }
}
