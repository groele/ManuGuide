using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSettingsStoreTests()
        {
            RunBackupTest("All export paths protect live settings, lock and recovery originals", root =>
            {
                string path = Path.Combine(root, "settings.json");
                string recovery = Path.Combine(root, "settings-recovery-" + Guid.NewGuid().ToString("N") + ".json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    CheckBackup(SettingsManager.TrySaveReviewPreferences(true, true, out _), "seed settings");
                    byte[] original = File.ReadAllBytes(path);
                    File.WriteAllBytes(recovery, original);
                    var sample = JournalFileSample();
                    ExpectJournalFailure(() => JournalFile.Write(Path.Combine(root, "sub", "..", "SETTINGS.JSON"), sample),
                        "journal overwrote live settings");
                    ExpectJournalFailure(() => SettingsManager.WriteSettings(path, new PluginSettings()), "settings self-export");
                    ExpectJournalFailure(() => JournalFile.Write(recovery, sample), "overwrote original recovery file");
                    ExpectJournalFailure(() => SettingsStore.WriteExport(path + ".lock", original), "reserved lock name");
                    CheckBackup(!File.Exists(path + ".lock") && original.SequenceEqual(File.ReadAllBytes(path)) &&
                        original.SequenceEqual(File.ReadAllBytes(recovery)), "export touched protected files");
                    string other = Path.Combine(root, "copy", "settings.json");
                    JournalFile.Write(other, sample);
                    CheckBackup(JournalFile.Read(other).Id == sample.Id, "same name in another folder rejected");
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Whole settings import previews replaced journal sources, leaves declined data intact and preserves partial settings", root =>
            {
                string path = Path.Combine(root, "current.json");
                string other = Path.Combine(root, "old.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var seed = SettingsManager.CreateReadSnapshot();
                    var journal = new JournalStandard { Name = "Editorial", GuidelineSource = "Private source" };
                    seed.JournalStandards.Add(journal);
                    seed.ActiveJournalId = journal.Id;
                    CheckBackup(SettingsManager.TrySave(seed, out _), "seed journal sources");
                    var old = SettingsManager.CreateReadSnapshot();
                    JournalStandards.Active(old).GuidelineSource = "";
                    SettingsManager.WriteSettings(other, old);
                    byte[] original = File.ReadAllBytes(path);
                    var notices = new System.Collections.Generic.List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        CheckBackup(!pane.TryImportSettings(other) && notices.Count == 1 &&
                            notices[0].Contains("1 个期刊") && !notices[0].Contains("Private source") &&
                            original.SequenceEqual(File.ReadAllBytes(path)), "unconfirmed import modified sources");
                        var replaced = new PluginSettings();
                        replaced.JournalStandards.Add(new JournalStandard { Name = journal.Name, GuidelineSource = "Private source" });
                        CheckBackup(SettingsManager.ChangedJournalSources(SettingsManager.Current, replaced) == 1,
                            "same name concealed a missing journal");
                        File.WriteAllText(other, "{\"CompactReview\":true}", new UTF8Encoding(false));
                        CheckBackup(pane.TryImportSettings(other) && notices.Count == 1 && SettingsManager.Current.CompactReview &&
                            JournalStandards.Active(SettingsManager.Current).SameProvenance(journal), "partial settings replaced journal data");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Settings use one typed, bounded UTF-8 codec and normalize rule keys without a pane", root =>
            {
                string path = Path.Combine(root, "import.json");
                var previous = new PluginSettings { AdvanceReview = true, OpenPaneOnStartup = false };
                File.WriteAllText(path, "{\"EnabledRules\":{\"global.auto_backup_before_bulk_fix\":false," +
                    "\"sub.element_formula_subscript\":false},\"WhitelistCasing\":\"/Date(0)/ μm\"}", new UTF8Encoding(true));
                var read = SettingsManager.ReadImport(path, previous);
                CheckBackup(!read.EnabledRules["global.auto_backup_before_bulk_fix"] && !read.EnabledRules["sub.element_formula_subscript"] && read.AdvanceReview &&
                    !read.OpenPaneOnStartup && read.WhitelistCasing == "/Date(0)/ μm" && previous.EnabledRules.Count == 0,
                    "headless migration changed a literal or ignored explicit switches");
                void Reject()
                {
                    try { SettingsManager.ReadImport(path, previous); }
                    catch (InvalidDataException) { return; }
                    CheckBackup(false, "invalid import accepted");
                }
                foreach (string json in new[]
                {
                    "{\"AutoBackup\":\"false\"}", "{\"AutoBackup\":true,\"AutoBackup\":false}",
                    "{\"AutoBackup\":true,\"auTOBackup\":false}", "{\"AutoBackup\":true,\"\\u0041utoBackup\":false}",
                    "{\"EnabledRules\":{\"cap.x\":false,\"CAP.X\":true}}", "{\"EnabledRules\":{\"cap.x\":1}}",
                    "{\"CasingRatioThreshold\":49}", "{\"CasingRatioThreshold\":96}", "{\"CasingRatioThreshold\":70.0}",
                    "{\"MaxAcronymLagCharacters\":-1}", "{\"WhitelistAcronyms\":null}", "{\"Colors\":{\"sub\":\"#xx4400\"}}",
                    "{\"Colors\":{\"__t\\u0079pe\":\"#FFFFFF\"}}", "{\"WhitelistCasing\":\"\\uD800\"}",
                    "{\"AutoBackup\":true,}", "{\"AutoBackup\":true} {}", "{\"OpenPaneOnStartup\":true,\"extra\":0}"
                })
                {
                    File.WriteAllText(path, json, new UTF8Encoding(false));
                    Reject();
                }
                File.WriteAllBytes(path, new byte[] { 0x7b, 0xc0, 0xaf, 0x7d });
                Reject();
                using (var file = File.Create(path)) file.SetLength(SettingsStore.Limit + 1L);
                Reject();
                CheckBackup(previous.AdvanceReview && !previous.OpenPaneOnStartup && previous.EnabledRules.Count == 0,
                    "rejected import mutated the original settings");
                return Task.CompletedTask;
            });

            RunBackupTest("Unreadable settings cannot be overwritten and damaged bytes survive a successful recovery", root =>
            {
                string path = Path.Combine(root, "settings.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    byte[] damaged = { 0xef, 0xbb, 0xbf, 0x7b, 0x22, 0xff, 0x7d };
                    File.WriteAllBytes(path, damaged);
                    using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                        SettingsManager.Load();
                    CheckBackup(!string.IsNullOrEmpty(SettingsManager.LoadWarning) &&
                        !SettingsManager.TrySaveReviewPreferences(true, true, out _) &&
                        File.ReadAllBytes(path).SequenceEqual(damaged), "unreadable file silently replaced");
                    SettingsManager.Load();
                    string name = Regex.Match(SettingsManager.LoadWarning ?? "", @"settings-recovery-[0-9a-f]{32}\.json").Value;
                    string backup = Path.Combine(root, name);
                    CheckBackup(name.Length > 0 && Directory.GetFiles(root).Length == 1 &&
                        File.ReadAllBytes(path).SequenceEqual(damaged), "load changed the damaged file or omitted its recovery name");
                    var invalid = SettingsManager.CreateReadSnapshot();
                    invalid.CasingRatioThreshold = 101;
                    CheckBackup(!SettingsManager.TrySave(invalid, out _) && File.ReadAllBytes(path).SequenceEqual(damaged) &&
                        !File.Exists(backup), "validation failure consumed the original");
                    using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                        CheckBackup(!SettingsManager.TrySaveReviewPreferences(true, false, out _), "locked file replaced");
                    CheckBackup(Directory.GetFiles(root).Length == 1 && File.ReadAllBytes(path).SequenceEqual(damaged),
                        "I/O failure created a partial backup or left a lock");
                    CheckBackup(SettingsManager.TrySaveReviewPreferences(true, false, out var error), "recovery failed " + error);
                    CheckBackup(File.Exists(backup) && File.ReadAllBytes(backup).SequenceEqual(damaged) &&
                        SettingsManager.LoadWarning.Contains(name) && SettingsManager.ReadImport(path, new PluginSettings()).CompactReview,
                        "recovery did not preserve the exact original bytes and displayed name");
                    CheckBackup(SettingsManager.TrySaveReviewPreferences(false, true, out _) &&
                        Directory.GetFiles(root).Length == 2 && File.ReadAllBytes(backup).SequenceEqual(damaged),
                        "a later save rewrote or duplicated the backup");
                    SettingsManager.Load();
                    CheckBackup(SettingsManager.Current.AdvanceReview && string.IsNullOrEmpty(SettingsManager.LoadWarning),
                        "valid repaired file still reported as damaged");
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Revision checks reject stale drafts, same-size external replacements and deleted settings", root =>
            {
                string path = Path.Combine(root, "settings.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    int registered = SettingsManager.Current.EnabledRules.Count;
                    SettingsManager.IsRuleEnabled("future", "unknown");
                    CheckBackup(SettingsManager.Current.EnabledRules.Count == registered, "a rule lookup changed committed settings");
                    var first = SettingsManager.CreateReadSnapshot();
                    var stale = SettingsManager.CreateReadSnapshot();
                    first.WhitelistCasing = "Alpha";
                    CheckBackup(SettingsManager.TrySave(first, out var error), "first draft " + error);
                    byte[] before = File.ReadAllBytes(path);
                    var committed = SettingsManager.Current;
                    stale.WhitelistCasing = "Stale";
                    CheckBackup(!SettingsManager.TrySave(stale, out error) && !string.IsNullOrWhiteSpace(error) &&
                        ReferenceEquals(SettingsManager.Current, committed) && File.ReadAllBytes(path).SequenceEqual(before),
                        "stale draft overwrote a newer value");
                    string encoded = Encoding.UTF8.GetString(before);
                    CheckBackup(!encoded.Contains("\"Revision\"") && !encoded.Contains(root), "internal state leaked to JSON");
                    DateTime stamp = File.GetLastWriteTimeUtc(path);
                    byte[] external = Encoding.UTF8.GetBytes(encoded.Replace("Alpha", "Bravo"));
                    CheckBackup(!external.SequenceEqual(before) && external.Length == before.Length, "fixture not replaced");
                    File.WriteAllBytes(path, external);
                    File.SetLastWriteTimeUtc(path, stamp);
                    CheckBackup(!SettingsManager.TrySaveReviewPreferences(true, false, out error) &&
                        !string.IsNullOrEmpty(error) && File.ReadAllBytes(path).SequenceEqual(external) &&
                        ReferenceEquals(SettingsManager.Current, committed), "external edit lost despite equal timestamp and length");
                    SettingsManager.Load();
                    CheckBackup(SettingsManager.Current.WhitelistCasing == "Bravo" &&
                        SettingsManager.TrySaveReviewPreferences(true, false, out _), "reload did not accept the new origin");
                    var prior = SettingsManager.Current;
                    File.Delete(path);
                    CheckBackup(!SettingsManager.TrySaveReviewPreferences(false, false, out _) &&
                        ReferenceEquals(SettingsManager.Current, prior) && !File.Exists(path), "deleted settings resurrected");
                }
                return Task.CompletedTask;
            });

            RunBackupTest("An intervening file, busy writer or changed damaged original blocks a pending commit", root =>
            {
                string path = Path.Combine(root, "settings.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var draft = SettingsManager.CreateReadSnapshot();
                    const string broken = "{\"AutoBackup\":";
                    File.WriteAllText(path, broken, new UTF8Encoding(false));
                    CheckBackup(!SettingsManager.TrySave(draft, out _) && File.ReadAllText(path) == broken,
                        "a late file was overwritten by initial defaults");
                    SettingsManager.Load();
                    CheckBackup(!string.IsNullOrEmpty(SettingsManager.LoadWarning), "bad syntax ignored");
                    const string repaired = "{\"EnabledRules\":{\"global.auto_backup_before_bulk_fix\":false}}";
                    File.WriteAllText(path, repaired, new UTF8Encoding(false));
                    CheckBackup(!SettingsManager.TrySaveReviewPreferences(true, true, out _) &&
                        File.ReadAllText(path) == repaired && Directory.GetFiles(root).Length == 1, "external repair lost");
                    SettingsManager.Load();
                    using (File.Open(path + ".lock", FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
                        CheckBackup(!SettingsManager.TrySaveReviewPreferences(true, true, out _), "saved while another writer owns the lock");
                    CheckBackup(File.ReadAllText(path) == repaired && File.Exists(path + ".lock") &&
                        !SettingsManager.Current.EnabledRules["global.auto_backup_before_bulk_fix"], "busy writer lost ownership or state");
                }
                return Task.CompletedTask;
            });
        }
    }
}
