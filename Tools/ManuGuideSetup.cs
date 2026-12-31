// Per-user Word VSTO installer, compiled with the .NET Framework C# compiler.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Win32;

namespace ManuscriptGuideInstaller
{
    internal static class Program
    {
        internal const string Product = "Manuscript guide";
        internal const string Canonical = @"Software\Microsoft\Office\Word\Addins\" + Product;
        internal const string Legacy = @"Software\Microsoft\Office\Word\Addins\Manuscript_guide";
        internal const string Uninstall = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ManuscriptGuide";
        internal const string SetupName = "ManuGuide.Setup.exe";
        internal const string Manifest = Product + ".vsto";
        internal const string Library = Product + ".dll";
        internal static readonly string[] Payload = {
            Library, Library + ".manifest", Manifest, "Microsoft.Office.Tools.Common.v4.0.Utilities.dll"
        };
        private static readonly string[] AddinValues = { "FriendlyName", "Description", "Manifest", "LoadBehavior" };
        private static readonly string[] InstallValues = { "DisplayName", "DisplayVersion", "Publisher", "InstallLocation", "UninstallString" };
        private static readonly Assembly Self = Assembly.GetExecutingAssembly();
        private static readonly Version Version = Self.GetName().Version;
        private static readonly string Title = "ManuCheck " + Version.ToString(3);
        private const string Local = "|vstolocal";
        private const int MoveFileDelayUntilReboot = 4;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool MoveFileEx(string existingFileName, string newFileName, int flags);

        private static void ClearWordDisabledItems(RegistryKey root)
        {
            string[] versions = { "16.0", "15.0" };
            byte[] markerVsto = Encoding.Unicode.GetBytes(Manifest.ToLowerInvariant());
            byte[] markerDll = Encoding.Unicode.GetBytes(Library.ToLowerInvariant());
            foreach (string ver in versions)
            {
                string path = @"Software\Microsoft\Office\" + ver + @"\Word\Resiliency\DisabledItems";
                try
                {
                    using (var key = root.OpenSubKey(path, true))
                    {
                        if (key == null) continue;
                        string[] names = key.GetValueNames();
                        foreach (string valueName in names)
                        {
                            byte[] raw = key.GetValue(valueName, null, RegistryValueOptions.DoNotExpandEnvironmentNames) as byte[];
                            if (raw == null || raw.Length < markerDll.Length) continue;
                            string decoded = Encoding.Unicode.GetString(raw).ToLowerInvariant();
                            if (decoded.IndexOf(Manifest.ToLowerInvariant(), StringComparison.Ordinal) >= 0 ||
                                decoded.IndexOf(Library.ToLowerInvariant(), StringComparison.Ordinal) >= 0)
                            {
                                key.DeleteValue(valueName, false);
                            }
                        }
                    }
                }
                catch (UnauthorizedAccessException) { }
                catch (IOException) { }
                catch (System.Security.SecurityException) { }
            }
        }

        [STAThread]
        private static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            bool remove = args.Length == 1 && args[0].Equals("/uninstall", StringComparison.OrdinalIgnoreCase);
            bool unattended = args.Length == 1 && args[0].Equals("/install", StringComparison.OrdinalIgnoreCase);
            if (args.Length != 0 && !remove && !unattended) return 2;
            string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ManuscriptGuide");
            using (var mutex = new Mutex(false, @"Local\ManuGuideWordSetup"))
            {
                try
                {
                    try { if (!mutex.WaitOne(0)) throw new IOException("已有安装程序正在运行。"); }
                    catch (AbandonedMutexException) { }
                    RequireClosed();
                    if (!unattended && MessageBox.Show(remove
                        ? "确认卸载本机 ManuCheck 插件？文稿、备份与校对设置将保留。"
                        : "将为当前用户安装或修复 " + Title + "，并让 Word 使用安装目录中的插件。\n\n" + folder +
                          "\n\n安装后只启用此版本的加载入口。是否继续？",
                        Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return 2;
                    if (remove) Remove(Registry.CurrentUser, folder);
                    else Install(Registry.CurrentUser, folder, null);
                    if (!unattended) MessageBox.Show(remove ? "已卸载 ManuCheck。" :
                        "安装文件和 Word 加载路径已核对。\n\n请启动 Word，打开「ManuCheck → 校对面板」，核对首页显示「" +
                        Title + " · 本机安装」。", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 0;
                }
                catch (Exception ex)
                {
                    if (unattended) Console.Error.WriteLine(ex.Message);
                    else MessageBox.Show(ex.Message, Title + " · 操作未完成", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return 1;
                }
            }
        }

        private static void RequireClosed()
        {
            var processes = Process.GetProcessesByName("WINWORD");
            foreach (var process in processes) process.Dispose();
            if (processes.Length != 0) throw new IOException("请保存文稿并退出所有 Word 窗口后再试。安装程序不会强行关闭 Word。");
        }

        internal static bool Same(string a, string b)
        {
            return !string.IsNullOrWhiteSpace(a) && !string.IsNullOrWhiteSpace(b) &&
                String.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
        }

        // Handle both the plain VS Office Tools file URL and an escaped URI.
        internal static string ManifestFile(string value)
        {
            if (String.IsNullOrWhiteSpace(value)) return null;
            if (value.EndsWith(Local, StringComparison.OrdinalIgnoreCase))
                value = value.Substring(0, value.Length - Local.Length);
            Uri uri;
            if (!Uri.TryCreate(value, UriKind.Absolute, out uri) || !uri.IsFile || uri.IsUnc ||
                uri.Query.Length != 0 || uri.Fragment.Length != 0 || !String.IsNullOrEmpty(uri.Host)) return null;
            string file = Path.GetFullPath(uri.LocalPath);
            return String.Equals(Path.GetFileName(file), Manifest, StringComparison.OrdinalIgnoreCase) ? file : null;
        }

        private static XDocument Xml(string file)
        {
            using (var reader = XmlReader.Create(file, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 1024 * 1024 }))
                return XDocument.Load(reader);
        }

        private static bool IdentifiesProduct(string folder)
        {
            string path = Path.Combine(folder, Library + ".manifest");
            if (!File.Exists(path)) return false;
            bool app = false, entry = false;
            foreach (XElement node in Xml(path).Descendants())
            {
                if (node.Name.LocalName == "appAddIn" && (string)node.Attribute("application") == "Word" &&
                    (string)node.Attribute("keyName") == Product) app = true;
                if (node.Name.LocalName == "entryPoint" && (string)node.Attribute("class") == "Manuscript_guide.ThisAddIn") entry = true;
            }
            return app && entry;
        }

        private static void Validate(string folder)
        {
            if (!IdentifiesProduct(folder) || AssemblyName.GetAssemblyName(Path.Combine(folder, Library)).Version != Version)
                throw new InvalidDataException("加载项标识或 DLL 版本与安装器不一致。");
            foreach (string name in new[] { Manifest, Library + ".manifest" })
            {
                XElement root = Xml(Path.Combine(folder, name)).Root;
                var identity = root.Element(root.Name.Namespace + "assemblyIdentity");
                if (identity == null || (string)identity.Attribute("version") != Version.ToString())
                    throw new InvalidDataException("VSTO 清单版本不符。");
            }
        }

        internal sealed class SavedKey
        {
            private readonly RegistryKey hive;
            private readonly string name;
            private readonly string[] tracked;
            private readonly bool existed;
            private readonly Dictionary<string, object> values = new Dictionary<string, object>();
            private readonly Dictionary<string, RegistryValueKind> kinds = new Dictionary<string, RegistryValueKind>();
            internal SavedKey(RegistryKey root, string path, string[] names)
            {
                hive = root;
                name = path;
                tracked = names;
                using (var key = root.OpenSubKey(path))
                {
                    if (key == null) return;
                    existed = true;
                    foreach (string item in names)
                    {
                        object val = key.GetValue(item, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                        if (val == null) continue;
                        values.Add(item, val);
                        kinds.Add(item, key.GetValueKind(item));
                    }
                }
            }
            internal bool Present { get { return existed; } }
            internal string Value(string key) { return values.ContainsKey(key) ? values[key] as string : null; }
            internal void Restore()
            {
                if (!existed) { Clear(); return; }
                using (var key = hive.CreateSubKey(name))
                {
                    foreach (string item in tracked)
                        if (values.ContainsKey(item)) key.SetValue(item, values[item], kinds[item]);
                        else key.DeleteValue(item, false);
                }
            }
            internal void Clear()
            {
                using (var key = hive.OpenSubKey(name, true))
                {
                    if (key == null) return;
                    foreach (string item in tracked) key.DeleteValue(item, false);
                    if (key.ValueCount != 0 || key.SubKeyCount != 0) return;
                }
                hive.DeleteSubKey(name, false);
            }
            internal void CheckOwner(string folder)
            {
                if (!existed || values.Count == 0) return;
                string path = ManifestFile(Value("Manifest"));
                if (path != null && (Same(path, Path.Combine(folder, Manifest)) ||
                    IdentifiesProduct(Path.GetDirectoryName(path)))) return;
                throw new IOException("无法确认已有加载项的归属，未覆盖。请检查 Word 加载项路径。\n" + name);
            }
        }

        private static string Hash(string path)
        {
            using (var hash = SHA256.Create())
            using (var input = File.OpenRead(path))
                return Convert.ToBase64String(hash.ComputeHash(input));
        }

        internal static void Install(RegistryKey root, string folder, Action afterRegistration)
        {
            RequireClosed();
            var active = new SavedKey(root, Canonical, AddinValues);
            var legacy = new SavedKey(root, Legacy, AddinValues);
            var uninstall = new SavedKey(root, Uninstall, InstallValues);
            active.CheckOwner(folder);
            legacy.CheckOwner(folder);
            string setup = Path.Combine(folder, SetupName);
            if (uninstall.Present && !Same(uninstall.Value("InstallLocation"), folder))
                throw new IOException("现有程序的卸载目录与本次安装目录不一致。");
            if (File.Exists(setup) && FileVersionInfo.GetVersionInfo(setup).ProductName != "ManuGuide")
                throw new IOException("安装目录内有同名的其他程序。");
            Directory.CreateDirectory(folder);
            if ((File.GetAttributes(folder) & FileAttributes.ReparsePoint) != 0)
                throw new IOException("安装目录是重定向链接，请检查位置。");
            string staging = Path.Combine(folder, ".stage-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(staging);
            var changed = new Stack<string>();
            bool regTouched = false, keep = false;
            try
            {
                using (var stream = Self.GetManifestResourceStream("payload.zip"))
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    foreach (string file in Payload)
                    {
                        var item = zip.GetEntry(file);
                        if (item == null) throw new InvalidDataException("安装文件缺失：" + file);
                        item.ExtractToFile(Path.Combine(staging, file));
                    }
                }
                Validate(staging);
                var files = new List<string>(Payload);
                if (!Same(Self.Location, setup))
                {
                    File.Copy(Self.Location, Path.Combine(staging, SetupName));
                    files.Add(SetupName);
                }
                RequireClosed();
                foreach (string file in files)
                {
                    string src = Path.Combine(staging, file);
                    string dst = Path.Combine(folder, file);
                    string hash = Hash(src);
                    if (File.Exists(dst))
                    {
                        if ((File.GetAttributes(dst) & FileAttributes.ReparsePoint) != 0)
                            throw new IOException("安装文件指向其他位置。");
                        File.Replace(src, dst, src + ".previous");
                    }
                    else File.Move(src, dst);
                    changed.Push(file);
                    if (Hash(dst) != hash) throw new IOException("写入后校验失败：" + file);
                }
                Validate(folder);
                RequireClosed();
                string path = Path.Combine(folder, Manifest);
                string url = new Uri(path).AbsoluteUri + Local;
                regTouched = true;
                using (var key = root.CreateSubKey(Canonical))
                {
                    key.SetValue("FriendlyName", Title);
                    key.SetValue("Description", "ManuCheck 论文校对与科学排版");
                    key.SetValue("Manifest", url);
                    key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                }
                using (var key = root.CreateSubKey(Uninstall))
                {
                    key.SetValue("DisplayName", "ManuCheck (Manuscript guide for Word)");
                    key.SetValue("DisplayVersion", Version.ToString(3));
                    key.SetValue("Publisher", "ManuGuide");
                    key.SetValue("InstallLocation", folder);
                    key.SetValue("UninstallString", "\"" + setup + "\" /uninstall");
                }
                using (var key = root.OpenSubKey(Canonical))
                {
                    if (key == null || !Same(path, ManifestFile(key.GetValue("Manifest") as string)) ||
                        !Object.Equals(key.GetValue("LoadBehavior"), 3))
                        throw new IOException("Word 未指向新版加载项。");
                }
                if (legacy.Present) legacy.Clear();
                ClearWordDisabledItems(root);
                if (afterRegistration != null) afterRegistration();
                using (var key = root.OpenSubKey(Legacy))
                {
                    if (key != null && key.GetValue("Manifest") != null)
                        throw new IOException("Word 仍有重复加载入口。");
                }
                using (var key = root.OpenSubKey(Uninstall))
                {
                    if (key == null || !Same(key.GetValue("InstallLocation") as string, folder) ||
                        key.GetValue("DisplayVersion") as string != Version.ToString(3))
                        throw new IOException("安装记录版本不一致。");
                }
            }
            catch (Exception original)
            {
                var failures = new List<string>();
                Action<Action> restore = action => { try { action(); } catch (Exception ex) { failures.Add(ex.Message); } };
                while (changed.Count != 0)
                {
                    string file = changed.Pop();
                    string previous = Path.Combine(staging, file) + ".previous";
                    string current = Path.Combine(folder, file);
                    restore(() => {
                        if (File.Exists(previous))
                        {
                            if (File.Exists(current)) File.Replace(previous, current, null);
                            else File.Move(previous, current);
                        }
                        else if (File.Exists(current)) File.Delete(current);
                    });
                }
                if (regTouched)
                {
                    restore(active.Restore);
                    restore(legacy.Restore);
                    restore(uninstall.Restore);
                }
                if (failures.Count != 0)
                {
                    keep = true;
                    throw new IOException("回退未完成，已保留备份 " + staging + "\n" + original.Message + "\n" +
                        String.Join("\n", failures.ToArray()), original);
                }
                throw;
            }
            finally
            {
                if (!keep)
                {
                    try
                    {
                        var names = new List<string>(Payload) { SetupName };
                        foreach (string file in names)
                        {
                            File.Delete(Path.Combine(staging, file));
                            File.Delete(Path.Combine(staging, file + ".previous"));
                        }
                        Directory.Delete(staging, false);
                    }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
        }

        internal static void Remove(RegistryKey root, string folder)
        {
            RequireClosed();
            var active = new SavedKey(root, Canonical, AddinValues);
            var legacy = new SavedKey(root, Legacy, AddinValues);
            var uninstall = new SavedKey(root, Uninstall, InstallValues);
            if (!Same(uninstall.Value("InstallLocation"), folder) ||
                uninstall.Value("DisplayVersion") != Version.ToString(3))
                throw new IOException("当前安装记录不属于此版本，请使用 Windows 的已安装应用入口。");
            if ((File.GetAttributes(folder) & FileAttributes.ReparsePoint) != 0) throw new IOException("安装目录已重定向。");
            if (File.Exists(Path.Combine(folder, Library)) &&
                AssemblyName.GetAssemblyName(Path.Combine(folder, Library)).Version != Version)
                throw new IOException("已安装的 DLL 版本已更改，已停止卸载。");

            // Stage deleted files so any mid-uninstall failure can roll back cleanly.
            string rollbackDir = Path.Combine(folder, ".uninstall-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(rollbackDir);
            var moved = new Stack<string>();
            bool regTouched = false;
            try
            {
                foreach (string file in Payload)
                {
                    string target = Path.Combine(folder, file);
                    if (!File.Exists(target)) continue;
                    if ((File.GetAttributes(target) & FileAttributes.ReparsePoint) != 0)
                        throw new IOException("安装文件指向其他位置。");
                    File.Move(target, Path.Combine(rollbackDir, file));
                    moved.Push(file);
                }
                regTouched = true;
                if (Same(ManifestFile(active.Value("Manifest")), Path.Combine(folder, Manifest))) active.Clear();
                if (legacy.Present)
                {
                    string legacyManifest = ManifestFile(legacy.Value("Manifest"));
                    if (legacyManifest != null && Same(legacyManifest, Path.Combine(folder, Manifest))) legacy.Clear();
                }
                uninstall.Clear();
            }
            catch
            {
                while (moved.Count != 0)
                {
                    string file = moved.Pop();
                    try { File.Move(Path.Combine(rollbackDir, file), Path.Combine(folder, file)); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
                if (regTouched)
                {
                    try { active.Restore(); } catch { }
                    try { legacy.Restore(); } catch { }
                    try { uninstall.Restore(); } catch { }
                }
                throw;
            }
            finally
            {
                try
                {
                    if (Directory.Exists(rollbackDir)) Directory.Delete(rollbackDir, true);
                }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }

            // Schedule self-cleanup of ManuGuide.Setup.exe on reboot only for the real user install folder.
            string defaultFolder = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ManuscriptGuide");
            if (root == Registry.CurrentUser && Same(folder, defaultFolder))
            {
                string setupPath = Path.Combine(folder, SetupName);
                if (File.Exists(setupPath))
                {
                    MoveFileEx(setupPath, null, MoveFileDelayUntilReboot);
                    MoveFileEx(folder, null, MoveFileDelayUntilReboot);
                }
            }
        }
    }
}
