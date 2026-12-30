// Called by Tests/Test-SetupUpgrade.ps1 after verifying the release files.
// Never call the launcher's Main or register the VSTO payload with Word.
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Xml;
using System.Xml.Linq;

class SetupTests
{
    const string active = @"Software\Microsoft\Office\Word\Addins\Manuscript guide";
    const string legacy = @"Software\Microsoft\Office\Word\Addins\Manuscript_guide";
    const string uninstall = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ManuscriptGuide";
    const string manifest = "Manuscript guide.vsto", dll = "Manuscript guide.dll";
    const string utility = "Microsoft.Office.Tools.Common.v4.0.Utilities.dll", setup = "ManuGuide.Setup.exe";
    const string baselineHash = "909FAC8EB71BA9C6667A98B18BB41824C4C7C45835B596FB6BF6858DDE5064A6";
    const string releaseSigner = "8010A97506A6992D01525878C4FDC77BBA755FA8";
    static readonly string[] files = { dll, dll + ".manifest", manifest, utility };

    static void Require(bool ok, string message)
    {
        if (!ok) throw new InvalidOperationException(message);
        Console.WriteLine("PASS  " + message);
    }

    // Do not rely on a localized PowerShell status message, or equate
    // NotTrusted/UnknownError with an intact signature. WinVerifyTrust checks
    // the Authenticode file digest and signature as well as publisher trust.
    [StructLayout(LayoutKind.Sequential)]
    struct TrustFile
    {
        public uint Size;
        public IntPtr Path, Handle, KnownSubject;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct TrustData
    {
        public uint Size;
        public IntPtr Policy, Client;
        public uint UI, Revocation, Choice;
        public IntPtr File;
        public uint Action;
        public IntPtr State, URL;
        public uint Flags, Context;
        public IntPtr Settings;
    }
    [DllImport("wintrust.dll", ExactSpelling = true)]
    static extern int WinVerifyTrust(IntPtr window, ref Guid action, ref TrustData data);

    static string VerifyRelease(string file, string expected, bool baseline)
    {
        using (var hash = SHA256.Create())
        using (var stream = File.OpenRead(file))
            Require(String.Equals(BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", ""),
                expected, StringComparison.OrdinalIgnoreCase), "independent SHA256 matches " + Path.GetFileName(file));
        const int untrustedRoot = unchecked((int)0x800B0109);
        Guid policy = new Guid("00AAC56B-CD44-11D0-8CC2-00C04FC295EE"); // WINTRUST_ACTION_GENERIC_VERIFY_V2
        var info = new TrustFile { Size = (uint)Marshal.SizeOf(typeof(TrustFile)) };
        var data = new TrustData { Size = (uint)Marshal.SizeOf(typeof(TrustData)),
            UI = 2, Choice = 1, Flags = 0x1000 }; // no UI, WTD_CHOICE_FILE, cache-only retrieval
        int status;
        try
        {
            info.Path = Marshal.StringToCoTaskMemUni(file);
            data.File = Marshal.AllocCoTaskMem((int)info.Size);
            Marshal.StructureToPtr(info, data.File, false);
            status = WinVerifyTrust(new IntPtr(-1), ref policy, ref data);
        }
        finally
        {
            Marshal.FreeCoTaskMem(info.Path);
            Marshal.FreeCoTaskMem(data.File);
        }
        using (var signed = X509Certificate.CreateFromSignedFile(file))
        using (var signer = new X509Certificate2(signed))
        {
            bool selfIssued = signer.IssuerName.RawData.SequenceEqual(signer.SubjectName.RawData);
            bool pinned = signer.Thumbprint == releaseSigner && selfIssued;
            if ((baseline || selfIssued) && !pinned) throw new InvalidDataException("Unexpected self-signed release identity");
            if (status != 0 && !(status == untrustedRoot && pinned &&
                signer.NotBefore <= DateTime.Now && signer.NotAfter >= DateTime.Now))
                throw new InvalidDataException("Windows signature verification failed (0x" + status.ToString("X8") + ")");
            Console.WriteLine(status == 0 ? "PASS  Windows verified the embedded Authenticode signature and trust" :
                "PASS  Pinned Authenticode signature with CERT_E_UNTRUSTEDROOT (0x800B0109). Windows trust was not granted.");
            return signer.Thumbprint;
        }
    }

    // Always compare with the exact resources of the input installer, including both manifests.
    sealed class Release
    {
        public readonly Version Version;
        public readonly Dictionary<string, byte[]> Payload = new Dictionary<string, byte[]>();
        const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Static;
        readonly Type type;
        readonly MethodInfo install, remove;
        public Release(string file, string hash, bool baseline)
        {
            file = Path.GetFullPath(file);
            string signer = VerifyRelease(file, hash, baseline);
            var assembly = Assembly.LoadFile(file);
            Version = assembly.GetName().Version;
            if (baseline && Version != new Version(3, 10, 0, 0)) throw new InvalidDataException("Unexpected baseline version");
            type = assembly.GetType("ManuscriptGuideInstaller.Program", true);
            install = type.GetMethod("Install", flags);
            remove = type.GetMethod("Remove", flags);
            using (var stream = assembly.GetManifestResourceStream("payload.zip"))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
            {
                if (zip.Entries.Count != files.Length) throw new InvalidDataException("Unexpected setup payload");
                foreach (string name in files)
                using (var input = zip.GetEntry(name).Open())
                using (var copy = new MemoryStream())
                {
                    input.CopyTo(copy);
                    Payload.Add(name, copy.ToArray());
                }
            }
            Payload.Add(setup, File.ReadAllBytes(file));
            CheckManifest(manifest, signer, dll + ".manifest");
            CheckManifest(dll + ".manifest", signer, dll, utility);
            Console.WriteLine("PASS  " + Version + " VSTO signer identity, manifest versions and all payload digests");
        }
        // The verified outer PE covers the complete embedded ZIP. Independently
        // check the manifest-to-manifest and manifest-to-DLL references inside it.
        void CheckManifest(string name, string signer, params string[] dependencies)
        {
            XElement root;
            using (var source = new MemoryStream(Payload[name], false))
            using (var xml = XmlReader.Create(source, new XmlReaderSettings
                { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 1024 * 1024 }))
                root = XElement.Load(xml);
            XNamespace ds = "http://www.w3.org/2000/09/xmldsig#";
            var identity = root.Element(root.Name.Namespace + "assemblyIdentity");
            if (identity == null || (string)identity.Attribute("version") != Version.ToString() ||
                !root.Elements(ds + "Signature").Any(s => (string)s.Attribute("Id") == "StrongNameSignature"))
                throw new InvalidDataException("Missing manifest identity or signature: " + name);
            var certificates = root.Descendants(ds + "Signature").Where(s => (string)s.Attribute("Id") == "AuthenticodeSignature")
                .SelectMany(s => s.Descendants(ds + "X509Certificate"));
            if (!certificates.Any(c => {
                using (var leaf = new X509Certificate2(Convert.FromBase64String(c.Value)))
                    return leaf.Thumbprint == signer;
            })) throw new InvalidDataException("Manifest signed by another publisher: " + name);
            foreach (string dependency in dependencies)
            {
                var item = root.Descendants().Single(x =>
                    (string)x.Attribute("codebase") == dependency || (x.Name.LocalName == "file" && (string)x.Attribute("name") == dependency));
                byte[] digest = Convert.FromBase64String(item.Descendants(ds + "DigestValue").Single().Value);
                using (var sha = SHA256.Create())
                    if (!sha.ComputeHash(Payload[dependency]).SequenceEqual(digest))
                        throw new InvalidDataException("Manifest digest mismatch: " + dependency);
            }
        }
        public void Install(RegistryKey root, string dir, Action fail = null)
        {
            install.Invoke(null, new object[] { root, dir, fail });
        }
        public void Remove(RegistryKey root, string dir)
        {
            remove.Invoke(null, new object[] { root, dir });
        }
        public bool Matches(string dir)
        {
            return Payload.All(p => File.ReadAllBytes(Path.Combine(dir, p.Key)).SequenceEqual(p.Value)) &&
                AssemblyName.GetAssemblyName(Path.Combine(dir, dll)).Version == Version;
        }
        public bool WordBlocksSetup()
        {
            try { type.GetMethod("RequireClosed", flags).Invoke(null, null); }
            catch (TargetInvocationException error)
            {
                if (error.InnerException is IOException && error.InnerException.Message.Contains("Word")) return true;
                throw;
            }
            return false;
        }
        public void Validate(string dir)
        {
            type.GetMethod("Validate", flags).Invoke(null, new object[] { dir });
        }
        public object Save(RegistryKey root, string name)
        {
            string fields = name == uninstall ? "InstallValues" : "AddinValues";
            return Activator.CreateInstance(type.GetNestedType("SavedKey", BindingFlags.NonPublic),
                BindingFlags.Instance | BindingFlags.NonPublic, null,
                new object[] { root, name, type.GetField(fields, flags).GetValue(null) }, null);
        }
    }

    static string[] RegistrySnapshot(RegistryKey root)
    {
        var state = new List<string>();
        foreach (string name in new[] { active, legacy, uninstall })
        using (var key = root.OpenSubKey(name))
        {
            if (key == null) continue;
            state.Add(name);
            foreach (string field in key.GetValueNames().OrderBy(s => s, StringComparer.Ordinal))
                state.Add(field + ":" + key.GetValueKind(field) + ":" + key.GetValue(field));
        }
        return state.ToArray();
    }

    static void SavedKey(object snapshot, string method, params object[] arguments)
    {
        snapshot.GetType().GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic).Invoke(snapshot, arguments);
    }

    // Component checks only. A running Word instance precludes both Install and
    // Remove. Never turn off RequireClosed or execute a modified installer.
    static void CheckComponents(RegistryKey root, string work, Release release)
    {
        string fixture = Directory.CreateDirectory(Path.Combine(work, "fixture files " + release.Version)).FullName;
        foreach (string name in files.Where(f => f != manifest))
            File.WriteAllBytes(Path.Combine(fixture, name), release.Payload[name]);
        bool rejected = false;
        try { release.Validate(fixture); }
        catch (TargetInvocationException ex) { rejected = ex.InnerException is IOException; }
        Require(rejected, "original validator rejects incomplete payload");
        File.WriteAllBytes(Path.Combine(fixture, manifest), release.Payload[manifest]);
        release.Validate(fixture);
        Require(files.All(name => release.Payload[name].SequenceEqual(File.ReadAllBytes(Path.Combine(fixture, name)))) &&
            AssemblyName.GetAssemblyName(Path.Combine(fixture, dll)).Version == release.Version,
            "original validator accepts the four exact payload files, DLL version and VSTO identity");
        string url = new Uri(Path.Combine(fixture, manifest)).AbsoluteUri + "|vstolocal";
        foreach (string name in new[] { active, legacy })
        using (var key = root.CreateSubKey(name))
        {
            key.SetValue("Manifest", url);
            key.SetValue("FriendlyName", "test fixture");
            key.SetValue("LoadBehavior", 2, RegistryValueKind.DWord);
            key.SetValue("KeepMe", 47, RegistryValueKind.DWord);
        }
        using (var key = root.CreateSubKey(uninstall)) key.SetValue("DisplayVersion", release.Version.ToString(3));
        var backup = RegistrySnapshot(root);
        object a = release.Save(root, active), l = release.Save(root, legacy), u = release.Save(root, uninstall);
        string alternate = Path.Combine(work, "unoccupied");
        SavedKey(a, "CheckOwner", alternate);
        SavedKey(l, "CheckOwner", alternate);
        Require(url.Contains("%20"), "original ownership check recognises escaped local developer and legacy paths");
        using (var key = root.OpenSubKey(active, true))
        {
            key.SetValue("Manifest", "file:///D:/Unrelated/other.vsto|vstolocal");
            key.SetValue("LoadBehavior", "changed", RegistryValueKind.String);
            key.SetValue("Description", "temporary test value");
        }
        SavedKey(l, "Clear");
        SavedKey(u, "Clear");
        rejected = false;
        try { SavedKey(release.Save(root, active), "CheckOwner", alternate); }
        catch (TargetInvocationException ex) { rejected = ex.InnerException is IOException; }
        Require(rejected, "original ownership check refuses foreign registration");
        SavedKey(a, "Restore");
        SavedKey(l, "Restore");
        SavedKey(u, "Restore");
        Require(backup.SequenceEqual(RegistrySnapshot(root)), "original rollback helper restores all test values and registry types");
        SavedKey(a, "Clear");
        SavedKey(l, "Clear");
        SavedKey(u, "Clear");
        using (var first = root.OpenSubKey(active))
        using (var second = root.OpenSubKey(legacy))
        using (var removed = root.OpenSubKey(uninstall))
            Require(first.ValueCount == 1 && second.ValueCount == 1 && Object.Equals(first.GetValue("KeepMe"), 47) &&
                Object.Equals(second.GetValue("KeepMe"), 47) && removed == null,
                "original cleanup helper removes only owned registration values");
    }

    static void Exercise(RegistryKey root, string work, Release previous, Release target)
    {
        string dir = Path.Combine(work, "Local", "ManuscriptGuide");
        string dev = Path.Combine(work, "development copy");
        string local = new Uri(Path.Combine(dir, manifest)).AbsoluteUri + "|vstolocal";
        string oldUrl = "file:///" + Path.Combine(dev, manifest).Replace('\\', '/') + "|vstolocal";
        Func<string, string, object> get = (name, field) => {
            using (var key = root.OpenSubKey(name)) return key == null ? null : key.GetValue(field);
        };
        Action<string, string> point = (name, url) => {
            using (var key = root.CreateSubKey(name))
            {
                key.SetValue("Manifest", url);
                key.SetValue("LoadBehavior", 2, RegistryValueKind.DWord);
                key.SetValue("KeepMe", 47, RegistryValueKind.DWord);
            }
        };
        Func<Release, bool> installed = release => release.Matches(dir) &&
            (string)get(active, "Manifest") == local && Object.Equals(get(active, "LoadBehavior"), 3) &&
            (string)get(uninstall, "InstallLocation") == dir &&
            (string)get(uninstall, "DisplayVersion") == release.Version.ToString(3) &&
            (string)get(uninstall, "UninstallString") == "\"" + Path.Combine(dir, setup) + "\" /uninstall";

        // Synthetic sentinels only. They cover the current local and roaming layouts,
        // plus an unrelated file and local version history inside the install directory.
        var sentinels = new Dictionary<string, string> {
            { Path.Combine(work, "Roaming", "ManuscriptGuide", "settings.json"), "{\"AutoBackup\":true}" },
            { Path.Combine(work, "Local", "ManuGuide", "Backups", "sample", "before.docx"), "backup sentinel" },
            { Path.Combine(dir, "Versions", "sample", "HEAD"), "ref: refs/heads/main" },
            { Path.Combine(dir, "user.txt"), "retained file" }
        };
        foreach (var item in sentinels)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(item.Key));
            File.WriteAllText(item.Key, item.Value);
        }
        Func<bool> preserved = () => sentinels.All(item => File.ReadAllText(item.Key) == item.Value) &&
            !Directory.EnumerateDirectories(dir, ".stage-*").Any();
        previous.Install(root, dir);
        Require(installed(previous) && preserved(), "baseline payload, manifests, uninstall copy and escaped URI");
        Directory.CreateDirectory(dev);
        foreach (string name in files) File.Copy(Path.Combine(dir, name), Path.Combine(dev, name));
        point(active, oldUrl);
        point(legacy, local);
        using (var key = root.OpenSubKey(uninstall, true)) key.SetValue("Publisher", "Previous publisher");

        // Both registrations and all tracked values must revert even after publication.
        var registry = RegistrySnapshot(root);
        bool injected = false;
        try
        {
            target.Install(root, dir, () => {
                Require(installed(target) && get(legacy, "Manifest") == null, "fault injected after files and registry switched");
                throw new ApplicationException("injected");
            });
        }
        catch (TargetInvocationException ex) { injected = ex.InnerException is ApplicationException && ex.InnerException.Message == "injected"; }
        Require(injected && previous.Matches(dir) && registry.SequenceEqual(RegistrySnapshot(root)) && preserved(),
            "rollback restores actual baseline bytes, both add-in registrations and uninstall metadata");

        // With one release the bytes above are identical. Make absence and actual
        // replacement observable as well, without manufacturing a deployment package.
        File.Delete(Path.Combine(dir, utility));
        injected = false;
        try
        {
            target.Install(root, dir, () => {
                if (installed(target)) throw new ApplicationException("missing file");
            });
        }
        catch (TargetInvocationException ex) { injected = ex.InnerException is ApplicationException && ex.InnerException.Message == "missing file"; }
        Require(injected && !File.Exists(Path.Combine(dir, utility)) && registry.SequenceEqual(RegistrySnapshot(root)) && preserved(),
            "rollback removes a newly created dependency that did not previously exist");
        File.Copy(Path.Combine(dev, utility), Path.Combine(dir, utility));
        target.Install(root, dir);
        Require(installed(target) && get(legacy, "Manifest") == null && Object.Equals(get(legacy, "KeepMe"), 47) &&
            Object.Equals(get(active, "KeepMe"), 47) && preserved(), previous == target ?
            "same-release migration from duplicate legacy and developer registrations" :
            "upgrade from " + previous.Version + " to " + target.Version + " and concurrent legacy registration cleanup");
        if (previous != target)
        {
            bool refused = false;
            registry = RegistrySnapshot(root);
            try { previous.Remove(root, dir); }
            catch (TargetInvocationException ex) { refused = ex.InnerException is IOException; }
            Require(refused && installed(target) && registry.SequenceEqual(RegistrySnapshot(root)) && preserved(),
                "the old uninstaller cannot remove the newer deployment");
        }

        File.Delete(Path.Combine(dir, manifest));
        File.WriteAllText(Path.Combine(dir, utility), "fixture damaged dependency");
        using (var key = root.OpenSubKey(active, true)) key.SetValue("LoadBehavior", 2);
        target.Install(root, dir);
        Require(installed(target) && preserved(), "repair missing manifest, damaged dependency and disabled loading");
        point(legacy, "file:///D:/Unrelated/other.vsto|vstolocal");
        registry = RegistrySnapshot(root);
        bool blocked = false;
        try { target.Install(root, dir); }
        catch (TargetInvocationException ex) { blocked = ex.InnerException is IOException; }
        Require(blocked && registry.SequenceEqual(RegistrySnapshot(root)) && installed(target) && preserved(),
            "foreign add-in blocked without changing files or registration");
        point(legacy, local);
        target.Install(root, dir);
        target.Remove(root, dir);
        Require(get(active, "Manifest") == null && Object.Equals(get(active, "KeepMe"), 47) &&
            get(uninstall, "DisplayVersion") == null && files.All(f => !File.Exists(Path.Combine(dir, f))) && preserved(),
            "uninstall clears owned registration and payload but preserves settings, backups, versions and custom values");
        target.Install(root, dir);
        point(active, oldUrl);
        target.Remove(root, dir);
        Require((string)get(active, "Manifest") == oldUrl && get(uninstall, "InstallLocation") == null &&
            files.All(f => !File.Exists(Path.Combine(dir, f))) && preserved(), "uninstall preserves a later developer registration");
        Console.WriteLine("INFO  Setup copy remains after Remove: " + File.Exists(Path.Combine(dir, setup)));
    }

    static int Main(string[] args)
    {
        try
        {
            if ((args.Length != 3 && args.Length != 5) || (args[2] != "verify" && args[2] != "exercise"))
                throw new ArgumentException("Use Tests/Test-SetupUpgrade.ps1");
            var parent = new DirectoryInfo(Path.GetFullPath(args[1]));
            if (!parent.Exists || parent.Parent.Name != "Setup4pre" || parent.Parent.Parent.Name != "obj" ||
                (parent.Attributes & FileAttributes.ReparsePoint) != 0)
                throw new IOException("Invalid test folder");
            var previous = new Release(args[0], baselineHash, true);
            var target = args.Length == 3 ? previous : new Release(args[3], args[4], false);
            if (target != previous && target.Version <= previous.Version) throw new InvalidDataException("Target must be newer");
            if (args[2] == "verify")
            {
                Console.WriteLine("INFO  Artifact verification only. No setup methods invoked or registry keys created.");
                return 0;
            }
            bool blocked = previous.WordBlocksSetup();
            if (target != previous) blocked |= target.WordBlocksSetup();
            string id = Guid.NewGuid().ToString("N");
            string path = @"Software\ManuGuide.SetupTests." + id;
            string work = Path.Combine(parent.FullName, "check " + id);
            if (Directory.Exists(work) || File.Exists(work)) throw new IOException("Existing test folder");
            using (var found = Registry.CurrentUser.OpenSubKey(path))
                if (found != null) throw new IOException("Existing test registration");
            Console.WriteLine("INFO  Isolated root: HKCU\\" + path);
            Directory.CreateDirectory(work);
            bool created = false;
            try
            {
                using (var root = Registry.CurrentUser.CreateSubKey(path))
                {
                    created = true;
                    if (blocked)
                    {
                        Console.WriteLine("PASS  Original RequireClosed guard blocked setup because Word is running.");
                        Console.WriteLine("SKIP  Install/Remove, integrated rollback, settings and backup preservation require Word to exit.");
                        CheckComponents(root, work, previous);
                        if (target != previous) CheckComponents(root, work, target);
                    }
                    else Exercise(root, work, previous, target);
                }
            }
            finally
            {
                if (created) Registry.CurrentUser.DeleteSubKeyTree(path, false);
                var folder = new DirectoryInfo(work);
                if (folder.Parent.FullName == parent.FullName && folder.Name == "check " + id &&
                    (folder.Attributes & FileAttributes.ReparsePoint) == 0) folder.Delete(true);
            }
            using (var found = Registry.CurrentUser.OpenSubKey(path))
                Require(found == null && !Directory.Exists(work), "isolated registry and temporary installation removed");
            return 0;
        }
        catch (Exception ex) { Console.WriteLine("FAIL  " + ex); return 1; }
    }
}
