// Run this harness against the compiled EXE without modifying Word's registration.
// Input: signed setup EXE, scratch directory, an older deployment directory.
using Microsoft.Win32;
using System;
using System.IO;
using System.Linq;
using System.Reflection;

class SetupTests
{
    const string active = @"Software\Microsoft\Office\Word\Addins\Manuscript guide";
    const string legacy = @"Software\Microsoft\Office\Word\Addins\Manuscript_guide";
    const string uninstall = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ManuscriptGuide";
    const string file = "Manuscript guide.vsto";
    static void Require(bool ok, string msg)
    {
        if (!ok) throw new Exception(msg);
        Console.WriteLine("PASS  " + msg);
    }

    static int Main(string[] args)
    {
        string installer = Path.GetFullPath(args[0]);
        var assembly = Assembly.LoadFile(installer);
        var type = assembly.GetType("ManuscriptGuideInstaller.Program", true);
        const BindingFlags flags = BindingFlags.Static | BindingFlags.NonPublic;
        var install = type.GetMethod("Install",flags);
        var remove = type.GetMethod("Remove",flags);
        string id = Guid.NewGuid().ToString("N");
        string dir = Path.Combine(Path.GetFullPath(args[1]), "check " + id);
        string dev = "file:///" + Path.Combine(Path.GetFullPath(args[2]),file).Replace('\\','/') + "|vstolocal";
        string path = @"Software\ManuGuide.SetupTests." + id;
        try
        {
            using (var root = Registry.CurrentUser.CreateSubKey(path))
            {
                Func<string, string, object> get = (k,n) => {
                    using(var key=root.OpenSubKey(k)) return key == null ? null : key.GetValue(n);
                };
                Action<string, string> point = (k,url) => {
                    using(var key=root.CreateSubKey(k)) {
                        key.SetValue("Manifest",url);
                        key.SetValue("LoadBehavior",3);
                    }
                };
                Action<Action> run = failure => install.Invoke(null,new object[]{root,dir,failure});
                string local = new Uri(Path.Combine(dir,file)).AbsoluteUri + "|vstolocal";
                run(null);
                Require((string)get(active,"Manifest")==local && (int)get(active,"LoadBehavior")==3 &&
                    (string)get(uninstall,"DisplayVersion")==assembly.GetName().Version.ToString(3) &&
                    File.ReadAllBytes(installer).SequenceEqual(File.ReadAllBytes(Path.Combine(dir,"ManuGuide.Setup.exe"))),
                    "clean install, escaped path and signed uninstall copy");
                point(active,dev);
                point(legacy,local);
                using(var key=root.OpenSubKey(legacy,true)) key.SetValue("KeepMe",47);
                File.WriteAllText(Path.Combine(dir,"user.txt"),"keep");
                string dll=Path.Combine(dir,"Manuscript guide.dll");
                File.Copy(Path.Combine(Path.GetFullPath(args[2]),"Manuscript guide.dll"),dll,true);
                var before=File.ReadAllBytes(dll);
                bool failed=false;
                try {run(() => {throw new ApplicationException("Injected failure");});}
                catch(TargetInvocationException e) { failed=e.InnerException.Message=="Injected failure"; }
                Require(failed && (string)get(active,"Manifest")==dev && (string)get(legacy,"Manifest")==local &&
                    File.ReadAllBytes(dll).SequenceEqual(before),"failure restores prior DLL and both registrations");
                run(null);
                Require((string)get(active,"Manifest")==local && get(legacy,"Manifest")==null &&
                    (int)get(legacy,"KeepMe")==47 && AssemblyName.GetAssemblyName(dll).Version==assembly.GetName().Version,
                    "upgrade with two registrations, keep unrelated value");
                run(null);
                Require((string)get(active,"Manifest")==local,"same version repair");
                point(legacy,"file:///D:/Unrelated/other.vsto|vstolocal");
                failed=false;
                try {run(null);} catch(TargetInvocationException e) {failed=e.InnerException is IOException;}
                Require(failed && ((string)get(legacy,"Manifest")).Contains("other.vsto") &&
                    (string)get(active,"Manifest")==local,"unrelated manifest blocked before write");
                point(active,dev);
                remove.Invoke(null,new object[]{root,dir});
                Require((string)get(active,"Manifest")==dev && File.Exists(Path.Combine(dir,"user.txt")) &&
                    !File.Exists(dll) && get(uninstall,"DisplayVersion")==null,"uninstall preserves later development registration and user file");
            }
            return 0;
        }
        finally { Registry.CurrentUser.DeleteSubKeyTree(path, false); }
    }
}
