using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;
using Microsoft.Win32.SafeHandles;

namespace Manuscript_guide.Services
{
    // Only the store constructs commands. Arbitrary bytes and commit messages travel over stdin.
    internal sealed class ManuscriptGitProcess
    {
        private const int LocalTimeoutMs = 30000, RemoteTimeoutMs = 90000;
        private const string Failure = "本机 Git 操作失败。请检查版本库、文件权限和磁盘空间，再刷新历史。";
        private readonly string repository;
        private readonly string executable;

        internal ManuscriptGitProcess(string repository)
        {
            this.repository = Path.GetFullPath(repository).TrimEnd('\\', '/');
            executable = FindGit();
        }

        private static string NativeGit()
        {
            // 32-bit Office sees Program Files (x86). Read the machine's 64-bit install path, never a PATH override.
            if (!Environment.Is64BitOperatingSystem) return "";
            try
            {
                using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (var git = machine.OpenSubKey(@"SOFTWARE\GitForWindows"))
                using (var os = machine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion"))
                    return git?.GetValue("InstallPath") as string ?? Path.Combine(os?.GetValue("ProgramFilesDir") as string ?? "", "Git");
            }
            catch (Exception ex) when (ex is SecurityException || ex is UnauthorizedAccessException || ex is IOException)
            { return ""; }
        }

        private static string FindGit()
        {
            // Use the native program, not cmd/git.exe (a launcher which can outlive cancellation).
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string user = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            string[] roots = {
                NativeGit(),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Git"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Git"),
                Path.Combine(local, "Programs", "Git"),
                Path.Combine(local, "Microsoft", "WinGet", "Packages", "Git.MinGit_Microsoft.Winget.Source_8wekyb3d8bbwe"),
                Path.Combine(user, "AppData", "Local", "Microsoft", "WinGet", "Packages", "Git.MinGit_Microsoft.Winget.Source_8wekyb3d8bbwe")
            };
            foreach (string root in roots)
            {
                if (root.Length < 3 || root[1] != ':' || root[2] != '\\') continue;
                foreach (var platform in new[] { "ucrt64", "mingw64", "mingw32", "clangarm64" })
                {
                    string path = Path.Combine(root, platform, "bin", "git.exe");
                    if (File.Exists(path)) return path;
                }
            }
            throw new InvalidOperationException("未找到本机 Git。请在默认位置安装 Git for Windows 或 WinGet MinGit，再打开稿件版本。");
        }

        private ProcessStartInfo StartInfo(string arguments, string remoteUrl)
        {
            var options = "--no-pager --no-replace-objects --git-dir=\"" + repository + "\" " +
                "-c init.templateDir= -c core.hooksPath=NUL -c core.fsmonitor=false -c core.longpaths=true " +
                "-c gc.auto=0 -c maintenance.auto=false -c protocol.allow=never " +
                "-c commit.gpgSign=false -c log.showSignature=false -c i18n.commitEncoding=UTF-8 -c i18n.logOutputEncoding=UTF-8 ";
            if (remoteUrl != null)
            {
                // The named remote exists for this invocation only. No remote or credential is saved in the bare repository.
                options += "-c remote.manuguide.url=\"" + remoteUrl + "\" -c protocol.https.allow=always " +
                    "-c http.sslBackend=schannel -c http.sslVerify=true -c http.followRedirects=false " +
                    "-c credential.helper= -c credential.helper=manager -c credential.interactive=false " +
                    "-c fetch.recurseSubmodules=false -c push.recurseSubmodules=no -c push.followTags=false ";
            }
            var info = new ProcessStartInfo(executable, options + arguments)
            {
                UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = repository,
                RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true
            };
            // Inherited GIT_* overrides can redirect writes, launch helpers or expose the user's identity.
            var env = info.EnvironmentVariables;
            env.Clear();
            env["SystemRoot"] = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            env["PATH"] = Path.GetDirectoryName(executable) + ";" + Environment.SystemDirectory;
            env["TMP"] = env["TEMP"] = env["HOME"] = repository;
            env["GIT_CONFIG_GLOBAL"] = "NUL";
            env["GIT_ALLOW_PROTOCOL"] = remoteUrl == null ? "" : "https";
            if (remoteUrl != null)
            {
                env["GCM_INTERACTIVE"] = env["GCM_GUI_PROMPT"] = "0";
                env["GCM_CREDENTIAL_STORE"] = "wincred";
                env["USERPROFILE"] = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                env["LOCALAPPDATA"] = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                env["APPDATA"] = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            }
            env["GIT_TERMINAL_PROMPT"] = env["GIT_PROTOCOL_FROM_USER"] = "0";
            env["GIT_CONFIG_NOSYSTEM"] = env["GIT_ATTR_NOSYSTEM"] = env["GIT_NO_LAZY_FETCH"] = "1";
            env["GIT_AUTHOR_NAME"] = env["GIT_COMMITTER_NAME"] = "ManuGuide";
            env["GIT_AUTHOR_EMAIL"] = env["GIT_COMMITTER_EMAIL"] = "manuguide@localhost";
            return info;
        }

        internal byte[] Run(string arguments, byte[] input, int maxOutput, CancellationToken token)
        {
            string configPath = Path.Combine(repository, "config");
            if (File.Exists(configPath))
            {
                try
                {
                    PackageReader.ValidateLocal(configPath);
                    using (var config = new FileStream(configPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                    {
                        ValidateConfig(config);
                        return Execute(arguments, input, maxOutput, token, null);
                    }
                }
                catch (Exception e) when (e is IOException || e is UnauthorizedAccessException || e is SecurityException || e is InvalidDataException)
                { throw new InvalidOperationException("无法核对本机 Git 配置，请检查版本库访问权限。"); }
            }
            return Execute(arguments, input, maxOutput, token, null);
        }

        // A batch reader consumes framed blobs directly from stdout. Never buffer the whole history.
        internal byte[] ReadBatch(byte[] input, Func<Stream, CancellationToken, byte[]> read, CancellationToken token) =>
            Execute("cat-file --batch", input, 0, token, null, read ?? throw new ArgumentNullException(nameof(read)));

        internal bool HasCredentialManager =>
            File.Exists(Path.Combine(Path.GetDirectoryName(executable), "git-credential-manager.exe"));

        internal byte[] RunRemote(string arguments, string remoteUrl, int maxOutput, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!Uri.TryCreate(remoteUrl, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps ||
                uri.UserInfo.Length != 0 || uri.Query.Length != 0 || uri.Fragment.Length != 0 || uri.IsLoopback ||
                remoteUrl.IndexOfAny(new[] { '"', '\\', '\t', '\r', '\n', ' ' }) >= 0 ||
                !(arguments.StartsWith("ls-remote ", StringComparison.Ordinal) || arguments.StartsWith("fetch ", StringComparison.Ordinal) ||
                arguments.StartsWith("push ", StringComparison.Ordinal)) || !arguments.Contains(" manuguide "))
                throw new InvalidOperationException("仅支持指定的 HTTPS 版本库。");
            if (!HasCredentialManager)
                throw new InvalidOperationException("未找到 Git Credential Manager。请安装含凭据管理器的 Git for Windows 并先完成登录。");
            try
            {
                // Reject pushurl, insteadOf, includes and local helper overrides. Deny replacement until the operation ends.
                string configPath = Path.Combine(repository, "config");
                PackageReader.ValidateLocal(configPath);
                using (var config = new FileStream(configPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    ValidateConfig(config);
                    return Execute(arguments, null, maxOutput, token, uri.AbsoluteUri);
                }
            }
            catch (Exception e) when (e is IOException || e is UnauthorizedAccessException || e is SecurityException || e is InvalidDataException)
            { throw new InvalidOperationException("无法核对本机 Git 配置，请检查版本库访问权限。"); }
        }

        private static void ValidateConfig(FileStream config)
        {
            if (config.Length <= 8192)
            {
                using (var reader = new StreamReader(config, Encoding.ASCII, false, 1024, true))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        line = line.Trim().ToLowerInvariant();
                        if (line.Length == 0 || line == "[core]") continue;
                        string[] option = line.Split('=');
                        if (option.Length != 2) break;
                        string key = option[0].Trim(), value = option[1].Trim();
                        if (key == "repositoryformatversion" && value == "0") continue;
                        if ((key == "filemode" || key == "bare" || key == "symlinks" || key == "ignorecase" ||
                            key == "logallrefupdates") && (value == "true" || value == "false")) continue;
                        break;
                    }
                    if (line == null) return;
                }
            }
            throw new InvalidOperationException("本机版本库包含非默认配置，已停止同步。请核对 Git 配置。");
        }

        // Git uses child processes for pack files, HTTPS and Git Credential Manager.
        // Windows jobs let cancellation stop the whole operation on .NET Framework,
        // and KILL_ON_JOB_CLOSE ensures no orphaned git processes survive a host crash.
        [StructLayout(LayoutKind.Sequential)]
        private struct JobObjectBasicLimitInformation
        {
            public long PerProcessUserTimeLimit;
            public long PerJobUserTimeLimit;
            public uint LimitFlags;
            public UIntPtr MinimumWorkingSetSize;
            public UIntPtr MaximumWorkingSetSize;
            public uint ActiveProcessLimit;
            public UIntPtr Affinity;
            public uint PriorityClass;
            public uint SchedulingClass;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct IoCounters
        {
            public ulong ReadOperationCount;
            public ulong WriteOperationCount;
            public ulong OtherOperationCount;
            public ulong ReadTransferCount;
            public ulong WriteTransferCount;
            public ulong OtherTransferCount;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct JobObjectExtendedLimitInformation
        {
            public JobObjectBasicLimitInformation BasicLimitInformation;
            public IoCounters IoInfo;
            public UIntPtr ProcessMemoryLimit;
            public UIntPtr JobMemoryLimit;
            public UIntPtr PeakProcessMemoryUsed;
            public UIntPtr PeakJobMemoryUsed;
        }

        private const int JobObjectExtendedLimitInfoClass = 9;
        private const uint JobObjectLimitKillOnJobClose = 0x2000;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateJobObject(IntPtr attributes, string name);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetInformationJobObject(SafeFileHandle job, int infoClass,
            ref JobObjectExtendedLimitInformation info, uint length);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool AssignProcessToJobObject(SafeFileHandle job, IntPtr process);
        [DllImport("kernel32.dll")]
        private static extern bool TerminateJobObject(SafeFileHandle job, uint code);

        private byte[] Execute(string arguments, byte[] input, int maxOutput, CancellationToken token, string remoteUrl,
            Func<Stream, CancellationToken, byte[]> batch = null)
        {
            int timeout = remoteUrl != null || batch != null ? RemoteTimeoutMs : LocalTimeoutMs;
            token.ThrowIfCancellationRequested();
            if (maxOutput < 0) throw new ArgumentOutOfRangeException(nameof(maxOutput));
            try
            {
                using (var job = CreateJobObject(IntPtr.Zero, null))
                using (var lifetime = CancellationTokenSource.CreateLinkedTokenSource(token))
                using (var process = new Process { StartInfo = StartInfo(arguments, remoteUrl) })
                {
                    if (job.IsInvalid) throw new InvalidOperationException(Failure);
                    var limits = new JobObjectExtendedLimitInformation
                    {
                        BasicLimitInformation = new JobObjectBasicLimitInformation { LimitFlags = JobObjectLimitKillOnJobClose }
                    };
                    SetInformationJobObject(job, JobObjectExtendedLimitInfoClass, ref limits,
                        (uint)Marshal.SizeOf(typeof(JobObjectExtendedLimitInformation)));
                    if (!process.Start()) throw new InvalidOperationException(Failure);
                    Task[] pipes = null;
                    try
                    {
                        if (!AssignProcessToJobObject(job, process.Handle) && !process.HasExited)
                            throw new InvalidOperationException(Failure);
                        var clock = Stopwatch.StartNew();
                        var source = process.StandardOutput.BaseStream;
                        var errors = process.StandardError.BaseStream;
                        var sink = process.StandardInput.BaseStream;
                        // Never let a blocked writer prevent the two readers from draining their pipes.
                        var output = Task.Run(() =>
                        {
                            if (batch == null) return Read(source, maxOutput);
                            using (source) return batch(source, lifetime.Token);
                        });
                        var error = Task.Run(() => Read(errors, 65536));
                        if (input == null) sink.Close();
                        var writer = input == null ? Task.CompletedTask : Task.Run(() =>
                        { using (sink) sink.Write(input, 0, input.Length); });
                        pipes = new Task[] { output, error, writer };
                        while (!process.WaitForExit(40))
                        {
                            token.ThrowIfCancellationRequested();
                            if (output.IsFaulted || error.IsFaulted || writer.IsFaulted)
                                throw new InvalidOperationException(Failure);
                            if (clock.ElapsedMilliseconds >= timeout) throw new TimeoutException();
                        }
                        int remaining = Math.Max(0, timeout - (int)clock.ElapsedMilliseconds);
                        if (!Task.WaitAll(pipes, remaining, token)) throw new TimeoutException();
                        if (process.ExitCode != 0) throw new InvalidOperationException(Failure);
                        return output.Result;
                    }
                    finally
                    {
                        lifetime.Cancel();
                        TerminateJobObject(job, 1);
                        if (!process.HasExited)
                        {
                            try { process.Kill(); }
                            catch (InvalidOperationException) { /* just exited */ }
                            process.WaitForExit(2000);
                        }
                        // A cancelled write can fault when the child closes the pipe. Observe it here too.
                        if (pipes != null)
                        {
                            try { Task.WaitAll(pipes, 2000); }
                            catch (AggregateException) { /* original failure or cancellation already propagates */ }
                        }
                    }
                }
            }
            catch (TimeoutException)
            {
                throw new InvalidOperationException(remoteUrl == null ? "本机 Git 操作超时。请检查磁盘状态并刷新历史。" :
                    "Git 同步超时。请检查网络并刷新远端状态。");
            }
            catch (Exception e) when (e is Win32Exception || e is IOException || e is UnauthorizedAccessException ||
                e is SecurityException || e is InvalidOperationException || e is AggregateException)
            {
                token.ThrowIfCancellationRequested();
                if (batch != null)
                    throw new InvalidOperationException("版本文件不完整、超出大小限制或不是有效的 DOCX。请检查版本库。");
                throw new InvalidOperationException(remoteUrl == null ? Failure :
                    "无法完成 Git 同步。请检查远端地址、网络、访问权限和 Git Credential Manager 的登录状态。");
            }
        }

        private static byte[] Read(Stream stream, int maxBytes)
        {
            using (stream)
            using (var output = new MemoryStream())
            {
                var block = new byte[32768];
                int count;
                while ((count = stream.Read(block, 0, block.Length)) > 0)
                {
                    if (count > maxBytes - output.Length) throw new InvalidDataException();
                    output.Write(block, 0, count);
                }
                return output.Length == output.Capacity ? output.GetBuffer() : output.ToArray();
            }
        }
    }
}
