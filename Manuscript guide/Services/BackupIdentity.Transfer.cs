using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml.Linq;

namespace Manuscript_guide.Services
{
    internal sealed partial class BackupIdentity
    {
        // Relinking is deliberately separate from Resolve. Even a byte-for-byte
        // match can be an independent copy. Only the confirmation command calls Commit.
        internal sealed class Transfer
        {
            private readonly BackupIdentity previous, current;
            private readonly BackupEntry example;
            private readonly string fingerprint, previousId;
            private readonly string pendingGeneration;
            internal bool Resuming => pendingGeneration != null;
            internal string OldPath => previous.path;
            internal string NewPath => current.path;
            internal string Policy { get; }
            internal bool ExactMatch { get; }
            internal string ComparedWith => example.DisplayName;

            private Transfer(BackupIdentity previous, BackupIdentity current, string previousId, string policy,
                BackupEntry example, string fingerprint, bool identical, string pendingGeneration)
            {
                this.previous = previous;
                this.current = current;
                this.previousId = previousId;
                this.example = example;
                this.fingerprint = fingerprint;
                Policy = policy;
                ExactMatch = identical;
                this.pendingGeneration = pendingGeneration;
            }

            private static string Digest(byte[] bytes)
            {
                using (var stream = new MemoryStream(bytes, false)) return TimedBackupPlan.Digest(stream);
            }

            internal static void CheckOriginalDisk(string path)
            {
                if (!LocalName(path)) throw new IOException("请核对原稿的本地路径。");
                var volume = new DriveInfo(Path.GetPathRoot(path));
                if (!volume.IsReady || (volume.DriveType != DriveType.Fixed && volume.DriveType != DriveType.Removable))
                    throw new IOException("请连接原磁盘并确认盘符，再重新检查。磁盘离线时不会接续备份。");
            }

            private static string CheckPrevious(BackupIdentity old)
            {
                CheckOriginalDisk(old.path);
                if (!Missing(old.path))
                    throw new IOException("原稿仍在原路径。请保留两份稿件各自的历史。");
                old.Folders.RequireOwner();
                var location = Read(Path.Combine(old.root, "p-" + TimedBackupPlan.SourceKey(old.path) + ".xml"));
                var id = (string)location?.Attribute("id");
                if (id == null || (string)location.Attribute("key") != old.Key ||
                    (string)location.Attribute("generation") != old.Folders.Generation ||
                    !Same((string)location.Element("path"), old.path) ||
                    !XNode.DeepEquals(location, Read(Path.Combine(old.root, "f-" + id + ".xml"))))
                    throw new IOException("这不是最近登记的原路径，请核对移动前的稿件位置。");
                if (location.Attribute("volume") == null)
                    throw new IOException("旧登记缺少原磁盘标识。可在原时间线选中副本，恢复到新文件。");
                if ((string)location.Attribute("volume") != VolumeKey(old.path))
                    throw new IOException("当前盘符对应的磁盘与原磁盘不同。请连接原磁盘后重试。");
                return id;
            }

            private static BackupIdentity Next(BackupIdentity old, BackupIdentity target, string generation)
            {
                var aliases = new[] { target.path, old.path }.Concat(old.paths)
                    .Distinct(StringComparer.OrdinalIgnoreCase).Take(16).ToArray();
                return new BackupIdentity(target.path, target.root, target.fileId, old.Key, aliases,
                    old.Folders.Label, generation);
            }

            private static XElement StagedRecord(BackupIdentity next, BackupIdentity old, string fromId)
            {
                var record = next.Registration(next.paths);
                record.SetAttributeValue("fromId", fromId);
                record.SetAttributeValue("fromGeneration", old.Folders.Generation ?? "initial");
                return record;
            }

            // Only offer a hint when the current file still has the exact staged
            // identity and the old generation still owns the directory. Do not
            // open the previous history or mutate either registration here.
            internal static string InterruptedSource(BackupIdentity target)
            {
                if (!target.Registered || target.Folders.Generation == null || target.paths.Length < 2 ||
                    !Same(target.paths[0], target.path)) return null;
                var record = Read(Path.Combine(target.root, "f-" + target.fileId + ".xml"));
                string prior = (string)record?.Attribute("fromGeneration");
                if (prior == null || (string)record.Attribute("generation") != target.Folders.Generation ||
                    (string)record.Attribute("key") != target.Key) return null;
                if (target.Folders.MatchesOwner()) return null;
                var old = new BackupFolders(target.Folders.Root, target.paths[1], target.Key, target.Folders.Label,
                    prior == "initial" ? null : prior);
                return old.MatchesOwner() ? target.paths[1] : null;
            }

            private static BackupIdentity CheckDestination(BackupIdentity old, string fromId, string path,
                CancellationToken token, out string resume)
            {
                string recovery = old.Folders.Root;
                if (!LocalName(path) || !Same(path, Path.GetFullPath(path)) ||
                    path.StartsWith(Path.GetFullPath(recovery).TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase))
                    throw new IOException("请先打开移至新位置的本地 DOCX 原稿。");
                var target = Resolve(path, recovery);
                target.CheckCurrent();
                resume = null;
                if (target.Registered && Same(InterruptedSource(target), old.path))
                {
                    resume = target.Folders.Generation;
                    var expected = StagedRecord(Next(old, target, resume), old, fromId);
                    var physical = Read(Path.Combine(target.root, "f-" + target.fileId + ".xml"));
                    var location = Read(Path.Combine(target.root, "p-" + TimedBackupPlan.SourceKey(path) + ".xml"));
                    if (!XNode.DeepEquals(physical, expected) || (location != null && !XNode.DeepEquals(location, expected)))
                        throw new IOException("上次接续的登记与当前稿件不一致。请从原时间线恢复到新文件。");
                    target = new BackupIdentity(path, target.root, target.fileId, TimedBackupPlan.SourceKey(path),
                        Array.Empty<string>(), null);
                }
                RequireIndependentDestination(target, token);
                return target;
            }

            private static void RequireIndependentDestination(BackupIdentity target, CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                // Do not claim a destination with unowned files. A matching name blocks
                // a transfer, but never authorizes importing or changing those files.
                string directory = Path.GetDirectoryName(target.path);
                string prefix = Path.GetFileNameWithoutExtension(target.path) + "_backup_";
                if (target.Registered || !target.OriginalAddress || target.Folders.IsAvailable() ||
                    Directory.Exists(Path.Combine(target.Folders.Root, "Timed", target.Key)) ||
                    Directory.Exists(Path.Combine(target.Folders.Root, "Points", target.Key)) ||
                    Directory.EnumerateFiles(directory, prefix + "*.docx").Any())
                    throw new IOException("当前稿件已有独立历史或计划。为避免混合，请单独查看或恢复旧副本。");
            }

            internal static Transfer Preview(BackupIdentity old, string targetPath, BackupEntry example, CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                string previousId = CheckPrevious(old);
                if (example == null || !example.BelongsTo(old.Folders))
                    throw new IOException("未找到归属明确且校验通过的副本，无法接续。");
                var target = CheckDestination(old, previousId, targetPath, token, out string resume);
                var bytes = new ManuscriptVersionStore(targetPath).ReadSource(token);
                PackageReader.VersionText(bytes, token, true);
                var digest = Digest(bytes);
                target.CheckCurrent();
                return new Transfer(old, target, previousId, TimedBackupPlan.DescribePolicy(old.Folders),
                    example, digest, example.MatchesDigest(digest), resume);
            }

            // Publish only complete XML. A process exit leaves either no record
            // or one that the next read-only inspection can validate in full.
            private static bool Publish(string file, XElement record, bool resuming)
            {
                if (resuming && XNode.DeepEquals(Read(file), record)) return false;
                string temp = Path.Combine(Path.GetDirectoryName(file), Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        record.Save(output);
                        output.Flush(true);
                    }
                    File.Move(temp, file);
                    return true;
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }

            private FileStream HoldDestination()
            {
                try { return new FileStream(NewPath, FileMode.Open, FileAccess.Read, FileShare.Read); }
                catch (IOException busy) when (busy.HResult == unchecked((int)0x80070020))
                {
                    // Word may hold write access for the entire edit session.
                    // Deny replacement and check the in-place bytes just before activation.
                    return new FileStream(NewPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                }
            }

            internal void Commit(CancellationToken token, Action validateActiveDocument = null)
            {
                token.ThrowIfCancellationRequested();
                if (Digest(new ManuscriptVersionStore(NewPath).ReadSource(token)) != fingerprint)
                    throw new IOException("检查后稿件内容已变化，请重新检查。");
                using (BackupDetails.Lock(current.root))
                {
                    var target = CheckDestination(previous, previousId, NewPath, token, out string resume);
                    if (resume != pendingGeneration || target.fileId != current.fileId || CheckPrevious(previous) != previousId ||
                        Policy != TimedBackupPlan.DescribePolicy(previous.Folders))
                        throw new IOException("稿件身份或定时计划已变化，请重新检查。");
                    var next = Next(previous, current, resume ?? Guid.NewGuid().ToString("N"));
                    // Both new records are inert until the final atomic marker swap.
                    // Never replace a destination registration, move or remove a DOCX.
                    string physical = Path.Combine(current.root, "f-" + current.fileId + ".xml");
                    string location = Path.Combine(current.root, "p-" + TimedBackupPlan.SourceKey(NewPath) + ".xml");
                    var record = StagedRecord(next, previous, previousId);
                    bool addedPhysical = false, addedLocation = false;
                    try
                    {
                        token.ThrowIfCancellationRequested();
                        addedPhysical = Publish(physical, record, Resuming);
                        addedLocation = Publish(location, record, Resuming);
                        // Re-check bytes as well as file identity. The same file can
                        // be saved in place while the registration is being staged.
                        using (var guard = HoldDestination())
                        {
                            current.CheckCurrent();
                            example.CheckUnchanged();
                            token.ThrowIfCancellationRequested();
                            validateActiveDocument?.Invoke();
                            token.ThrowIfCancellationRequested();
                            if (TimedBackupPlan.Digest(guard) != fingerprint)
                                throw new IOException("确认期间稿件内容已变化，请重新检查。");
                            using (var proof = File.OpenRead(example.FileName))
                            {
                                example.CheckUnchanged();
                                if (!example.MatchesDigest(TimedBackupPlan.Digest(proof)))
                                    throw new IOException("校验副本已变化，请重新检查。");
                                RequireIndependentDestination(target, token);
                                if (CheckPrevious(previous) != previousId ||
                                    !XNode.DeepEquals(record, Read(physical)) || !XNode.DeepEquals(record, Read(location)) ||
                                    Policy != TimedBackupPlan.DescribePolicy(previous.Folders))
                                    throw new IOException("确认期间接续记录或计划已变化，请重新检查。");
                                token.ThrowIfCancellationRequested();
                                previous.Folders.TransferTo(next.Folders);
                            }
                        }
                    }
                    catch
                    {
                        try { if (addedLocation && XNode.DeepEquals(record, Read(location))) File.Delete(location); }
                        catch { }
                        try { if (addedPhysical && XNode.DeepEquals(record, Read(physical))) File.Delete(physical); }
                        catch { }
                        throw;
                    }
                }
            }
        }
    }
}
