using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;


namespace Manuscript_guide.Services
{
    internal sealed partial class ManuscriptVersionStore
    {
        internal string SourcePath => source;

        // Create an independent history ending exactly at the selected checkpoint.
        // No alternate object store, linked directory, other refs or cloud profile follows the copy.
        internal void ContinueAt(string id, string destination, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var target = new ManuscriptVersionStore(destination, root);
            void CheckDestination()
            {
                if (source.Equals(target.source, IgnoreCase) || File.Exists(target.source) ||
                    Directory.Exists(target.source) || target.source.StartsWith(root + "\\", IgnoreCase) ||
                    Directory.Exists(target.Repository) || File.Exists(target.Repository) || File.Exists(target.ProfileFile))
                    throw new InvalidOperationException("请使用尚无文件、历史和同步设置的新稿件路径。");
                Local(Path.GetDirectoryName(target.source));
            }
            CheckDestination();
            var bytes = ReadCommit(id, token);
            string stage = Path.Combine(root, "copy-" + Guid.NewGuid().ToString("N").Substring(0, 12));
            var draft = new ManuscriptVersionStore(target.source, stage);
            try
            {
                draft.EnsureRepository(token);
                // The path is exclusively composed of generated local directory names.
                string output = "../" + Path.GetFileName(stage) + "/" + Path.GetFileName(draft.Repository) + "/objects/pack/pack";
                Id(Run("pack-objects --revs --delta-base-offset " + output, token, Utf8.GetBytes(Id(id) + "\n")));
                draft.ValidateHistory(id, token);
                draft.Advance(null, id, token);
                CheckDestination();
                token.ThrowIfCancellationRequested();
                // Publish the document first, with a no-overwrite rename. If another instance
                // took the history path, retain the independent copy and never touch its repo.
                WriteCopy(bytes, target.source, token);
                try
                {
                    if (File.Exists(target.ProfileFile)) throw new IOException();
                    Directory.Move(draft.Repository, target.Repository);
                }
                catch (Exception error) when (error is IOException || error is UnauthorizedAccessException)
                {
                    throw new InvalidOperationException("已另存稿件副本，但新路径无法接续历史。原版本库未改动，请换一个新路径重试。");
                }
            }
            finally
            {
                if (Directory.Exists(stage))
                {
                    foreach (string file in Directory.EnumerateFiles(stage, "*", SearchOption.AllDirectories))
                        File.SetAttributes(file, FileAttributes.Normal);
                    Directory.Delete(stage, true);
                }
            }
        }
    }
}
