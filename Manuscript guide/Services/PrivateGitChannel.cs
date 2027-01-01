using System;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal sealed class PrivateGitChannel : IVersionChannel
    {
        private readonly ManuscriptVersionStore store;
        private readonly VersionProfile profile;
        private readonly Func<string, CancellationToken, string> transport;

        internal PrivateGitChannel(ManuscriptVersionStore store, VersionProfile profile,
            Func<string, CancellationToken, string> transport)
        { this.store = store; this.profile = profile; this.transport = transport; }

        private string RemoteHead(CancellationToken token)
        {
            string row = transport("ls-remote --refs manuguide " + profile.Branch, token);
            if (row.Length == 0) return null;
            string[] fields = row.Split('\t');
            if (fields.Length != 2 || fields[1] != profile.Branch)
                throw new InvalidOperationException("无法确认远端稿件分支，请检查稿件标识。");
            return ManuscriptVersionStore.Id(fields[0]);
        }

        public string Inspect(CancellationToken token)
        {
            string tip = RemoteHead(token);
            // Re-inspection and a local lead commonly reference a commit we already have.
            // The store still validates the incoming range and checks the plan before publishing.
            if (tip == null || store.HasCommit(tip, token)) return tip;
            // Import objects without a checkout, configured remote or change to main.
            transport("fetch --quiet --no-tags --no-write-fetch-head --no-recurse-submodules manuguide " +
                profile.Branch, token);
            Verify(tip, token);
            return tip;
        }

        public void Verify(string expected, CancellationToken token)
        {
            if (expected != RemoteHead(token))
                throw new InvalidOperationException("远端稿件已更新，请重新检查。");
        }

        public bool AllowsPublish => true;
        public void Publish(string commit, string expected, CancellationToken token)
        {
            ManuscriptVersionStore.Id(commit);
            // Enforce both ancestry and the exact remote ID observed during review.
            // The lease alone could permit a divergent update, so never omit this graph check.
            if (expected != null)
                store.Run("merge-base --is-ancestor " + ManuscriptVersionStore.Id(expected) + " " + commit, token);
            transport("push --porcelain --force-with-lease=" + profile.Branch + ":" + (expected ?? "") +
                " manuguide " + commit + ":" + profile.Branch, token);
            Verify(commit, token);
        }
    }
}
