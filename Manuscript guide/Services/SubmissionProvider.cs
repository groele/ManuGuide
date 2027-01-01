using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace Manuscript_guide.Services
{
    // These descriptors are immutable and built into the add-in. Never accept
    // executable delegates, type names or registration order from a journal.
    internal sealed class SubmissionProvider
    {
        internal string Id { get; }
        internal int Revision { get; }
        internal string Name { get; }
        internal SubmissionSource Source { get; }
        internal SubmissionDisclosure Disclosure { get; }
        internal string InactiveReason { get; }
        internal Func<SubmissionPolicy, bool, bool> Enabled { get; }
        internal Func<string, SubmissionPolicy, CancellationToken, List<SubmissionCheck>> Inspect { get; }
        internal Func<SubmissionPolicy, string> PolicyInputs { get; }

        internal SubmissionProvider(string id, int revision, string name, SubmissionSource source,
            SubmissionDisclosure disclosure, string inactiveReason, Func<SubmissionPolicy, bool, bool> enabled,
            Func<string, SubmissionPolicy, CancellationToken, List<SubmissionCheck>> inspect,
            Func<SubmissionPolicy, string> policyInputs = null)
        {
            if (string.IsNullOrWhiteSpace(id) || id.Length > 64 || id[0] < 'a' || id[0] > 'z' ||
                id.Any(c => !(c >= 'a' && c <= 'z' || c >= '0' && c <= '9' || c == '.' || c == '-')) ||
                revision < 1 || string.IsNullOrWhiteSpace(name) || enabled == null ||
                !Enum.IsDefined(typeof(SubmissionSource), source) ||
                !Enum.IsDefined(typeof(SubmissionDisclosure), disclosure) ||
                (source == SubmissionSource.Word) != (inspect == null))
                throw new ArgumentException("无效的投稿核验模块。");
            Id = id;
            Revision = revision;
            Name = name;
            Source = source;
            Disclosure = disclosure;
            InactiveReason = inactiveReason;
            Enabled = enabled;
            Inspect = inspect;
            // Extensions without an explicit dependency list must invalidate on any policy change.
            PolicyInputs = policyInputs ?? (p => p.Signature);
        }

        internal bool Matches(SubmissionProvider other) =>
            other != null && Id == other.Id && Revision == other.Revision && Source == other.Source &&
            Disclosure == other.Disclosure;
    }
}
