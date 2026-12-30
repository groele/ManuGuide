using System;
using System.Threading;
using System.Threading.Tasks;

namespace Manuscript_guide.Services
{
    internal enum OperationKind { Scan, FormatPreview, FormatApply, Backup, Repair, Keywords, Cleanup, Submission, CompareFiles, TermStats, Insights }

    // All state transitions run on the pane's owning STA. Worker threads receive
    // only a CancellationToken. No queued operation retains a Word COM object.
    internal sealed class OperationCoordinator
    {
        internal sealed class Lease : IDisposable
        {
            private readonly OperationCoordinator owner;
            private readonly CancellationTokenSource cancellation = new CancellationTokenSource();
            internal string DocumentId { get; }
            internal OperationKind Kind { get; }
            internal CancellationToken Token { get; }
            internal bool IsCancellationRequested => Token.IsCancellationRequested;
            internal bool CanReport { get; private set; } = true;
            internal bool Interruptible => Kind == OperationKind.Scan || Kind == OperationKind.FormatPreview || Kind == OperationKind.TermStats;

            internal Lease(OperationCoordinator owner, string id, OperationKind kind)
            {
                this.owner = owner;
                DocumentId = id;
                Kind = kind;
                Token = cancellation.Token;
            }

            internal void Cancel() => Stop(false);

            internal void Stop(bool invalidate)
            {
                if (invalidate) CanReport = false;
                if (IsCancellationRequested || owner.Active != this) return;
                try { cancellation.Cancel(); }
                catch (AggregateException error) { System.Diagnostics.Debug.WriteLine(error); }
            }

            public void Dispose()
            {
                if (owner.Active != this) return;
                CanReport = false;
                owner.Release(this);
                cancellation.Dispose();
            }
        }

        private sealed class Pending
        {
            internal readonly TaskCompletionSource<Lease> Completion =
                new TaskCompletionSource<Lease>(TaskCreationOptions.RunContinuationsAsynchronously);
            internal string Id;
            internal OperationKind Kind;
        }

        private Pending next;
        internal Lease Active { get; private set; }
        internal bool IsClosed { get; private set; }
        internal bool Busy => Active != null;
        internal bool CanStartScan => !IsClosed && (Active == null || Active.Interruptible);

        internal Task<Lease> StartAsync(string id, OperationKind kind)
        {
            if (IsClosed || string.IsNullOrEmpty(id) ||
                (Active != null && (!Active.Interruptible || kind != OperationKind.Scan)))
                return Task.FromCanceled<Lease>(new CancellationToken(true));
            if (Active == null)
                return Task.FromResult(Active = new Lease(this, id, kind));

            // Only the newest scan can wait. Never interrupt a writing batch to
            // service a ribbon click. Publish the waiter before cancelling since
            // cancellation handlers may synchronously unwind a previous request.
            var pending = new Pending { Id = id, Kind = kind };
            DropPending();
            next = pending;
            Active.Stop(true);
            return pending.Completion.Task;
        }

        private void Release(Lease lease)
        {
            if (Active != lease) return;
            Active = null;
            var pending = next;
            next = null;
            if (pending == null) return;
            Active = new Lease(this, pending.Id, pending.Kind);
            pending.Completion.SetResult(Active);
        }

        private void DropPending()
        {
            var pending = next;
            next = null;
            pending?.Completion.TrySetCanceled();
        }

        // An explicit user cancellation can report progress already completed.
        // A superseded document or pane must not receive the old completion.
        internal void Cancel(bool invalidate)
        {
            DropPending();
            Active?.Stop(invalidate);
        }

        internal void DocumentChanged(string id, bool closing)
        {
            bool Affected(string target) => string.IsNullOrEmpty(id) ||
                (string.Equals(target, id, StringComparison.OrdinalIgnoreCase) == closing);
            if (next != null && Affected(next.Id)) DropPending();
            if (Active != null && Affected(Active.DocumentId)) Active.Stop(true);
        }

        internal void Shutdown()
        {
            if (IsClosed) return;
            IsClosed = true;
            Cancel(true);
        }
    }
}
