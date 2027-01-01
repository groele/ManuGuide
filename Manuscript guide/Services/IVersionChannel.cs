using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal interface IVersionChannel
    {
        string Inspect(CancellationToken token);
        void Verify(string expected, CancellationToken token);
        bool AllowsPublish { get; }
        void Publish(string commit, string expected, CancellationToken token);
    }
}
