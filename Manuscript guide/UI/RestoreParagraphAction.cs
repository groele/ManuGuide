using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace Manuscript_guide.UI
{
    internal delegate Task<bool> RestoreParagraphAction(Window owner, string source, string candidate, CancellationToken token);
}
