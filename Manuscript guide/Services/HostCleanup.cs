using System;
using System.Diagnostics;

namespace Manuscript_guide.Services
{
    // COM event unsubscription can fail when Word is already disconnecting.
    internal static class HostCleanup
    {
        internal static void Run(params Action[] steps)
        {
            foreach (var step in steps)
            {
                try { step(); }
                catch (Exception error) { Debug.WriteLine("ManuGuide cleanup: " + error.GetType().Name); }
            }
        }
    }
}
