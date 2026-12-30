using System;
using System.Collections.Generic;
using System.Linq;

namespace Manuscript_guide.UI
{
    internal interface IWindowPane
    {
        bool Visible { get; set; }
    }

    // Each Word frame owns its own set of native panes. Keep their controls
    // mounted so switching modules preserves input, width and docking.
    internal sealed class WindowPaneSelection
    {
        private readonly IEnumerable<IWindowPane> panes;
        private IWindowPane pending;
        private bool switching;

        internal WindowPaneSelection(IEnumerable<IWindowPane> panes)
        {
            this.panes = panes;
        }

        internal void VisibilityChanged(IWindowPane pane)
        {
            // Word raises this for our own writes and for the native close button.
            if (!switching && pane.Visible) Show(pane);
        }

        internal void Show(IWindowPane pane)
        {
            pending = pane;
            if (switching) return;
            switching = true;
            try
            {
                // COM calls may dispatch another ribbon command. Honour the newest
                // request and finish hiding siblings before revealing its target.
                while (pending != null)
                {
                    var target = pending;
                    pending = null;
                    foreach (var other in panes.ToArray())
                        if (!ReferenceEquals(other, target) && other.Visible) other.Visible = false;
                    if (pending == null && !target.Visible) target.Visible = true;
                }
            }
            finally
            {
                pending = null;
                switching = false;
            }
        }
    }
}
