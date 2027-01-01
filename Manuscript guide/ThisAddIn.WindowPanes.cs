using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Threading;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Microsoft.Office.Tools;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide
{
    public partial class ThisAddIn
    {
        // The native frame, not the file path, distinguishes two views of the same document.
        private sealed class WindowPanes
        {
            private readonly ThisAddIn owner;
            private readonly Word.Window frame;
            internal readonly Word.Document Document;
            private readonly Dictionary<string, HostedPane> panes = new Dictionary<string, HostedPane>();
            private readonly WindowPaneSelection selection;
            private DispatcherTimer layoutTimer;
            private int constrainedClientWidth;
            internal readonly int Handle;
            internal TaskPaneWPFControl Controller { get; private set; }

            private sealed class HostedPane : IWindowPane
            {
                internal readonly CustomTaskPane Pane;
                internal readonly TaskPaneHost Host;
                internal readonly PaneWidthPreferences Width;
                internal EventHandler VisibilityChanged;
                public bool Visible { get => Pane.Visible; set => Pane.Visible = value; }
                internal bool Pending;

                internal HostedPane(CustomTaskPane pane, TaskPaneHost host, string module)
                {
                    Pane = pane;
                    Host = host;
                    Width = new PaneWidthPreferences(module);
                }

                internal bool SideDocked()
                {
                    var side = Pane.DockPosition;
                    return side == Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionLeft ||
                        side == Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight;
                }
            }

            internal WindowPanes(ThisAddIn addIn, Word.Window window, int handle, Word.Document document)
            {
                owner = addIn;
                frame = window;
                Handle = handle;
                Document = document;
                selection = new WindowPaneSelection(panes.Values);
            }

            internal bool IsCurrent() => !owner.stopped && owner.active == this &&
                TaskPaneWPFControl.IsActiveFrame(owner.Application, Handle, Document);

            internal TaskPaneWPFControl GetController()
            {
                if (Controller == null)
                    Controller = new TaskPaneWPFControl(owner.Application, null, Show, IsCurrent, owner.RestorePaneWidths);
                return Controller;
            }

            private void Show(string module, string title, System.Windows.FrameworkElement content)
            {
                if (!IsCurrent()) return;
                if (!panes.TryGetValue(module, out var view))
                {
                    var viewport = new PaneViewport(content);
                    TaskPaneHost host = null;
                    try
                    {
                        host = new TaskPaneHost(viewport);
                        var pane = owner.CustomTaskPanes.Add(host, "ManuCheck · " + title, frame);
                        panes.Add(module, view = new HostedPane(pane, host, module));
                    }
                    catch
                    {
                        viewport.Release();
                        host?.Dispose();
                        throw;
                    }
                    // Size the native pane before it appears, then verify the
                    // mounted WPF viewport once Word finishes docking it.
                    view.VisibilityChanged = (sender, args) => NativeVisibilityChanged(view);
                    try
                    {
                        view.Pane.VisibleChanged += view.VisibilityChanged;
                        TrackWidth(view);
                    }
                    catch (Exception ex) when (ex is COMException || ex is InvalidOperationException ||
                        ex is System.Security.SecurityException) { Debug.WriteLine(ex); }
                }
                if (IsCurrent()) selection.Show(view);
            }

            private void NativeVisibilityChanged(HostedPane view)
            {
                if (owner.stopped || view.Host.IsDisposed) return;
                try { selection.VisibilityChanged(view); }
                catch (Exception ex) when (ex is COMException || ex is InvalidOperationException)
                { Debug.WriteLine(ex); }
            }

            private void TrackWidth(HostedPane view)
            {
                if (layoutTimer == null)
                {
                    layoutTimer = new DispatcherTimer(DispatcherPriority.Background, owner.dispatcher)
                        { Interval = TimeSpan.FromMilliseconds(400) };
                    layoutTimer.Tick += SampleWidths;
                }
                view.Host.SizeChanged += HostResized;
                view.Host.VisibleChanged += LayoutChanged;
                view.Host.DpiChangedAfterParent += LayoutChanged;
                view.Pane.DockPositionChanged += LayoutChanged;
                int dpi = OfficeDisplay.Dpi(new IntPtr(Handle), view.Host.DeviceDpi);
                if (view.SideDocked() && view.Width.InitialWidth(PaneWidthPreferences.FrameDips(frame.Width), dpi) is int initial)
                    view.Pane.Width = initial;
                ResetWidths();
            }

            private void HostResized(object sender, EventArgs args) => QueueWidths(sender);
            private void LayoutChanged(object sender, EventArgs args) => ResetWidths();
            internal void ResetWidths() => QueueWidths(null);

            internal void RestoreWidths()
            {
                foreach (var view in panes.Values) view.Width.RestoreSessionDefault();
                ResetWidths();
            }

            // Debounce host events across all modules. Only sample Word after
            // the resize settles, and start a fresh baseline after docking.
            private void QueueWidths(object resizedHost)
            {
                if (layoutTimer == null) return;
                constrainedClientWidth = 0;
                bool activeFrame = !owner.stopped && owner.active == this;
                bool pending = false;
                foreach (var view in panes.Values)
                {
                    if (resizedHost == null) view.Width.Reset();
                    if (resizedHost == null || ReferenceEquals(resizedHost, view.Host))
                        view.Pending = activeFrame && !view.Host.IsDisposed && view.Host.Visible;
                    pending |= view.Pending;
                }
                layoutTimer.Stop();
                if (activeFrame && pending) layoutTimer.Start();
            }

            private void SampleWidths(object sender, EventArgs args)
            {
                var hwnd = new IntPtr(Handle);
                // Growing a narrow frame horizontally may leave the host size
                // unchanged. Watch only that case, without polling Word COM.
                if (constrainedClientWidth > 0)
                {
                    if (OfficeDisplay.ClientWidth(hwnd) != constrainedClientWidth) ResetWidths();
                    return;
                }
                layoutTimer.Stop();
                try
                {
                    if (!IsCurrent()) return;
                    int frameDips = PaneWidthPreferences.FrameDips(frame.Width);
                    string display = System.Windows.Forms.Screen.FromHandle(hwnd).DeviceName;
                    foreach (var view in panes.Values.ToArray())
                    {
                        if (!view.Pending) continue;
                        view.Pending = false;
                        var host = view.Host;
                        if (host.IsDisposed || !host.Visible || !view.Pane.Visible || !view.SideDocked())
                        {
                            view.Width.Reset();
                            continue;
                        }
                        int width = view.Pane.Width;
                        int units = PaneWidthPreferences.WidthUnits(
                            OfficeDisplay.Dpi(hwnd, host.DeviceDpi), width, host.ContentWidth);
                        // Do not fight a manual drag. Re-apply only on a new
                        // frame layout, never in response to the splitter alone.
                        if (view.Width.NeedsLayout(frameDips, units, display) &&
                            view.Width.InitialWidth(frameDips, units) is int target && Math.Abs(width - target) > 1)
                        {
                            view.Pane.Width = target;
                            width = view.Pane.Width;
                        }
                        view.Width.Observe(frameDips, width, units, display);
                        if (view.Width.Constrained(frameDips) && !view.Pending && owner.active == this)
                        {
                            constrainedClientWidth = OfficeDisplay.ClientWidth(hwnd);
                            if (constrainedClientWidth > 0) layoutTimer.Start();
                        }
                    }
                }
                catch (Exception ex) when (ex is COMException || ex is InvalidOperationException ||
                    ex is System.Security.SecurityException || ex is System.ComponentModel.Win32Exception)
                {
                    foreach (var view in panes.Values) view.Width.Reset();
                    Debug.WriteLine(ex);
                }
            }

            internal void Retire(bool shutdown)
            {
                if (layoutTimer != null)
                {
                    layoutTimer.Stop();
                    layoutTimer.Tick -= SampleWidths;
                    layoutTimer = null;
                }
                foreach (var view in panes.Values)
                    HostCleanup.Run(
                        () => view.Pane.VisibleChanged -= view.VisibilityChanged,
                        () => view.Host.SizeChanged -= HostResized,
                        () => view.Host.VisibleChanged -= LayoutChanged,
                        () => view.Host.DpiChangedAfterParent -= LayoutChanged,
                        () => view.Pane.DockPositionChanged -= LayoutChanged);
                Controller?.Shutdown();
                // VSTO disposes the collection itself during add-in shutdown.
                if (!shutdown)
                    foreach (var view in panes.Values)
                        HostCleanup.Run(() => owner.CustomTaskPanes.Remove(view.Pane));
                panes.Clear();
            }
        }
    }
}
