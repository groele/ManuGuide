using System;
using System.Windows;

namespace Manuscript_guide.UI
{
    // Resource lookup stays inside the add-in assembly and the current visual tree.
    // Office hosts several add-ins in one process, so never change Application.Resources.
    internal static class FluentFields
    {
        internal static void Attach(FrameworkElement host)
        {
            var source = new Uri("/Manuscript guide;component/UI/FluentFields.xaml", UriKind.Relative);
            foreach (var dictionary in host.Resources.MergedDictionaries)
                if (dictionary.Source == source) return;
            host.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = source });
        }
    }
}
