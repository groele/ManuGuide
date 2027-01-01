using System;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    public sealed class DiagnosticModule
    {
        public DiagnosticModule(string moduleType, string displayName, string icon, Func<ISpecializedScanner> scannerFactory, bool includeInFullScan = true)
        {
            ModuleType = moduleType;
            DisplayName = displayName;
            Icon = icon;
            ScannerFactory = scannerFactory;
            IncludeInFullScan = includeInFullScan;
        }

        public string ModuleType { get; private set; }
        public string DisplayName { get; private set; }
        public string Icon { get; private set; }
        public bool IncludeInFullScan { get; private set; }

        private Func<ISpecializedScanner> ScannerFactory { get; set; }

        public ISpecializedScanner CreateScanner()
        {
            return ScannerFactory == null ? null : ScannerFactory();
        }
    }
}
