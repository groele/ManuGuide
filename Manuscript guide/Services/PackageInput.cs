using System.Text;

namespace Manuscript_guide.Services
{
    public sealed class PackageInput
    {
        public PackageInput(PackageRole role, string path) { Role = role; Path = path; }
        public PackageRole Role { get; }
        public string Path { get; }
    }
}
