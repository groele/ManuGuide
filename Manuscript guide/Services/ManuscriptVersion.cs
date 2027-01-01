using System;
using System.Globalization;
using System.Text;

namespace Manuscript_guide.Services
{
    internal sealed class ManuscriptVersion
    {
        internal string Id { get; }
        internal string Message { get; }
        internal DateTimeOffset Created { get; }
        internal ManuscriptVersion(string id, string message, DateTimeOffset created)
        { Id = id; Message = message; Created = created; }
    }
}
