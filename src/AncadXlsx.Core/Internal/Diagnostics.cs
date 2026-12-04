using System.Collections.Generic;
using System.Diagnostics;

namespace AncadXlsx.Core.Internal;

/// <summary>
/// Optional tracing of the engine. Disabled by default; enable it with a <c>&lt;system.diagnostics&gt;</c>
/// configuration section (source <c>AncadXlsx</c>) or programmatically:
/// <c>AncadXlsxTrace.Source.Switch.Level = SourceLevels.Verbose</c>.
/// </summary>
internal static class Trace
{
    public static readonly TraceSource Source = new("AncadXlsx", SourceLevels.Off);

    public static void Verbose(string message)
    {
        if (Source.Switch.ShouldTrace(TraceEventType.Verbose))
        {
            Source.TraceEvent(TraceEventType.Verbose, 0, message);
        }
    }
}

/// <summary>Collects unique warnings in the order they were reported.</summary>
internal sealed class WarningCollector
{
    private readonly List<string> _items = new();
    private readonly HashSet<string> _seen = new();

    public IReadOnlyList<string> Items => _items;

    public void Add(string message)
    {
        if (_seen.Add(message))
        {
            _items.Add(message);
            Trace.Verbose("warning: " + message);
        }
    }
}
