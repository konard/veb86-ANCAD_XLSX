using System.Diagnostics;

namespace AncadXlsx.Core;

/// <summary>Access to the diagnostic trace source of the library (switched off by default).</summary>
/// <example>
/// <code>
/// AncadXlsxTrace.Source.Switch.Level = SourceLevels.Verbose;
/// AncadXlsxTrace.Source.Listeners.Add(new ConsoleTraceListener());
/// </code>
/// </example>
public static class AncadXlsxTrace
{
    /// <summary>The <c>AncadXlsx</c> trace source used by the engine and the reader.</summary>
    public static TraceSource Source => Internal.Trace.Source;
}
