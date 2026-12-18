#if NETFRAMEWORK
using Xunit;

// ClosedXML/OpenXML packaging is not thread-safe. Concurrent workbook tests have
// intermittently produced duplicate content-type keys on .NET Framework.
// https://github.com/ClosedXML/ClosedXML/issues/1662
[assembly: CollectionBehavior(DisableTestParallelization = true)]
#endif
