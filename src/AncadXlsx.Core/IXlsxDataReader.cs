using System.Data;

namespace AncadXlsx.Core;

/// <summary>Reads <c>.xlsx</c> worksheets and Excel tables back into a <see cref="DataSet"/>.</summary>
public interface IXlsxDataReader
{
    /// <summary>Читает все листы или указанные листы/умные таблицы .xlsx в DataSet.</summary>
    DataSet ReadToDataSet(string filePath, XlsxReadOptions? options = null);
}
