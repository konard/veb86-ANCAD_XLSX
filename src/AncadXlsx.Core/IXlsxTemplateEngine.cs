namespace AncadXlsx.Core;

/// <summary>Renders <c>.xlsx</c> templates with data.</summary>
public interface IXlsxTemplateEngine
{
    /// <summary>Renders the template described by <paramref name="request"/> and saves the result.</summary>
    ExportReport Render(TemplateExportRequest request);
}
