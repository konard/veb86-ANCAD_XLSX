using System;
using System.Collections.Generic;
using System.Data;

namespace AncadXlsx.Example;

/// <summary>Sample data as a CAD plug-in would collect it from a drawing (panels, devices, cables).</summary>
internal static class SampleData
{
    public static DataSet Create()
    {
        var data = new DataSet("PanelReport");

        var settings = data.Tables.Add("Settings");
        settings.Columns.Add("Object", typeof(string));
        settings.Columns.Add("Author", typeof(string));
        settings.Columns.Add("Organization", typeof(string));
        settings.Rows.Add("Административное здание, 2 этаж", "Иванов И.И.", "ООО «Проект»");

        var panels = data.Tables.Add("Panels");
        panels.Columns.Add("NMO_Name", typeof(string));
        panels.Columns.Add("Room", typeof(string));
        panels.Columns.Add("Voltage", typeof(int));
        panels.Columns.Add("DemandFactor", typeof(double));
        panels.Rows.Add("ЩО-1", "Электрощитовая 201", 380, 0.9);
        panels.Rows.Add("ЩО-2", "Коридор 210", 380, 0.8);
        panels.Rows.Add("ЩР-1", "Серверная 205", 380, 0.7);

        var devices = data.Tables.Add("Devices");
        devices.Columns.Add("Panel", typeof(string));
        devices.Columns.Add("Name", typeof(string));
        devices.Columns.Add("Qty", typeof(int));
        devices.Columns.Add("Power", typeof(double));
        devices.Columns.Add("CosPhi", typeof(double));
        devices.Columns.Add("Note", typeof(string));
        devices.Rows.Add("ЩО-1", "Светильник LED 36 Вт", 24, 0.036, 0.95, DBNull.Value);
        devices.Rows.Add("ЩО-1", "Светильник аварийный 8 Вт", 6, 0.008, 0.9, "Аварийное освещение");
        devices.Rows.Add("ЩО-1", "Прожектор LED 50 Вт", 4, 0.05, 0.95, DBNull.Value);
        devices.Rows.Add("ЩО-2", "Светильник LED 18 Вт", 16, 0.018, 0.95, DBNull.Value);
        devices.Rows.Add("ЩО-2", "Указатель «Выход»", 5, 0.003, 0.9, "Аварийное освещение");
        devices.Rows.Add("ЩР-1", "Кондиционер", 2, 3.5, 0.85, DBNull.Value);
        devices.Rows.Add("ЩР-1", "Розетка 16 А", 12, 0.3, 0.92, DBNull.Value);
        devices.Rows.Add("ЩР-1", "ИБП 6 кВА", 1, 5.4, 0.9, "Питание серверов");

        var cables = data.Tables.Add("Cables");
        cables.Columns.Add("Mark", typeof(string));
        cables.Columns.Add("From", typeof(string));
        cables.Columns.Add("To", typeof(string));
        cables.Columns.Add("Type", typeof(string));
        cables.Columns.Add("Length", typeof(double));
        cables.Rows.Add("ВРУ-ЩО-1", "ВРУ", "ЩО-1", "ВВГнг(А)-LS 5x10", 35.0);
        cables.Rows.Add("ВРУ-ЩО-2", "ВРУ", "ЩО-2", "ВВГнг(А)-LS 5x6", 48.5);
        cables.Rows.Add("ВРУ-ЩР-1", "ВРУ", "ЩР-1", "ВВГнг(А)-LS 5x16", 27.0);
        cables.Rows.Add("ЩО-1-Гр1", "ЩО-1", "Гр. 1", "ВВГнг(А)-LS 3x1.5", 62.0);

        return data;
    }

    public static Dictionary<string, object?> Variables() => new()
    {
        ["ProjectName"] = "Электроосвещение и силовое электрооборудование",
        ["ProjectCode"] = "ЭМ-2025-01",
        ["ReportDate"] = new DateTime(2025, 1, 31),
    };
}
