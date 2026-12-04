using System;
using System.Globalization;
using ClosedXML.Excel;

namespace AncadXlsx.Core.Internal;

/// <summary>Conversions between .NET values and <see cref="XLCellValue"/>.</summary>
internal static class CellValues
{
    /// <summary>Converts a <see cref="System.Data.DataRow"/> value to a cell value keeping its native type.</summary>
    public static XLCellValue ToCellValue(object? value)
    {
        switch (value)
        {
            case null:
            case DBNull:
                return Blank.Value;
            case XLCellValue cellValue:
                return cellValue;
            case string s:
                return s;
            case bool b:
                return b;
            case DateTime dt:
                return dt;
            case DateTimeOffset dto:
                return dto.DateTime;
            case TimeSpan ts:
                return ts;
            case double d:
                return FromDouble(d);
            case float f:
                return FromDouble(f);
            case decimal m:
                return (double)m;
            case int i:
                return i;
            case long l:
                return l;
            case short sh:
                return sh;
            case byte by:
                return by;
            case sbyte sb:
                return sb;
            case ushort us:
                return us;
            case uint ui:
                return ui;
            case ulong ul:
                return (double)ul;
            case char ch:
                return ch.ToString();
            case Enum e:
                return e.ToString();
            case IFormattable formattable:
                return formattable.ToString(null, CultureInfo.InvariantCulture);
            default:
                return value.ToString() ?? string.Empty;
        }
    }

    private static XLCellValue FromDouble(double d) =>
        double.IsNaN(d) || double.IsInfinity(d) ? XLError.NumberInvalid : d;

    /// <summary>Converts a value to text for interpolation into a longer string.</summary>
    public static string ToText(object? value, IFormatProvider culture, string? format = null)
    {
        switch (value)
        {
            case null:
            case DBNull:
                return string.Empty;
            case string s:
                return s;
            case XLCellValue cellValue:
                return cellValue.IsBlank ? string.Empty : cellValue.ToString(culture as CultureInfo ?? CultureInfo.CurrentCulture);
            case IFormattable formattable:
                return formattable.ToString(string.IsNullOrEmpty(format) ? null : format, culture);
            default:
                return value.ToString() ?? string.Empty;
        }
    }

    /// <summary>Converts a cell value to a .NET object (blank → <see cref="DBNull.Value"/>).</summary>
    public static object FromCellValue(XLCellValue value)
    {
        switch (value.Type)
        {
            case XLDataType.Blank:
                return DBNull.Value;
            case XLDataType.Boolean:
                return value.GetBoolean();
            case XLDataType.Number:
                return value.GetNumber();
            case XLDataType.Text:
                var text = value.GetText();
                return text.Length == 0 ? DBNull.Value : text;
            case XLDataType.DateTime:
                return value.GetDateTime();
            case XLDataType.TimeSpan:
                return value.GetTimeSpan();
            case XLDataType.Error:
                return ErrorToText(value.GetError());
            default:
                return value.ToString(CultureInfo.InvariantCulture);
        }
    }

    public static string ErrorToText(XLError error) => error switch
    {
        XLError.NullValue => "#NULL!",
        XLError.DivisionByZero => "#DIV/0!",
        XLError.IncompatibleValue => "#VALUE!",
        XLError.CellReference => "#REF!",
        XLError.NameNotRecognized => "#NAME?",
        XLError.NumberInvalid => "#NUM!",
        XLError.NoValueAvailable => "#N/A",
        _ => "#" + error,
    };
}
