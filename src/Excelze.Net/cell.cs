// Port of upstream excelize/cell.go value operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using System.Globalization;

namespace Excelze.Net;

public sealed partial class File
{
    internal static bool CheckCellInRangeRef(string cell, ReadOnlySpan<char> range)
    {
        var point = Excelize.CellNameToCoordinates(cell);
        int separator = range.IndexOf(':');
        if (separator < 0 || range[(separator + 1)..].Contains(':'))
        {
            return false;
        }

        var start = Excelize.CellNameToCoordinates(range[..separator]);
        var end = Excelize.CellNameToCoordinates(range[(separator + 1)..]);
        return new MergeRange(start.Column, start.Row, end.Column, end.Row).Contains(point.Column, point.Row);
    }

    /// <summary>Gets the stored value of a cell as text.</summary>
    public string GetCellValue(string sheet, string cell, params Options[] options)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        var readOptions = options.Length == 0 ? _options : NormalizeOptions(options[0]);
        var coordinate = Excelize.CellNameToCoordinates(cell);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            var valueCoordinate = GetMergedTopLeft(worksheet, coordinate);
            if (!worksheet.Cells.TryGetValue(valueCoordinate, out var value))
            {
                return string.Empty;
            }

            return ResolveCellValue(value, readOptions.RawCellValue);
        }
    }

    private static (int Column, int Row) GetMergedTopLeft(Worksheet worksheet, (int Column, int Row) coordinate)
    {
        foreach (var range in worksheet.MergedRanges)
        {
            if (range.Contains(coordinate.Column, coordinate.Row))
            {
                return (range.StartColumn, range.StartRow);
            }
        }

        return coordinate;
    }

    /// <summary>Gets the stored cell type.</summary>
    public CellType GetCellType(string sheet, string cell)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        var coordinate = Excelize.CellNameToCoordinates(cell);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            return worksheet.Cells.TryGetValue(GetMergedTopLeft(worksheet, coordinate), out var value) ? value.Type : CellType.Unset;
        }
    }

    /// <summary>Sets a value using the supported primitive and date types.</summary>
    public void SetCellValue(string sheet, string cell, object? value)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        var coordinate = Excelize.CellNameToCoordinates(cell);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            worksheet.Cells[coordinate] = ConvertValue(value);
        }
    }

    /// <summary>Sets a string cell value using the shared string table.</summary>
    public void SetCellStr(string sheet, string cell, string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        SetCellValue(sheet, cell, value);
    }

    /// <summary>Sets a Boolean cell value.</summary>
    public void SetCellBool(string sheet, string cell, bool value) => SetCellValue(sheet, cell, value);

    /// <summary>Sets an integer cell value.</summary>
    public void SetCellInt(string sheet, string cell, long value) => SetCellValue(sheet, cell, value);

    /// <summary>Sets an unsigned integer without converting it to a floating-point number.</summary>
    public void SetCellUint(string sheet, string cell, ulong value) => SetCellValue(sheet, cell, value);

    /// <summary>Sets a floating-point cell value.</summary>
    public void SetCellFloat(string sheet, string cell, double value) => SetCellValue(sheet, cell, value);

    /// <summary>Writes a 32- or 64-bit number with the requested decimal places, or -1 for automatic precision.</summary>
    public void SetCellFloat(string sheet, string cell, double value, int precision, int bitSize)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        if (bitSize is not (32 or 64) || precision is < -1 or > Constants.TotalCellChars)
        {
            throw Errors.InvalidParameter();
        }

        var coordinate = Excelize.CellNameToCoordinates(cell);
        lock (_sync)
        {
            GetWorksheet(sheet).Cells[coordinate] = ConvertFloat(value, precision, bitSize);
        }
    }

    /// <summary>Sets a blank or default text cell value.</summary>
    public void SetCellDefault(string sheet, string cell, object? value) => SetCellValue(sheet, cell, value);

    /// <summary>Writes consecutive values starting at a cell reference.</summary>
    public void SetSheetRow(string sheet, string cell, IReadOnlyList<object?> values)
    {
        ArgumentNullException.ThrowIfNull(values);
        var (column, row) = Excelize.CellNameToCoordinates(cell);
        for (var index = 0; index < values.Count; index++)
        {
            if (column + index > Constants.MaxColumns)
            {
                throw Errors.ColumnNumber();
            }

            SetCellValue(sheet, Excelize.CoordinatesToCellName(column + index, row), values[index]);
        }
    }

    private CellValue ConvertValue(object? value)
    {
        if (value is null)
        {
            return new CellValue(CellType.Unset, string.Empty);
        }

        if (value is string text)
        {
            text = Excelize.TruncateUtf16Units(text, Constants.TotalCellChars);
            return new CellValue(CellType.SharedString, AddSharedString(text).ToString(CultureInfo.InvariantCulture));
        }

        if (value is char character)
        {
            return new CellValue(CellType.SharedString, AddSharedString(character.ToString()).ToString(CultureInfo.InvariantCulture));
        }

        if (value is byte[] bytes)
        {
            return ConvertValue(System.Text.Encoding.UTF8.GetString(bytes));
        }

        if (value is float single)
        {
            return ConvertFloat(single, -1, 32);
        }

        if (value is double number)
        {
            return ConvertFloat(number, -1, 64);
        }

        if (value is bool boolean)
        {
            return new CellValue(CellType.Bool, boolean ? "1" : "0");
        }

        if (value is DateTime dateTime)
        {
            return new CellValue(CellType.Date, Excelize.TimeToExcelTime(dateTime).ToString("G17", CultureInfo.InvariantCulture));
        }

        if (value is DateTimeOffset dateTimeOffset)
        {
            return new CellValue(CellType.Date, Excelize.TimeToExcelTime(dateTimeOffset.UtcDateTime).ToString("G17", CultureInfo.InvariantCulture));
        }

        if (value is TimeSpan duration)
        {
            return new CellValue(CellType.Number, duration.TotalDays.ToString("G17", CultureInfo.InvariantCulture));
        }

        if (value is IFormattable formattable)
        {
            return new CellValue(CellType.Number, formattable.ToString(null, CultureInfo.InvariantCulture) ?? string.Empty);
        }

        var fallback = Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        return new CellValue(CellType.SharedString, AddSharedString(fallback).ToString(CultureInfo.InvariantCulture));
    }

    private CellValue ConvertFloat(double value, int precision, int bitSize)
    {
        if (bitSize == 32)
        {
            value = (float)value;
        }

        if (!double.IsFinite(value))
        {
            return ConvertValue(double.IsNaN(value) ? "NaN" : value < 0 ? "-Inf" : "+Inf");
        }

        var culture = CultureInfo.InvariantCulture;
        if (precision >= 0)
        {
            return new CellValue(CellType.Number, value.ToString("F" + precision.ToString(culture), culture));
        }

        // Go's 'f', -1 uses the shortest round-tripping digits without an exponent.
        string text = bitSize == 32 ? ((float)value).ToString("R", culture) : value.ToString("R", culture);
        int exponent = text.IndexOf('E');
        if (exponent >= 0)
        {
            var sign = text[0] == '-' ? "-" : "";
            var digits = text[sign.Length..exponent].Replace(".", "");
            int point = 1 + int.Parse(text.AsSpan(exponent + 1), culture);
            text = sign + (point <= 0 ? "0." + new string('0', -point) + digits :
                point >= digits.Length ? digits.PadRight(point, '0') : digits.Insert(point, "."));
        }

        // Excelize truncates (rather than rounds) beyond 15 significant digits.
        if (text.Length > 15 && Math.Abs(value) != double.MaxValue)
        {
            int significant = 0;
            for (int i = 0; i < text.Length; i++)
            {
                if (!char.IsAsciiDigit(text[i]) || (significant == 0 && text[i] == '0'))
                {
                    continue;
                }

                if (++significant > 15)
                {
                    int point = text.IndexOf('.');
                    text = point >= 0 && i > point ? text[..i].TrimEnd('.') :
                        text[..i].PadRight(point < 0 ? text.Length : point, '0');
                    break;
                }
            }
        }

        return new CellValue(CellType.Number, text);
    }
}
