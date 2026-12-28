// Port of upstream excelize/cell.go value operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using System.Globalization;

namespace Excelze.Net;

public sealed partial class File
{
    /// <summary>Gets the stored value of a cell as text.</summary>
    public string GetCellValue(string sheet, string cell, params Options[] options)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        _ = GetOptions(options);
        var coordinate = Excelize.CellNameToCoordinates(cell);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            var valueCoordinate = GetMergedTopLeft(worksheet, coordinate);
            if (!worksheet.Cells.TryGetValue(valueCoordinate, out var value))
            {
                return string.Empty;
            }

            return value.Type switch
            {
                CellType.SharedString when int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) && index >= 0 && index < _sharedStrings.Count => _sharedStrings[index],
                CellType.Bool => value.Value == "1" ? "TRUE" : "FALSE",
                _ => value.Value
            };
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
            return GetWorksheet(sheet).Cells.TryGetValue(coordinate, out var value) ? value.Type : CellType.Unset;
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

    /// <summary>Sets a floating-point cell value.</summary>
    public void SetCellFloat(string sheet, string cell, double value) => SetCellValue(sheet, cell, value);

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
            if (text.Length > Constants.TotalCellChars)
            {
                text = text[..Constants.TotalCellChars];
            }

            return new CellValue(CellType.SharedString, AddSharedString(text).ToString(CultureInfo.InvariantCulture));
        }

        if (value is char character)
        {
            return new CellValue(CellType.SharedString, AddSharedString(character.ToString()).ToString(CultureInfo.InvariantCulture));
        }

        if (value is byte[] bytes)
        {
            var textValue = System.Text.Encoding.UTF8.GetString(bytes);
            return new CellValue(CellType.SharedString, AddSharedString(textValue).ToString(CultureInfo.InvariantCulture));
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
}
