// Port of upstream excelize/col.go column visibility and width operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

namespace Excelze.Net;

public sealed partial class File
{
    /// <summary>Returns worksheet values grouped by column.</summary>
    public IReadOnlyList<IReadOnlyList<string>> GetCols(string sheet, params Options[] options)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        _ = GetOptions(options);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            var lastColumn = worksheet.Cells.Count == 0 ? 0 : worksheet.Cells.Keys.Max(item => item.Column);
            var lastRow = worksheet.Cells.Count == 0 ? 0 : worksheet.Cells.Keys.Max(item => item.Row);
            var result = new List<IReadOnlyList<string>>(lastColumn);
            for (var column = 1; column <= lastColumn; column++)
            {
                var values = new string[lastRow];
                for (var row = 1; row <= lastRow; row++)
                {
                    values[row - 1] = worksheet.Cells.TryGetValue((column, row), out var value) ? ResolveCellValue(value) : string.Empty;
                }

                result.Add(values);
            }

            return result;
        }
    }

    /// <summary>Gets the width of a worksheet column.</summary>
    public double GetColWidth(string sheet, string col)
    {
        var column = Excelize.ColumnNameToNumber(col);
        lock (_sync)
        {
            return GetWorksheet(sheet).Columns.TryGetValue(column, out var value) ? value.Width : Constants.DefaultColumnWidth;
        }
    }

    /// <summary>Sets the width of one column or an inclusive column range.</summary>
    public void SetColWidth(string sheet, string startCol, string endCol, double width)
    {
        if (double.IsNaN(width) || double.IsInfinity(width) || width < 0 || width > Constants.MaxColumnWidth)
        {
            throw Errors.ColumnWidth();
        }

        var (min, max) = ParseColumnRange($"{startCol}:{endCol}");
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            for (var column = min; column <= max; column++)
            {
                var visible = worksheet.Columns.TryGetValue(column, out var current) ? current.Visible : true;
                worksheet.Columns[column] = new ColumnValue(width, visible);
            }
        }
    }

    /// <summary>Gets whether a worksheet column is visible.</summary>
    public bool GetColVisible(string sheet, string col)
    {
        var column = Excelize.ColumnNameToNumber(col);
        lock (_sync)
        {
            return GetWorksheet(sheet).Columns.TryGetValue(column, out var value) ? value.Visible : true;
        }
    }

    /// <summary>Sets visibility for one column or an inclusive column range.</summary>
    public void SetColVisible(string sheet, string columns, bool visible)
    {
        var (min, max) = ParseColumnRange(columns);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            for (var column = min; column <= max; column++)
            {
                var width = worksheet.Columns.TryGetValue(column, out var current) ? current.Width : Constants.DefaultColumnWidth;
                worksheet.Columns[column] = new ColumnValue(width, visible);
            }
        }
    }

    private static (int Min, int Max) ParseColumnRange(string value)
    {
        var parts = value.Split(':', StringSplitOptions.TrimEntries);
        if (parts.Length is < 1 or > 2 || parts.Any(string.IsNullOrEmpty))
        {
            throw Errors.InvalidColumnRange();
        }

        var first = Excelize.ColumnNameToNumber(parts[0]);
        var last = parts.Length == 1 ? first : Excelize.ColumnNameToNumber(parts[1]);
        return first <= last ? (first, last) : (last, first);
    }
}
