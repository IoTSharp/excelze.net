// Port of upstream excelize/col.go column visibility and width operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.
// 中文说明：本文件实现工作表按列读取、列宽和列可见性操作。

namespace Excelze.Net;

public sealed partial class File
{
    /// <summary>返回按工作表列分组的单元格值。</summary>
    public IReadOnlyList<IReadOnlyList<string>> GetCols(string sheet, params Options[] options)
    {
        using var columns = Cols(sheet, options);
        var result = new List<IReadOnlyList<string>>();
        while (columns.Next())
        {
            result.Add(columns.Rows());
        }

        if (columns.Error is not null)
        {
            throw columns.Error;
        }

        return result;
    }

    /// <summary>创建一个按工作表列顺序读取的列迭代器。</summary>
    public Cols Cols(string sheet, params Options[] options)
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

            return new Cols(result);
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

/// <summary>按列遍历工作表中的稀疏单元格值。</summary>
public sealed class Cols : IDisposable
{
    private readonly IReadOnlyList<IReadOnlyList<string>> _columns;
    private int _index = -1;
    private bool _closed;

    internal Cols(IReadOnlyList<IReadOnlyList<string>> columns)
    {
        _columns = columns;
    }

    /// <summary>移动到下一列，返回是否存在可读取的列。</summary>
    public bool Next()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        _index++;
        return _index < _columns.Count;
    }

    /// <summary>获取当前列的值，尾部空单元格已按工作表范围保留。</summary>
    public IReadOnlyList<string> Rows()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        return _index >= 0 && _index < _columns.Count ? _columns[_index] : [];
    }

    /// <summary>获取列迭代过程中记录的错误。</summary>
    public Exception? Error => null;

    /// <summary>关闭列迭代器。</summary>
    public void Close() => Dispose();

    /// <summary>释放列迭代器状态。</summary>
    public void Dispose() => _closed = true;
}
