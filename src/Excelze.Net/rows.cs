// Port of upstream excelize/rows.go row traversal operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

namespace Excelze.Net;

public sealed partial class File
{
    /// <summary>Gets the height of a worksheet row in points.</summary>
    public double GetRowHeight(string sheet, int row)
    {
        ValidateRowNumber(row);
        lock (_sync)
        {
            return GetWorksheet(sheet).Rows.TryGetValue(row, out var value) ? value.Height : Constants.DefaultRowHeight;
        }
    }

    /// <summary>Sets the height of a worksheet row in points.</summary>
    public void SetRowHeight(string sheet, int row, double height)
    {
        ValidateRowNumber(row);
        if (double.IsNaN(height) || double.IsInfinity(height) || height < 0 || height > Constants.MaxRowHeight)
        {
            throw Errors.RowHeight();
        }

        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            var visible = worksheet.Rows.TryGetValue(row, out var current) ? current.Visible : true;
            worksheet.Rows[row] = new RowValue(height, visible);
        }
    }

    /// <summary>Gets whether a worksheet row is visible.</summary>
    public bool GetRowVisible(string sheet, int row)
    {
        ValidateRowNumber(row);
        lock (_sync)
        {
            return GetWorksheet(sheet).Rows.TryGetValue(row, out var value) ? value.Visible : true;
        }
    }

    /// <summary>Sets whether a worksheet row is visible.</summary>
    public void SetRowVisible(string sheet, int row, bool visible)
    {
        ValidateRowNumber(row);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            var height = worksheet.Rows.TryGetValue(row, out var current) ? current.Height : Constants.DefaultRowHeight;
            worksheet.Rows[row] = new RowValue(height, visible);
        }
    }

    /// <summary>返回工作表行，并移除每行末尾的空单元格。</summary>
    public IReadOnlyList<IReadOnlyList<string>> GetRows(string sheet, params Options[] options)
    {
        using var rows = Rows(sheet, options);
        var result = new List<IReadOnlyList<string>>();
        while (rows.Next())
        {
            while (result.Count < rows.RowNumber - 1)
            {
                result.Add([]);
            }

            result.Add(rows.Columns());
        }

        // 中文说明：GetRows 不是流式返回，必须把迭代器记录的 XML 错误传递给调用方。
        if (rows.Error is not null)
        {
            throw rows.Error;
        }

        return result;
    }

    /// <summary>创建按工作表顺序读取的行迭代器。</summary>
    public Rows Rows(string sheet, params Options[] options)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        _ = GetOptions(options);
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            var grouped = worksheet.Cells
                .GroupBy(item => item.Key.Row)
                .OrderBy(group => group.Key)
                .Select(group => new RowData(group.Key, group.ToDictionary(item => item.Key.Column, item => item.Value)))
                .ToArray();
            return new Rows(this, grouped, worksheet.RowError);
        }
    }

    internal string ResolveCellValue(CellValue value, bool raw = false)
    {
        return value.Type switch
        {
            CellType.SharedString when int.TryParse(value.Value, out var index) && index >= 0 && index < _sharedStrings.Count => _sharedStrings[index],
            CellType.Bool when !raw => value.Value == "1" ? "TRUE" : "FALSE",
            CellType.Number when !raw && value.Value.Contains('.') && !value.Value.AsSpan().ContainsAny('e', 'E')
                => value.Value.TrimEnd('0').TrimEnd('.'),
            _ => value.Value
        };
    }

    private static void ValidateRowNumber(int row)
    {
        if (row < Constants.MinColumns || row > Constants.TotalRows)
        {
            throw Errors.InvalidRowNumber(row);
        }
    }
}

/// <summary>在内存中按工作表顺序遍历行，保持上游 Rows API 的基本行为。</summary>
public sealed class Rows : IDisposable
{
    private readonly File _file;
    private readonly IReadOnlyList<RowData> _rows;
    private readonly Exception? _error;
    private int _index = -1;
    private bool _closed;

    internal Rows(File file, IReadOnlyList<RowData> rows, Exception? error)
    {
        _file = file;
        _rows = rows;
        _error = error;
    }

    /// <summary>Moves to the next non-empty row.</summary>
    public bool Next()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        _index++;
        return _index < _rows.Count;
    }

    /// <summary>Returns the current row with trailing blank cells removed.</summary>
    public IReadOnlyList<string> Columns()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        if (_index < 0 || _index >= _rows.Count)
        {
            return [];
        }

        var row = _rows[_index];
        var lastColumn = row.Cells.Count == 0 ? 0 : row.Cells.Keys.Max();
        var values = new string[lastColumn];
        for (var column = 1; column <= lastColumn; column++)
        {
            values[column - 1] = row.Cells.TryGetValue(column, out var value) ? _file.ResolveCellValue(value) : string.Empty;
        }

        return values;
    }

    /// <summary>Returns the one-based worksheet row number of the current row.</summary>
    public int RowNumber => _index >= 0 && _index < _rows.Count ? _rows[_index].Number : 0;

    /// <summary>获取工作表 XML 迭代过程中记录的错误。</summary>
    public Exception? Error => _error;

    public void Close() => Dispose();

    public void Dispose() => _closed = true;
}

internal sealed record RowData(int Number, Dictionary<int, File.CellValue> Cells);
