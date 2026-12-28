// Port of upstream excelize/rows.go row traversal operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

namespace Excelze.Net;

public sealed partial class File
{
    /// <summary>Returns worksheet rows with trailing blank cells removed.</summary>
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

        return result;
    }

    /// <summary>Creates a row iterator for a worksheet.</summary>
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
            return new Rows(this, grouped);
        }
    }

    internal string ResolveCellValue(CellValue value)
    {
        return value.Type switch
        {
            CellType.SharedString when int.TryParse(value.Value, out var index) && index >= 0 && index < _sharedStrings.Count => _sharedStrings[index],
            CellType.Bool => value.Value == "1" ? "TRUE" : "FALSE",
            _ => value.Value
        };
    }
}

/// <summary>In-memory row iterator mirroring the upstream Rows API.</summary>
public sealed class Rows : IDisposable
{
    private readonly File _file;
    private readonly IReadOnlyList<RowData> _rows;
    private int _index = -1;
    private bool _closed;

    internal Rows(File file, IReadOnlyList<RowData> rows)
    {
        _file = file;
        _rows = rows;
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

    public Exception? Error => null;

    public void Close() => Dispose();

    public void Dispose() => _closed = true;
}

internal sealed record RowData(int Number, Dictionary<int, File.CellValue> Cells);
