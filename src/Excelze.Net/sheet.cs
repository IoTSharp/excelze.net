// 中文说明：本文件实现工作表创建、命名、活动页、删除和维度生命周期操作。
// Port of upstream excelize/sheet.go sheet operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

namespace Excelze.Net;

public sealed partial class File
{
    /// <summary>Appends a worksheet and returns its zero-based index.</summary>
    public int NewSheet(string sheet)
    {
        ValidateSheetName(sheet);
        lock (_sync)
        {
            var existing = _worksheets.FindIndex(item => string.Equals(item.Name, sheet, StringComparison.OrdinalIgnoreCase));
            if (existing >= 0)
            {
                return existing;
            }

            var sheetId = _worksheets.Count == 0 ? 1 : _worksheets.Max(item => item.SheetId) + 1;
            _worksheets.Add(new Worksheet(sheet, sheetId));
            return _worksheets.Count - 1;
        }
    }

    /// <summary>Sets the active worksheet by zero-based index.</summary>
    public void SetActiveSheet(int index)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        lock (_sync)
        {
            if (_worksheets.Count == 0)
            {
                _activeSheetIndex = 0;
                return;
            }

            _activeSheetIndex = Math.Clamp(index, 0, _worksheets.Count - 1);
        }
    }

    /// <summary>Gets the active worksheet zero-based index.</summary>
    public int GetActiveSheetIndex()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        lock (_sync)
        {
            return _activeSheetIndex;
        }
    }

    /// <summary>Gets a worksheet name by zero-based index.</summary>
    public string GetSheetName(int index)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        lock (_sync)
        {
            return index >= 0 && index < _worksheets.Count ? _worksheets[index].Name : string.Empty;
        }
    }

    /// <summary>Gets worksheet names in workbook order.</summary>
    public IReadOnlyList<string> GetSheetList()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        lock (_sync)
        {
            return _worksheets.Select(item => item.Name).ToArray();
        }
    }

    /// <summary>Gets the worksheet ID to name map.</summary>
    public IReadOnlyDictionary<int, string> GetSheetMap()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        lock (_sync)
        {
            return _worksheets.ToDictionary(item => item.SheetId, item => item.Name);
        }
    }

    /// <summary>Gets a worksheet index by name, or -1 when it does not exist.</summary>
    public int GetSheetIndex(string sheet)
    {
        ValidateSheetName(sheet);
        lock (_sync)
        {
            return _worksheets.FindIndex(item => string.Equals(item.Name, sheet, StringComparison.OrdinalIgnoreCase));
        }
    }

    /// <summary>获取工作表声明的单元格维度。</summary>
    public string GetSheetDimension(string sheet)
    {
        lock (_sync)
        {
            return GetWorksheet(sheet).Dimension;
        }
    }

    /// <summary>设置工作表声明的单元格维度，并规范化大小写和坐标顺序。</summary>
    public void SetSheetDimension(string sheet, string dimension)
    {
        ArgumentNullException.ThrowIfNull(dimension);
        var normalized = NormalizeDimension(dimension);
        lock (_sync)
        {
            GetWorksheet(sheet).Dimension = normalized;
        }
    }

    /// <summary>规范化工作表维度，拒绝空单元格、越界坐标和多余分隔符。</summary>
    internal static string NormalizeDimension(string dimension)
    {
        if (dimension.Length == 0)
        {
            return string.Empty;
        }

        var parts = dimension.Split(':', StringSplitOptions.TrimEntries);
        if (parts.Length is < 1 or > 2 || parts.Any(string.IsNullOrEmpty))
        {
            throw Errors.InvalidParameter();
        }

        var first = Excelize.CellNameToCoordinates(parts[0]);
        if (parts.Length == 1)
        {
            return Excelize.CoordinatesToCellName(first.Column, first.Row);
        }

        var last = Excelize.CellNameToCoordinates(parts[1]);
        Span<int> coordinates = [first.Column, first.Row, last.Column, last.Row];
        Excelize.SortCoordinates(coordinates);
        return Excelize.CoordinatesToRangeRef(coordinates);
    }

    /// <summary>Renames a worksheet.</summary>
    public void SetSheetName(string source, string target)
    {
        ValidateSheetName(target);
        lock (_sync)
        {
            var worksheet = GetWorksheet(source);
            if (string.Equals(source, target, StringComparison.Ordinal))
            {
                return;
            }

            if (_worksheets.Any(item => !ReferenceEquals(item, worksheet) && string.Equals(item.Name, target, StringComparison.OrdinalIgnoreCase)))
            {
                throw Errors.ExistsSheet();
            }

            worksheet.Name = target;
        }
    }

    /// <summary>Deletes a worksheet by name.</summary>
    public void DeleteSheet(string sheet)
    {
        lock (_sync)
        {
            var index = _worksheets.FindIndex(item => string.Equals(item.Name, sheet, StringComparison.OrdinalIgnoreCase));
            if (index < 0)
            {
                return;
            }

            _worksheets.RemoveAt(index);
            if (_worksheets.Count == 0)
            {
                _activeSheetIndex = 0;
            }
            else if (index < _activeSheetIndex)
            {
                // 删除活动页之前的工作表后，活动索引必须随列表左移，仍指向原工作表。
                _activeSheetIndex--;
            }
            else
            {
                _activeSheetIndex = Math.Min(_activeSheetIndex, _worksheets.Count - 1);
            }
        }
    }

    private static void ValidateSheetName(string sheet)
    {
        if (string.IsNullOrWhiteSpace(sheet))
        {
            throw Errors.SheetNameBlank();
        }

        if (sheet.Length > Constants.MaxSheetNameLength)
        {
            throw Errors.SheetNameLength();
        }

        if (sheet[0] == '\'' || sheet[^1] == '\'')
        {
            throw Errors.SheetNameSingleQuote();
        }

        if (sheet.IndexOfAny([':', '\\', '/', '?', '*', '[', ']']) >= 0)
        {
            throw Errors.SheetNameInvalid();
        }
    }
}
