// Port of upstream excelize/lib.go coordinate and cell-reference helpers.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using System.Globalization;

namespace Excelze.Net;

public static partial class Excelize
{
    /// <summary>Converts a column number to an Excel column name.</summary>
    public static string ColumnNumberToName(int number)
    {
        if (number < Constants.MinColumns || number > Constants.MaxColumns)
        {
            throw Errors.ColumnNumber();
        }

        Span<char> buffer = stackalloc char[4];
        var position = buffer.Length;
        var value = number;
        while (value > 0)
        {
            value--;
            buffer[--position] = (char)('A' + value % 26);
            value /= 26;
        }

        return new string(buffer[position..]);
    }

    /// <summary>Converts an Excel column name to a column number.</summary>
    public static int ColumnNameToNumber(string column)
    {
        // 中文说明：空列名属于 Excelize 参数错误，统一抛出项目异常而非系统参数异常。
        if (string.IsNullOrEmpty(column))
        {
            throw Errors.InvalidParameter();
        }
        return ColumnNameToNumber(column.AsSpan());
    }

    /// <summary>Converts an Excel column name span to a column number without creating a substring.</summary>
    public static int ColumnNameToNumber(ReadOnlySpan<char> column)
    {
        if (column.IsEmpty)
        {
            throw Errors.InvalidParameter();
        }

        var value = 0;
        foreach (var character in column)
        {
            if (character == '$')
            {
                continue;
            }

            if (character is < 'A' or > 'Z' && character is < 'a' or > 'z')
            {
                throw Errors.InvalidParameter();
            }

            value = checked(value * 26 + char.ToUpperInvariant(character) - 'A' + 1);
            if (value > Constants.MaxColumns)
            {
                throw Errors.ColumnNumber();
            }
        }

        if (value == 0)
        {
            throw Errors.InvalidParameter();
        }

        return value;
    }

    /// <summary>Splits a cell reference into its column name and row number.</summary>
    public static (string Column, int Row) SplitCellName(string cell)
    {
        // 中文说明：空单元格名称不能进入字符扫描，直接返回项目定义的单元格错误。
        if (string.IsNullOrEmpty(cell))
        {
            throw Errors.InvalidCellName(cell ?? string.Empty);
        }

        var firstDigit = -1;
        for (var index = 0; index < cell.Length; index++)
        {
            var character = cell[index];
            if (character is >= '0' and <= '9')
            {
                firstDigit = index;
                break;
            }

            if (character != '$' && (character is < 'A' or > 'Z') && (character is < 'a' or > 'z'))
            {
                throw Errors.InvalidCellName(cell);
            }
        }

        if (firstDigit <= 0 || firstDigit == cell.Length)
        {
            throw Errors.InvalidCellName(cell);
        }

        var column = cell[..firstDigit];
        var rowText = cell[firstDigit..];
        if (!int.TryParse(rowText, NumberStyles.None, CultureInfo.InvariantCulture, out var row) || row < 1)
        {
            throw Errors.InvalidCellName(cell);
        }

        _ = ColumnNameToNumber(column);
        return (column, row);
    }

    /// <summary>Converts an alphanumeric cell name to one-based column and row coordinates.</summary>
    public static (int Column, int Row) CellNameToCoordinates(string cell)
    {
        // 中文说明：空引用先在字符串入口拦截，保持字符串和 Span 入口的异常模型一致。
        if (string.IsNullOrEmpty(cell))
        {
            throw Errors.InvalidCellName(cell ?? string.Empty);
        }
        return CellNameToCoordinates(cell.AsSpan());
    }

    /// <summary>Converts a cell name span without allocating the column substring.</summary>
    public static (int Column, int Row) CellNameToCoordinates(ReadOnlySpan<char> cell)
    {
        if (cell.IsEmpty)
        {
            throw Errors.InvalidCellName(string.Empty);
        }

        var firstDigit = -1;
        for (var index = 0; index < cell.Length; index++)
        {
            var character = cell[index];
            if (character is >= '0' and <= '9')
            {
                firstDigit = index;
                break;
            }

            if (character != '$' && (character is < 'A' or > 'Z') && (character is < 'a' or > 'z'))
            {
                throw Errors.InvalidCellName(cell.ToString());
            }
        }

        if (firstDigit <= 0 || firstDigit == cell.Length)
        {
            throw Errors.InvalidCellName(cell.ToString());
        }

        var rowText = cell[firstDigit..];
        if (!int.TryParse(rowText, NumberStyles.None, CultureInfo.InvariantCulture, out var row) || row < 1)
        {
            throw Errors.InvalidCellName(cell.ToString());
        }

        var column = cell[..firstDigit];
        var columnNumber = ColumnNameToNumber(column);
        if (row > Constants.TotalRows)
        {
            throw Errors.MaxRows();
        }

        return (columnNumber, row);
    }

    /// <summary>Converts one-based coordinates to an Excel cell name.</summary>
    public static string CoordinatesToCellName(int column, int row, bool absolute = false)
    {
        if (column < Constants.MinColumns || row < Constants.MinColumns)
        {
            throw Errors.InvalidCellReference(column, row);
        }

        if (row > Constants.TotalRows)
        {
            throw Errors.MaxRows();
        }

        var name = ColumnNumberToName(column);
        var digits = row.ToString(CultureInfo.InvariantCulture);
        return absolute ? $"${name}${digits}" : name + digits;
    }

    /// <summary>Joins a column name and one-based row number into an Excel cell name.</summary>
    public static string JoinCellName(string column, int row)
    {
        // 中文说明：空列名在组合坐标前拒绝，避免依赖 .NET 参数异常类型。
        if (string.IsNullOrEmpty(column))
        {
            throw Errors.InvalidParameter();
        }
        if (row < Constants.MinColumns || row > Constants.TotalRows)
        {
            throw Errors.InvalidCellReference(1, row);
        }

        var columnNumber = ColumnNameToNumber(column.AsSpan());
        return CoordinatesToCellName(columnNumber, row);
    }

    internal static string CoordinatesToRangeRef(ReadOnlySpan<int> coordinates, bool absolute = false)
    {
        if (coordinates.Length != 4)
        {
            throw Errors.Coordinates();
        }

        return CoordinatesToCellName(coordinates[0], coordinates[1], absolute) + ":" +
            CoordinatesToCellName(coordinates[2], coordinates[3], absolute);
    }

    internal static void SortCoordinates(Span<int> coordinates)
    {
        if (coordinates.Length != 4)
        {
            throw Errors.Coordinates();
        }

        if (coordinates[2] < coordinates[0])
        {
            (coordinates[0], coordinates[2]) = (coordinates[2], coordinates[0]);
        }

        if (coordinates[3] < coordinates[1])
        {
            (coordinates[1], coordinates[3]) = (coordinates[3], coordinates[1]);
        }
    }

    internal static string NormalizeZipPath(string path)
    {
        return path.Replace('\\', '/').TrimStart('/');
    }

    internal static int CountUtf16String(string value) => value.Length;

    internal static string TruncateUtf16Units(string value, int max)
    {
        if (value.Length <= max)
        {
            return value;
        }

        if (max > 0 && char.IsSurrogatePair(value, max - 1))
        {
            max--;
        }

        return value[..max];
    }
}
