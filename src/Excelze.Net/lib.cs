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
        ArgumentException.ThrowIfNullOrEmpty(column);

        var value = 0;
        foreach (var character in column.AsSpan())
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
        ArgumentException.ThrowIfNullOrEmpty(cell);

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
        var (columnName, row) = SplitCellName(cell);
        if (row > Constants.TotalRows)
        {
            throw Errors.MaxRows();
        }

        return (ColumnNameToNumber(columnName), row);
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

        var name = $"{ColumnNumberToName(column)}{row.ToString(CultureInfo.InvariantCulture)}";
        return absolute ? $"${name[..^row.ToString(CultureInfo.InvariantCulture).Length]}${row.ToString(CultureInfo.InvariantCulture)}" : name;
    }

    internal static string NormalizeZipPath(string path)
    {
        return path.Replace('\\', '/').TrimStart('/');
    }

    internal static int CountUtf16String(string value) => value.Length;
}
