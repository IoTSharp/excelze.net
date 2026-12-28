// Port of upstream excelize/errors.go.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

namespace Excelze.Net;

/// <summary>Base exception for Excelize.NET operations.</summary>
public class ExcelizeException : Exception
{
    public ExcelizeException(string message) : base(message)
    {
    }

    public ExcelizeException(string message, Exception innerException) : base(message, innerException)
    {
    }
}

/// <summary>Error raised when a requested worksheet does not exist.</summary>
public sealed class ErrSheetNotExist : ExcelizeException
{
    public ErrSheetNotExist(string sheetName) : base($"sheet {sheetName} does not exist")
    {
        SheetName = sheetName;
    }

    public string SheetName { get; }
}

/// <summary>Names of the errors ported from the upstream error table.</summary>
public static class Errors
{
    public static ExcelizeException AddVbaProject() => Create("unsupported VBA project");
    public static ExcelizeException CellCharsLength() => Create($"cell value must be 0-{Constants.TotalCellChars} characters");
    public static ExcelizeException ColumnWidth() => Create($"the width of the column must be less than or equal to {Constants.MaxColumnWidth} characters");
    public static ExcelizeException RowHeight() => Create($"the height of the row must be less than or equal to {Constants.MaxRowHeight} points");
    public static ExcelizeException ColumnNumber() => Create($"the column number must be greater than or equal to {Constants.MinColumns} and less than or equal to {Constants.MaxColumns}");
    public static ExcelizeException Coordinates() => Create("coordinates length must be 4");
    public static ExcelizeException ExistsSheet() => Create("the same name sheet already exists");
    public static ExcelizeException InvalidParameter() => Create("parameter is invalid");
    public static ExcelizeException MaxRows() => Create("row number exceeds maximum limit");
    public static ExcelizeException OptionsUnzipSizeLimit() => Create("the value of UnzipSizeLimit should be greater than or equal to UnzipXMLSizeLimit");
    public static ExcelizeException ParameterRequired() => Create("parameter is required");
    public static ExcelizeException Save() => Create("no path defined for file, consider File.WriteTo or File.Write");
    public static ExcelizeException SheetNameBlank() => Create("the sheet name can not be blank");
    public static ExcelizeException SheetNameInvalid() => Create("the sheet can not contain any of the characters :\\/?*[or]");
    public static ExcelizeException SheetNameLength() => Create($"the sheet name length exceeds the {Constants.MaxSheetNameLength} characters limit");
    public static ExcelizeException SheetNameSingleQuote() => Create("the first or last character of the sheet name can not be a single quote");
    public static ExcelizeException UnsupportedWorkbookFileFormat() => Create("unsupported workbook file format");

    internal static ExcelizeException InvalidCellName(string cell) => Create($"invalid cell name \"{cell}\"");
    internal static ExcelizeException InvalidCellReference(int column, int row) => Create($"invalid cell reference [{column}, {row}]");
    internal static ExcelizeException InvalidExcelDate(double value) => Create($"invalid date value {value.ToString(System.Globalization.CultureInfo.InvariantCulture)}, negative values are not supported");
    internal static ExcelizeException InvalidColumnRange() => Create("invalid column range");
    internal static ExcelizeException InvalidRowNumber(int row) => Create($"invalid row number {row}");
    internal static ExcelizeException MaxFilePathLength() => Create($"file path length exceeds maximum limit {Constants.MaxFilePathLength} characters");
    internal static ExcelizeException UnzipSizeLimit(long limit) => Create($"unzip size exceeds maximum limit {limit} bytes");

    private static ExcelizeException Create(string message) => new(message);
}
