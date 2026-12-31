// 中文说明：本文件负责工作簿模型、归档读取和工作表 XML 解析。
// Port of upstream excelize.go and the initial File model.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;

namespace Excelze.Net;

/// <summary>Options for opening and reading a spreadsheet.</summary>
public sealed class Options
{
    public uint MaxCalcIterations { get; init; }
    public string? Password { get; init; }
    public bool RawCellValue { get; init; }
    public long UnzipSizeLimit { get; init; } = Constants.UnzipSizeLimit;
    public long UnzipXMLSizeLimit { get; init; } = Constants.StreamChunkSize;
    public string? TmpDir { get; init; }
    public string? ShortDatePattern { get; init; }
    public string? LongDatePattern { get; init; }
    public string? LongTimePattern { get; init; }
    public string? CultureInfo { get; init; }
}

/// <summary>Represents a workbook and its worksheets.</summary>
public sealed partial class File : IDisposable
{
    private readonly object _sync = new();
    private readonly List<Worksheet> _worksheets = [];
    private readonly List<string> _sharedStrings = [];
    private readonly Dictionary<string, int> _sharedStringIndexes = new(StringComparer.Ordinal);
    private readonly Dictionary<string, byte[]> _packageParts = new(StringComparer.OrdinalIgnoreCase);
    private Options _options;
    private int _activeSheetIndex;
    private bool _closed;

    private File(Options options)
    {
        _options = NormalizeOptions(options);
    }

    /// <summary>Gets the source or destination path associated with the workbook.</summary>
    public string? Path { get; private set; }

    /// <summary>Gets the active options used for the workbook.</summary>
    public Options CurrentOptions => _options;

    /// <summary>Creates a workbook containing the default Sheet1 worksheet.</summary>
    public static File NewFile(params Options[] options)
    {
        var file = new File(SelectOptions(options));
        file._worksheets.Add(new Worksheet("Sheet1", 1));
        return file;
    }

    /// <summary>Opens an XLSX-compatible file from disk.</summary>
    public static File OpenFile(string filename, params Options[] options)
    {
        ArgumentException.ThrowIfNullOrEmpty(filename);
        using var stream = System.IO.File.OpenRead(System.IO.Path.GetFullPath(filename));
        var file = Open(stream, options);
        file.Path = filename;
        return file;
    }

    /// <summary>Opens an XLSX-compatible archive from a stream without closing the input stream.</summary>
    public static File Open(Stream input, params Options[] options)
    {
        ArgumentNullException.ThrowIfNull(input);
        var file = new File(SelectOptions(options));
        file.ReadArchive(input);
        return file;
    }

    internal IReadOnlyList<Worksheet> Worksheets => _worksheets;
    internal IReadOnlyList<string> SharedStrings => _sharedStrings;
    internal int ActiveSheetIndex => _activeSheetIndex;

    internal int AddSharedString(string value)
    {
        if (_sharedStringIndexes.TryGetValue(value, out var index))
        {
            return index;
        }

        index = _sharedStrings.Count;
        _sharedStrings.Add(value);
        _sharedStringIndexes[value] = index;
        return index;
    }

    internal Options GetOptions(Options[] options)
    {
        if (options.Length == 0)
        {
            return _options;
        }

        _options = NormalizeOptions(options[0]);
        return _options;
    }

    internal Worksheet GetWorksheet(string sheet)
    {
        ValidateSheetName(sheet);
        var worksheet = _worksheets.FirstOrDefault(item => string.Equals(item.Name, sheet, StringComparison.OrdinalIgnoreCase));
        return worksheet ?? throw new ErrSheetNotExist(sheet);
    }

    internal Worksheet GetWorksheetByIndex(int index)
    {
        if (index < 0 || index >= _worksheets.Count)
        {
            throw Errors.InvalidParameter();
        }

        return _worksheets[index];
    }

    internal static Options SelectOptions(Options[] options) => options.Length == 0 ? new Options() : options[0];

    private static Options NormalizeOptions(Options options)
    {
        var unzipSizeLimit = options.UnzipSizeLimit == 0 ? Constants.UnzipSizeLimit : options.UnzipSizeLimit;
        var unzipXmlSizeLimit = options.UnzipXMLSizeLimit == 0 ? Constants.StreamChunkSize : options.UnzipXMLSizeLimit;
        if (unzipXmlSizeLimit > unzipSizeLimit)
        {
            throw Errors.OptionsUnzipSizeLimit();
        }

        return new Options
        {
            MaxCalcIterations = options.MaxCalcIterations,
            Password = options.Password,
            RawCellValue = options.RawCellValue,
            UnzipSizeLimit = unzipSizeLimit,
            UnzipXMLSizeLimit = unzipXmlSizeLimit,
            TmpDir = options.TmpDir,
            ShortDatePattern = options.ShortDatePattern,
            LongDatePattern = options.LongDatePattern,
            LongTimePattern = options.LongTimePattern,
            CultureInfo = options.CultureInfo
        };
    }

    private void ReadArchive(Stream input)
    {
        using var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
        long totalSize = 0;
        foreach (var entry in archive.Entries)
        {
            var name = Excelize.NormalizeZipPath(entry.FullName);
            if (name.Length == 0 || name.EndsWith('/', StringComparison.Ordinal))
            {
                continue;
            }

            var entryLimit = name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                ? _options.UnzipXMLSizeLimit
                : _options.UnzipSizeLimit;
            var bytes = ReadEntry(entry, entryLimit);
            totalSize = checked(totalSize + bytes.LongLength);
            if (totalSize > _options.UnzipSizeLimit)
            {
                throw Errors.UnzipSizeLimit(_options.UnzipSizeLimit);
            }

            _packageParts[name] = bytes;
        }

        if (!_packageParts.TryGetValue(Constants.WorkbookPath, out var workbookBytes))
        {
            throw Errors.UnsupportedWorkbookFileFormat();
        }

        var stringIndexes = ReadSharedStrings();
        ReadWorkbook(workbookBytes, stringIndexes);
    }

    private static byte[] ReadEntry(ZipArchiveEntry entry, long limit)
    {
        using var source = entry.Open();
        using var output = new MemoryStream();
        var buffer = new byte[81920];
        long total = 0;
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) > 0)
        {
            total = checked(total + read);
            if (total > limit)
            {
                throw Errors.UnzipSizeLimit(limit);
            }

            output.Write(buffer, 0, read);
        }

        return output.ToArray();
    }

    private List<int> ReadSharedStrings()
    {
        var indexes = new List<int>();
        if (!_packageParts.TryGetValue(Constants.SharedStringsPath, out var bytes))
        {
            return indexes;
        }

        var document = XDocument.Load(new MemoryStream(bytes));
        var ns = XNamespace.Get(Constants.SpreadsheetNamespace);
        foreach (var item in document.Root?.Elements(ns + "si") ?? [])
        {
            var value = string.Concat(item.Descendants(ns + "t").Select(text => text.Value));
            // External writers may store identical strings at distinct XML indexes.
            indexes.Add(AddSharedString(value));
        }

        return indexes;
    }

    private void ReadWorkbook(byte[] bytes, List<int> stringIndexes)
    {
        var document = XDocument.Load(new MemoryStream(bytes));
        var ns = XNamespace.Get(Constants.SpreadsheetNamespace);
        var relationshipNs = XNamespace.Get(Constants.RelationshipsNamespace);
        var relationships = ReadWorkbookRelationships();
        var workbook = document.Root ?? throw Errors.UnsupportedWorkbookFileFormat();
        var activeTab = workbook.Element(ns + "bookViews")?.Element(ns + "workbookView")?.Attribute("activeTab")?.Value;
        if (int.TryParse(activeTab, NumberStyles.Integer, CultureInfo.InvariantCulture, out var activeIndex))
        {
            _activeSheetIndex = Math.Max(0, activeIndex);
        }

        foreach (var element in workbook.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
        {
            var name = element.Attribute("name")?.Value ?? "Sheet1";
            var sheetIdText = element.Attribute("sheetId")?.Value;
            _ = int.TryParse(sheetIdText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var sheetId);
            var relationshipId = element.Attribute(relationshipNs + "id")?.Value ?? string.Empty;
            var path = relationships.TryGetValue(relationshipId, out var target)
                ? ResolveWorkbookTarget(target)
                : $"xl/worksheets/sheet{sheetId}.xml";
            var worksheet = new Worksheet(name, sheetId == 0 ? _worksheets.Count + 1 : sheetId);
            if (_packageParts.TryGetValue(path, out var sheetBytes))
            {
                ReadWorksheet(worksheet, sheetBytes, stringIndexes);
            }

            _worksheets.Add(worksheet);
        }

        if (_worksheets.Count == 0)
        {
            throw Errors.UnsupportedWorkbookFileFormat();
        }

        _activeSheetIndex = Math.Min(_activeSheetIndex, _worksheets.Count - 1);
    }

    private Dictionary<string, string> ReadWorkbookRelationships()
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        if (!_packageParts.TryGetValue(Constants.WorkbookRelationshipsPath, out var bytes))
        {
            return result;
        }

        var document = XDocument.Load(new MemoryStream(bytes));
        var ns = XNamespace.Get(Constants.PackageRelationshipsNamespace);
        foreach (var relationship in document.Root?.Elements(ns + "Relationship") ?? [])
        {
            var id = relationship.Attribute("Id")?.Value;
            var target = relationship.Attribute("Target")?.Value;
            if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
            {
                result[id] = target;
            }
        }

        return result;
    }

    private static string ResolveWorkbookTarget(string target)
    {
        if (target.StartsWith('/', StringComparison.Ordinal))
        {
            return Excelize.NormalizeZipPath(target);
        }

        return Excelize.NormalizeZipPath($"xl/{target}");
    }

    private void ReadWorksheet(Worksheet worksheet, byte[] bytes, List<int> stringIndexes)
    {
        var document = XDocument.Load(new MemoryStream(bytes));
        var ns = XNamespace.Get(Constants.SpreadsheetNamespace);
        var dimension = document.Root?.Element(ns + "dimension")?.Attribute("ref")?.Value;
        // 中文说明：缺失 dimension 时保留空值，避免把损坏或精简 XML 伪装成 A1。
        worksheet.Dimension = dimension is null ? string.Empty : NormalizeDimension(dimension);
        foreach (var column in document.Descendants(ns + "cols").Elements(ns + "col"))
        {
            var min = ReadIntAttribute(column, "min", 0);
            var max = ReadIntAttribute(column, "max", min);
            var width = ReadDoubleAttribute(column, "width", Constants.DefaultColumnWidth);
            var visible = !string.Equals(column.Attribute("hidden")?.Value, "1", StringComparison.Ordinal);
            for (var index = Math.Max(Constants.MinColumns, min); index <= Math.Min(Constants.MaxColumns, max); index++)
            {
                worksheet.Columns[index] = new ColumnValue(width, visible);
            }
        }

        int previousRow = 0;
        foreach (var row in document.Descendants(ns + "row"))
        {
            var rowNumber = ReadIntAttribute(row, "r", previousRow + 1);
            bool validRow = rowNumber is >= 1 and <= Constants.TotalRows;
            if (rowNumber > Constants.TotalRows)
            {
                // 中文说明：保留超限行错误，交给行迭代器在已读行结束后报告。
                worksheet.RowError ??= Errors.MaxRows();
            }
            else if (rowNumber < Constants.MinColumns)
            {
                // 中文说明：无效行号同样保留，避免读取阶段静默丢失损坏输入。
                worksheet.RowError ??= Errors.InvalidRowNumber(rowNumber);
            }

            previousRow = validRow ? rowNumber : 0;

            var hasHeight = row.Attribute("ht") is not null;
            var height = ReadDoubleAttribute(row, "ht", Constants.DefaultRowHeight);
            var visible = !string.Equals(row.Attribute("hidden")?.Value, "1", StringComparison.Ordinal);
            if (validRow && (hasHeight || !visible))
            {
                worksheet.Rows[rowNumber] = new RowValue(height, visible);
            }
            int previousColumn = 0;
            foreach (var cell in row.Elements(ns + "c"))
            {
                var reference = cell.Attribute("r")?.Value;
                (int Column, int Row) coordinate;
                if (!string.IsNullOrEmpty(reference))
                {
                    coordinate = Excelize.CellNameToCoordinates(reference);
                }
                else if (validRow && previousColumn < Constants.MaxColumns)
                {
                    coordinate = (previousColumn + 1, rowNumber);
                }
                else
                {
                    continue;
                }

                previousColumn = coordinate.Column;
                var type = cell.Attribute("t")?.Value ?? string.Empty;
                var value = cell.Element(ns + "v")?.Value ?? string.Empty;
                var formula = cell.Element(ns + "f")?.Value;
                var cellValue = type switch
                {
                    "s" when int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) && index >= 0 && index < stringIndexes.Count
                        => new CellValue(CellType.SharedString, stringIndexes[index].ToString(CultureInfo.InvariantCulture), formula),
                    "b" => new CellValue(CellType.Bool, value == "1" ? "1" : "0", formula),
                    "inlineStr" => new CellValue(CellType.InlineString, string.Concat(cell.Descendants(ns + "t").Select(text => text.Value)), formula),
                    "str" => new CellValue(CellType.Formula, value, formula),
                    _ => new CellValue(string.IsNullOrEmpty(value) ? CellType.Unset : CellType.Number, value, formula)
                };
                worksheet.Cells[coordinate] = cellValue;
            }
        }

        foreach (var mergeCell in document.Descendants(ns + "mergeCell"))
        {
            var reference = mergeCell.Attribute("ref")?.Value;
            if (string.IsNullOrEmpty(reference))
            {
                continue;
            }

            if (TryParseMergeRange(reference, out var range))
            {
                worksheet.MergedRanges.Add(range);
            }
        }
    }

    internal static bool TryParseMergeRange(string reference, out MergeRange range)
    {
        var span = reference.AsSpan().Trim();
        var separator = span.IndexOf(':');
        try
        {
            var first = Excelize.CellNameToCoordinates(separator < 0 ? span : span[..separator].TrimEnd());
            var last = separator < 0 ? first : Excelize.CellNameToCoordinates(span[(separator + 1)..].TrimStart());
            Span<int> coordinates = [first.Column, first.Row, last.Column, last.Row];
            Excelize.SortCoordinates(coordinates);
            range = new MergeRange(coordinates[0], coordinates[1], coordinates[2], coordinates[3]);
            return true;
        }
        catch (ExcelizeException)
        {
            range = default;
            return false;
        }
    }

    private static int ReadIntAttribute(XElement element, string name, int fallback)
    {
        return int.TryParse(element.Attribute(name)?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : fallback;
    }

    private static double ReadDoubleAttribute(XElement element, string name, double fallback)
    {
        return double.TryParse(element.Attribute(name)?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : fallback;
    }

    internal sealed class Worksheet
    {
        internal Worksheet(string name, int sheetId)
        {
            Name = name;
            SheetId = sheetId;
        }

        internal string Name { get; set; }
        internal int SheetId { get; }
        // 中文说明：记录 worksheet XML 的 dimension 声明，支持显式清空和重载保持。
        internal string Dimension { get; set; } = "A1";
        internal Dictionary<(int Column, int Row), CellValue> Cells { get; } = [];
        internal Dictionary<int, ColumnValue> Columns { get; } = [];
        internal Dictionary<int, RowValue> Rows { get; } = [];
        // 中文说明：记录工作表 XML 的行级读取错误，保持流式 API 的延迟错误语义。
        internal Exception? RowError { get; set; }
        internal List<MergeRange> MergedRanges { get; } = [];
    }

    internal readonly record struct CellValue(CellType Type, string Value, string? Formula = null);
    internal readonly record struct ColumnValue(double Width, bool Visible);
    internal readonly record struct RowValue(double Height, bool Visible);
    internal readonly record struct MergeRange(int StartColumn, int StartRow, int EndColumn, int EndRow)
    {
        internal string Reference => Excelize.CoordinatesToRangeRef([StartColumn, StartRow, EndColumn, EndRow]);

        internal bool Contains(int column, int row) => column >= StartColumn && column <= EndColumn && row >= StartRow && row <= EndRow;

        internal bool Overlaps(MergeRange other) => StartColumn <= other.EndColumn && EndColumn >= other.StartColumn && StartRow <= other.EndRow && EndRow >= other.StartRow;
    }
}

/// <summary>Static entry points matching the top-level operations in excelize.</summary>
public static partial class Excelize
{
    public static File NewFile(params Options[] options) => File.NewFile(options);

    public static File OpenFile(string filename, params Options[] options) => File.OpenFile(filename, options);

    public static File Open(Stream input, params Options[] options) => File.Open(input, options);
}

/// <summary>Cell value categories used by the workbook model.</summary>
public enum CellType : byte
{
    Unset,
    Bool,
    Date,
    Error,
    Formula,
    InlineString,
    Number,
    SharedString
}
