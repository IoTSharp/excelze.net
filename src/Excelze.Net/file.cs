// 中文说明：本文件负责工作簿 XML/ZIP 序列化、保存和关闭生命周期。
// Port of upstream excelize/file.go write and lifecycle operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Excelze.Net;

public sealed partial class File
{
    /// <summary>Overwrites the path previously associated with the workbook.</summary>
    public void Save(params Options[] options)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        if (string.IsNullOrEmpty(Path))
        {
            throw Errors.Save();
        }

        SaveAs(Path, options);
    }

    /// <summary>Saves the workbook to an XLSX-compatible path.</summary>
    public void SaveAs(string name, params Options[] options)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (Excelize.CountUtf16String(name) > Constants.MaxFilePathLength)
        {
            throw Errors.MaxFilePathLength();
        }

        if (!IsSupportedWorkbookExtension(System.IO.Path.GetExtension(name)))
        {
            throw Errors.UnsupportedWorkbookFileFormat();
        }

        Path = name;
        using var stream = System.IO.File.Create(System.IO.Path.GetFullPath(name));
        WriteTo(stream, options);
    }

    /// <summary>Writes the workbook to a stream.</summary>
    public void Write(Stream output, params Options[] options)
    {
        _ = WriteTo(output, options);
    }

    /// <summary>Writes the workbook and returns the number of bytes written.</summary>
    public long WriteTo(Stream output, params Options[] options)
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        ArgumentNullException.ThrowIfNull(output);
        _ = GetOptions(options);
        var buffer = WriteToBuffer();
        buffer.Position = 0;
        buffer.CopyTo(output);
        return buffer.Length;
    }

    /// <summary>Serializes the workbook to a new memory stream positioned at zero.</summary>
    public MemoryStream WriteToBuffer()
    {
        ObjectDisposedException.ThrowIf(_closed, this);
        var parts = BuildParts();
        var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var part in parts.OrderBy(item => item.Key, StringComparer.Ordinal))
            {
                var entry = archive.CreateEntry(part.Key, CompressionLevel.Optimal);
                using var stream = entry.Open();
                stream.Write(part.Value, 0, part.Value.Length);
            }
        }

        buffer.Position = 0;
        return buffer;
    }

    /// <summary>Releases temporary workbook state.</summary>
    public void Close()
    {
        lock (_sync)
        {
            if (_closed)
            {
                return;
            }

            _closed = true;
            _packageParts.Clear();
            _sharedStrings.Clear();
            _sharedStringIndexes.Clear();
            _worksheets.Clear();
        }
    }

    public void Dispose() => Close();

    private Dictionary<string, byte[]> BuildParts()
    {
        lock (_sync)
        {
            var parts = new Dictionary<string, byte[]>(_packageParts, StringComparer.OrdinalIgnoreCase);
            foreach (var name in parts.Keys.Where(IsGeneratedPart).ToArray())
            {
                parts.Remove(name);
            }

            parts[Constants.ContentTypesPath] = CreateContentTypes();
            parts[Constants.RootRelationshipsPath] = CreateRootRelationships();
            parts[Constants.WorkbookPath] = CreateWorkbook();
            parts[Constants.WorkbookRelationshipsPath] = CreateWorkbookRelationships();
            parts[Constants.SharedStringsPath] = CreateSharedStrings();
            parts[Constants.StylesPath] = CreateStyles();
            parts[Constants.ThemePath] = CreateTheme();
            parts[Constants.CorePropertiesPath] = CreateCoreProperties();
            parts[Constants.ExtendedPropertiesPath] = CreateExtendedProperties();

            foreach (var worksheet in _worksheets)
            {
                parts[$"xl/worksheets/sheet{worksheet.SheetId}.xml"] = CreateWorksheet(worksheet);
            }

            return parts;
        }
    }

    private byte[] CreateContentTypes()
    {
        var ns = XNamespace.Get("http://schemas.openxmlformats.org/package/2006/content-types");
        var overrides = new List<XElement>
        {
            Override("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"),
            Override("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"),
            Override("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"),
            Override("/xl/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"),
            Override("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
            Override("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml")
        };
        overrides.AddRange(_worksheets.Select(sheet => Override($"/xl/worksheets/sheet{sheet.SheetId}.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));

        var root = new XElement(ns + "Types",
            new XElement(ns + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(ns + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
            overrides);
        return SerializeXml(new XDocument(root));
    }

    private static XElement Override(string partName, string contentType) =>
        new(XNamespace.Get("http://schemas.openxmlformats.org/package/2006/content-types") + "Override", new XAttribute("PartName", partName), new XAttribute("ContentType", contentType));

    private static byte[] CreateRootRelationships()
    {
        var ns = XNamespace.Get(Constants.PackageRelationshipsNamespace);
        var root = new XElement(ns + "Relationships",
            new XElement(ns + "Relationship", new XAttribute("Id", "rId1"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"), new XAttribute("Target", "xl/workbook.xml")),
            new XElement(ns + "Relationship", new XAttribute("Id", "rId2"), new XAttribute("Type", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"), new XAttribute("Target", "docProps/core.xml")),
            new XElement(ns + "Relationship", new XAttribute("Id", "rId3"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"), new XAttribute("Target", "docProps/app.xml")));
        return SerializeXml(new XDocument(root));
    }

    private byte[] CreateWorkbook()
    {
        var ns = XNamespace.Get(Constants.SpreadsheetNamespace);
        var r = XNamespace.Get(Constants.RelationshipsNamespace);
        var sheets = _worksheets.Select(sheet => new XElement(ns + "sheet",
            new XAttribute("name", sheet.Name),
            new XAttribute("sheetId", sheet.SheetId.ToString(CultureInfo.InvariantCulture)),
            new XAttribute(r + "id", $"rId{sheet.SheetId}")));
        var root = new XElement(ns + "workbook",
            new XAttribute(XNamespace.Xmlns + "r", r),
            new XElement(ns + "bookViews", new XElement(ns + "workbookView", new XAttribute("activeTab", _activeSheetIndex.ToString(CultureInfo.InvariantCulture)))),
            new XElement(ns + "sheets", sheets));
        return SerializeXml(new XDocument(root));
    }

    private byte[] CreateWorkbookRelationships()
    {
        var ns = XNamespace.Get(Constants.PackageRelationshipsNamespace);
        var relationships = _worksheets.Select(sheet => new XElement(ns + "Relationship",
            new XAttribute("Id", $"rId{sheet.SheetId}"),
            new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),
            new XAttribute("Target", $"worksheets/sheet{sheet.SheetId}.xml"))).ToList();
        relationships.Add(new XElement(ns + "Relationship", new XAttribute("Id", "rIdTheme"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"), new XAttribute("Target", "theme/theme1.xml")));
        relationships.Add(new XElement(ns + "Relationship", new XAttribute("Id", "rIdStyles"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"), new XAttribute("Target", "styles.xml")));
        relationships.Add(new XElement(ns + "Relationship", new XAttribute("Id", "rIdSharedStrings"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"), new XAttribute("Target", "sharedStrings.xml")));
        return SerializeXml(new XDocument(new XElement(ns + "Relationships", relationships)));
    }

    private byte[] CreateWorksheet(Worksheet worksheet)
    {
        var ns = XNamespace.Get(Constants.SpreadsheetNamespace);
        var cellsByRow = worksheet.Cells.ToLookup(item => item.Key.Row);
        var rowNumbers = cellsByRow.Select(group => group.Key)
            .Concat(worksheet.Rows.Keys)
            .Distinct()
            .OrderBy(row => row);
        var rows = rowNumbers.Select(rowNumber =>
        {
            var row = new XElement(ns + "row", new XAttribute("r", rowNumber.ToString(CultureInfo.InvariantCulture)));
            if (worksheet.Rows.TryGetValue(rowNumber, out var rowValue))
            {
                if (rowValue.Height != Constants.DefaultRowHeight)
                {
                    row.Add(new XAttribute("ht", rowValue.Height.ToString("G17", CultureInfo.InvariantCulture)));
                    row.Add(new XAttribute("customHeight", "1"));
                }

                if (!rowValue.Visible)
                {
                    row.Add(new XAttribute("hidden", "1"));
                }
            }

            row.Add(cellsByRow[rowNumber]
                .OrderBy(item => item.Key.Column)
                .Select(item => CreateCell(ns, item.Key, item.Value)));
            return row;
        });
        var children = new List<XElement>();
        if (worksheet.Columns.Count > 0)
        {
            children.Add(new XElement(ns + "cols", worksheet.Columns.OrderBy(item => item.Key).Select(item =>
                new XElement(ns + "col",
                    new XAttribute("min", item.Key.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("max", item.Key.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("width", item.Value.Width.ToString("G17", CultureInfo.InvariantCulture)),
                    new XAttribute("customWidth", "1"),
                    item.Value.Visible ? null : new XAttribute("hidden", "1")))));
        }

        if (!string.IsNullOrEmpty(worksheet.Dimension))
        {
            // 中文说明：dimension 放在 sheetData 前，保持工作表 XML 的常见元素顺序。
            children.Add(new XElement(ns + "dimension", new XAttribute("ref", worksheet.Dimension)));
        }

        children.Add(new XElement(ns + "sheetData", rows));
        if (worksheet.MergedRanges.Count > 0)
        {
            children.Add(new XElement(ns + "mergeCells", new XAttribute("count", worksheet.MergedRanges.Count.ToString(CultureInfo.InvariantCulture)), worksheet.MergedRanges.Select(range =>
                new XElement(ns + "mergeCell", new XAttribute("ref", range.Reference)))));
        }

        var root = new XElement(ns + "worksheet", children);
        return SerializeXml(new XDocument(root));
    }

    private static XElement CreateCell(XNamespace ns, (int Column, int Row) coordinate, CellValue cell)
    {
        var reference = Excelize.CoordinatesToCellName(coordinate.Column, coordinate.Row);
        var element = new XElement(ns + "c", new XAttribute("r", reference));
        if (!string.IsNullOrEmpty(cell.Formula))
        {
            element.Add(new XElement(ns + "f", cell.Formula));
        }

        switch (cell.Type)
        {
            case CellType.SharedString:
                element.SetAttributeValue("t", "s");
                element.Add(new XElement(ns + "v", cell.Value));
                break;
            case CellType.Bool:
                element.SetAttributeValue("t", "b");
                element.Add(new XElement(ns + "v", cell.Value));
                break;
            case CellType.InlineString:
                element.SetAttributeValue("t", "inlineStr");
                element.Add(new XElement(ns + "is", new XElement(ns + "t", cell.Value)));
                break;
            case CellType.Unset:
                break;
            default:
                element.Add(new XElement(ns + "v", cell.Value));
                break;
        }

        return element;
    }

    private byte[] CreateSharedStrings()
    {
        var ns = XNamespace.Get(Constants.SpreadsheetNamespace);
        var items = _sharedStrings.Select(value => new XElement(ns + "si", new XElement(ns + "t", value)));
        var root = new XElement(ns + "sst",
            new XAttribute("count", _sharedStrings.Count.ToString(CultureInfo.InvariantCulture)),
            new XAttribute("uniqueCount", _sharedStrings.Count.ToString(CultureInfo.InvariantCulture)),
            items);
        return SerializeXml(new XDocument(root));
    }

    private static byte[] CreateStyles()
    {
        var ns = XNamespace.Get(Constants.SpreadsheetNamespace);
        var root = new XElement(ns + "styleSheet",
            new XElement(ns + "numFmts", new XAttribute("count", "0")),
            new XElement(ns + "fonts", new XAttribute("count", "1"), new XElement(ns + "font", new XElement(ns + "sz", new XAttribute("val", "11")), new XElement(ns + "color", new XAttribute("theme", "1")), new XElement(ns + "name", new XAttribute("val", "Calibri")), new XElement(ns + "family", new XAttribute("val", "2")), new XElement(ns + "scheme", new XAttribute("val", "minor")))),
            new XElement(ns + "fills", new XAttribute("count", "2"), new XElement(ns + "fill", new XElement(ns + "patternFill", new XAttribute("patternType", "none"))), new XElement(ns + "fill", new XElement(ns + "patternFill", new XAttribute("patternType", "gray125")))),
            new XElement(ns + "borders", new XAttribute("count", "1"), new XElement(ns + "border", new XElement(ns + "left"), new XElement(ns + "right"), new XElement(ns + "top"), new XElement(ns + "bottom"), new XElement(ns + "diagonal"))),
            new XElement(ns + "cellStyleXfs", new XAttribute("count", "1"), new XElement(ns + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "0"), new XAttribute("fillId", "0"), new XAttribute("borderId", "0"))),
            new XElement(ns + "cellXfs", new XAttribute("count", "1"), new XElement(ns + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "0"), new XAttribute("fillId", "0"), new XAttribute("borderId", "0"), new XAttribute("xfId", "0"))),
            new XElement(ns + "cellStyles", new XAttribute("count", "1"), new XElement(ns + "cellStyle", new XAttribute("name", "Normal"), new XAttribute("xfId", "0"), new XAttribute("builtinId", "0"))),
            new XElement(ns + "dxfs", new XAttribute("count", "0")),
            new XElement(ns + "tableStyles", new XAttribute("count", "0"), new XAttribute("defaultTableStyle", "TableStyleMedium2"), new XAttribute("defaultPivotStyle", "PivotStyleLight16")));
        return SerializeXml(new XDocument(root));
    }

    private static byte[] CreateTheme()
    {
        const string theme = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office Theme\"><a:themeElements><a:clrScheme name=\"Office\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1><a:dk2><a:srgbClr val=\"1F497D\"/></a:dk2><a:lt2><a:srgbClr val=\"EEECE1\"/></a:lt2><a:accent1><a:srgbClr val=\"4F81BD\"/></a:accent1><a:accent2><a:srgbClr val=\"C0504D\"/></a:accent2><a:accent3><a:srgbClr val=\"9BBB59\"/></a:accent3><a:accent4><a:srgbClr val=\"8064A2\"/></a:accent4><a:accent5><a:srgbClr val=\"4BACC6\"/></a:accent5><a:accent6><a:srgbClr val=\"F79646\"/></a:accent6><a:hlink><a:srgbClr val=\"0000FF\"/></a:hlink><a:folHlink><a:srgbClr val=\"800080\"/></a:folHlink></a:clrScheme><a:fontScheme name=\"Office\"><a:majorFont><a:latin typeface=\"Calibri Light\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/></a:minorFont></a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>";
        return Encoding.UTF8.GetBytes(theme);
    }

    private static byte[] CreateCoreProperties()
    {
        var ns = XNamespace.Get("http://schemas.openxmlformats.org/package/2006/metadata/core-properties");
        var dc = XNamespace.Get("http://purl.org/dc/elements/1.1/");
        var dcterms = XNamespace.Get("http://purl.org/dc/terms/");
        var dcmitype = XNamespace.Get("http://purl.org/dc/dcmitype/");
        var xsi = XNamespace.Get("http://www.w3.org/2001/XMLSchema-instance");
        var root = new XElement(ns + "coreProperties",
            new XAttribute(XNamespace.Xmlns + "dc", dc),
            new XAttribute(XNamespace.Xmlns + "dcterms", dcterms),
            new XAttribute(XNamespace.Xmlns + "dcmitype", dcmitype),
            new XAttribute(XNamespace.Xmlns + "xsi", xsi),
            new XElement(dc + "creator", "Excelze.Net"),
            new XElement(dcterms + "created", DateTimeOffset.UtcNow.ToString("O", CultureInfo.InvariantCulture), new XAttribute(xsi + "type", "dcterms:W3CDTF")));
        return SerializeXml(new XDocument(root));
    }

    private byte[] CreateExtendedProperties()
    {
        var ns = XNamespace.Get("http://schemas.openxmlformats.org/officeDocument/2006/extended-properties");
        var vt = XNamespace.Get("http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes");
        var root = new XElement(ns + "Properties",
            new XAttribute(XNamespace.Xmlns + "vt", vt),
            new XElement(ns + "Application", "Excelze.Net"),
            new XElement(ns + "DocSecurity", "0"),
            new XElement(ns + "ScaleCrop", "false"),
            new XElement(ns + "HeadingPairs", new XElement(vt + "vector", new XAttribute("size", "2"), new XAttribute("baseType", "variant"), new XElement(vt + "variant", new XElement(vt + "lpstr", "Worksheets")), new XElement(vt + "variant", new XElement(vt + "i4", _worksheets.Count)))),
            new XElement(ns + "TitlesOfParts", new XElement(vt + "vector", new XAttribute("size", _worksheets.Count), new XAttribute("baseType", "lpstr"), _worksheets.Select(sheet => new XElement(vt + "lpstr", sheet.Name)))));
        return SerializeXml(new XDocument(root));
    }

    private static byte[] SerializeXml(XDocument document)
    {
        using var stream = new MemoryStream();
        using (var writer = System.Xml.XmlWriter.Create(stream, new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false), OmitXmlDeclaration = false, Indent = false }))
        {
            document.Save(writer);
        }

        return stream.ToArray();
    }

    private static bool IsSupportedWorkbookExtension(string extension) => extension.ToLowerInvariant() is ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlam";

    private static bool IsGeneratedPart(string name)
    {
        if (name.Equals(Constants.ContentTypesPath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.RootRelationshipsPath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.WorkbookPath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.WorkbookRelationshipsPath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.SharedStringsPath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.StylesPath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.ThemePath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.CorePropertiesPath, StringComparison.OrdinalIgnoreCase)
            || name.Equals(Constants.ExtendedPropertiesPath, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        return name.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase)
            && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
    }
}
