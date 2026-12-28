// Port of upstream excelize/lib.go constants.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

namespace Excelze.Net;

internal static class Constants
{
    internal const int MinColumns = 1;
    internal const int MaxColumns = 16_384;
    internal const int TotalRows = 1_048_576;
    internal const int TotalCellChars = 32_767;
    internal const int MaxSheetNameLength = 31;
    internal const double DefaultColumnWidth = 8.43;
    internal const double MaxColumnWidth = 255;
    internal const double DefaultRowHeight = 15;
    internal const double MaxRowHeight = 409.5;
    internal const int MaxFilePathLength = 207;
    internal const long UnzipSizeLimit = 16L * 1024 * 1024 * 1024;
    internal const long StreamChunkSize = 16L * 1024 * 1024;

    internal const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal const string PackageRelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    internal const string ContentTypesPath = "[Content_Types].xml";
    internal const string RootRelationshipsPath = "_rels/.rels";
    internal const string WorkbookPath = "xl/workbook.xml";
    internal const string WorkbookRelationshipsPath = "xl/_rels/workbook.xml.rels";
    internal const string SharedStringsPath = "xl/sharedStrings.xml";
    internal const string StylesPath = "xl/styles.xml";
    internal const string ThemePath = "xl/theme/theme1.xml";
    internal const string CorePropertiesPath = "docProps/core.xml";
    internal const string ExtendedPropertiesPath = "docProps/app.xml";
}
