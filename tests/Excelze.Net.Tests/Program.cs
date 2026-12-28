using System.IO.Compression;
using Excelze.Net;

namespace Excelze.Net.Tests;

internal static class Program
{
    private static int Main()
    {
        try
        {
            CoordinatesRoundTrip();
            ExcelDateRoundTrip();
            WorkbookRoundTrip();
            Console.WriteLine("Excelze.Net tests passed.");
            return 0;
        }
        catch (Exception exception)
        {
            Console.Error.WriteLine(exception);
            return 1;
        }
    }

    private static void CoordinatesRoundTrip()
    {
        Assert.Equal("A1", Excelize.CoordinatesToCellName(1, 1));
        Assert.Equal("$XFD$1048576", Excelize.CoordinatesToCellName(16_384, 1_048_576, true));
        Assert.Equal(26, Excelize.ColumnNameToNumber("Z"));
        Assert.Equal("AK", Excelize.ColumnNumberToName(37));
        var coordinates = Excelize.CellNameToCoordinates("$AK$74");
        Assert.Equal(37, coordinates.Column);
        Assert.Equal(74, coordinates.Row);
    }

    private static void WorkbookRoundTrip()
    {
        var path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"excelze-net-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = Excelize.NewFile())
            {
                Assert.Equal(0, workbook.GetSheetIndex("Sheet1"));
                Assert.Equal(1, workbook.NewSheet("Sheet2"));
                workbook.SetCellValue("Sheet2", "A1", "Hello world.");
                workbook.SetCellValue("Sheet2", "B1", 100);
                workbook.SetCellValue("Sheet2", "C1", true);
                workbook.SetSheetRow("Sheet2", "A2", ["row", 2, false]);
                workbook.SetColWidth("Sheet2", "B", "D", 20);
                workbook.SetColVisible("Sheet2", "C", false);
                workbook.SetRowHeight("Sheet2", 3, 30);
                workbook.SetRowVisible("Sheet2", 3, false);
                workbook.MergeCell("Sheet2", "D4", "E5");
                workbook.SetCellValue("Sheet2", "D4", "Merged");
                workbook.SetActiveSheet(1);
                workbook.SaveAs(path);
            }

            using var reopened = Excelize.OpenFile(path);
            Assert.Equal(["Sheet1", "Sheet2"], reopened.GetSheetList());
            Assert.Equal("Hello world.", reopened.GetCellValue("Sheet2", "A1"));
            Assert.Equal("100", reopened.GetCellValue("Sheet2", "B1"));
            Assert.Equal("TRUE", reopened.GetCellValue("Sheet2", "C1"));
            Assert.Equal(20d, reopened.GetColWidth("Sheet2", "B"));
            Assert.False(reopened.GetColVisible("Sheet2", "C"));
            Assert.Equal(30d, reopened.GetRowHeight("Sheet2", 3));
            Assert.False(reopened.GetRowVisible("Sheet2", 3));
            Assert.Equal("Merged", reopened.GetCellValue("Sheet2", "E5"));
            var merges = reopened.GetMergeCells("Sheet2");
            Assert.Equal(1, merges.Count);
            Assert.Equal("D4:E5", merges[0].Reference);
            Assert.Equal("Merged", merges[0].GetCellValue());
            Assert.Equal(1, reopened.GetActiveSheetIndex());
            var rows = reopened.GetRows("Sheet2");
            Assert.Equal(4, rows.Count);
            Assert.Equal(["row", "2", "FALSE"], rows[1]);
            Assert.Equal(["", "", "", "Merged"], rows[3]);
            var columns = reopened.GetCols("Sheet2");
            Assert.Equal(4, columns.Count);
            Assert.Equal(["Hello world.", "row", "", ""], columns[0]);
            Assert.Equal(["100", "2", "", ""], columns[1]);
            Assert.Equal(["TRUE", "FALSE", "", ""], columns[2]);
            Assert.Equal(["", "", "", "Merged"], columns[3]);

            using var buffer = reopened.WriteToBuffer();
            using var archive = new ZipArchive(buffer, ZipArchiveMode.Read, leaveOpen: false);
            Assert.True(archive.GetEntry("xl/workbook.xml") is not null);
            Assert.True(archive.GetEntry("xl/worksheets/sheet2.xml") is not null);
        }
        finally
        {
            if (System.IO.File.Exists(path))
            {
                System.IO.File.Delete(path);
            }
        }
    }

    private static void ExcelDateRoundTrip()
    {
        Assert.Equal(new DateTime(1900, 1, 1, 0, 0, 0, DateTimeKind.Utc), Excelize.ExcelDateToTime(1));
        Assert.Equal(new DateTime(1900, 2, 28, 0, 0, 0, DateTimeKind.Utc), Excelize.ExcelDateToTime(59));
        Assert.Equal(new DateTime(1900, 2, 28, 0, 0, 0, DateTimeKind.Utc), Excelize.ExcelDateToTime(60));
        Assert.Equal(new DateTime(1900, 3, 1, 0, 0, 0, DateTimeKind.Utc), Excelize.ExcelDateToTime(61));
        Assert.Equal(61d, Excelize.TimeToExcelTime(new DateTime(1900, 3, 1, 0, 0, 0, DateTimeKind.Utc)));
        Assert.Equal(new DateTime(1904, 1, 1, 0, 0, 0, DateTimeKind.Utc), Excelize.ExcelDateToTime(0, true));
    }
}

internal static class Assert
{
    public static void True(bool condition)
    {
        if (!condition)
        {
            throw new InvalidOperationException("Assertion failed: expected true.");
        }
    }

    public static void False(bool condition)
    {
        if (condition)
        {
            throw new InvalidOperationException("Assertion failed: expected false.");
        }
    }

    public static void Equal<T>(T expected, T actual)
    {
        if (expected is System.Collections.IEnumerable expectedEnumerable && actual is System.Collections.IEnumerable actualEnumerable && expected is not string && actual is not string)
        {
            var expectedValues = expectedEnumerable.Cast<object?>().ToArray();
            var actualValues = actualEnumerable.Cast<object?>().ToArray();
            if (!expectedValues.SequenceEqual(actualValues))
            {
                throw new InvalidOperationException($"Assertion failed. Expected [{string.Join(", ", expectedValues)}], actual [{string.Join(", ", actualValues)}].");
            }

            return;
        }

        if (!EqualityComparer<T>.Default.Equals(expected, actual))
        {
            throw new InvalidOperationException($"Assertion failed. Expected {expected}, actual {actual}.");
        }
    }
}
