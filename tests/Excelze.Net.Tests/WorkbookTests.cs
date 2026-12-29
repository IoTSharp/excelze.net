using System.IO.Compression;
using Excelze.Net;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Excelze.Net.Tests;

[TestClass]
public sealed class WorkbookTests
{
    [TestMethod]
    public void WorkbookRoundTrip()
    {
        var path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"excelze-net-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = Excelize.NewFile())
            {
                Assert.AreEqual(0, workbook.GetSheetIndex("Sheet1"));
                Assert.AreEqual(1, workbook.NewSheet("Sheet2"));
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
            CollectionAssert.AreEqual(new[] { "Sheet1", "Sheet2" }, reopened.GetSheetList().ToArray());
            Assert.AreEqual("Hello world.", reopened.GetCellValue("Sheet2", "A1"));
            Assert.AreEqual("100", reopened.GetCellValue("Sheet2", "B1"));
            Assert.AreEqual("TRUE", reopened.GetCellValue("Sheet2", "C1"));
            Assert.AreEqual(20d, reopened.GetColWidth("Sheet2", "B"));
            Assert.IsFalse(reopened.GetColVisible("Sheet2", "C"));
            Assert.AreEqual(30d, reopened.GetRowHeight("Sheet2", 3));
            Assert.IsFalse(reopened.GetRowVisible("Sheet2", 3));
            Assert.AreEqual("Merged", reopened.GetCellValue("Sheet2", "E5"));

            var merges = reopened.GetMergeCells("Sheet2");
            Assert.AreEqual(1, merges.Count);
            Assert.AreEqual("D4:E5", merges[0].Reference);
            Assert.AreEqual("Merged", merges[0].GetCellValue());
            Assert.AreEqual(1, reopened.GetActiveSheetIndex());

            var rows = reopened.GetRows("Sheet2");
            Assert.AreEqual(4, rows.Count);
            CollectionAssert.AreEqual(new[] { "row", "2", "FALSE" }, rows[1].ToArray());
            CollectionAssert.AreEqual(new[] { "", "", "", "Merged" }, rows[3].ToArray());

            var columns = reopened.GetCols("Sheet2");
            Assert.AreEqual(4, columns.Count);
            CollectionAssert.AreEqual(new[] { "Hello world.", "row", "", "" }, columns[0].ToArray());
            CollectionAssert.AreEqual(new[] { "100", "2", "", "" }, columns[1].ToArray());
            CollectionAssert.AreEqual(new[] { "TRUE", "FALSE", "", "" }, columns[2].ToArray());
            CollectionAssert.AreEqual(new[] { "", "", "", "Merged" }, columns[3].ToArray());

            using var buffer = reopened.WriteToBuffer();
            using var archive = new ZipArchive(buffer, ZipArchiveMode.Read, leaveOpen: false);
            Assert.IsNotNull(archive.GetEntry("xl/workbook.xml"));
            Assert.IsNotNull(archive.GetEntry("xl/worksheets/sheet2.xml"));
        }
        finally
        {
            if (System.IO.File.Exists(path))
            {
                System.IO.File.Delete(path);
            }
        }
    }
}
