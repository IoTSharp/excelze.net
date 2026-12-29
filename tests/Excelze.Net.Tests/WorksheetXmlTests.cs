// Adapted from excelize/cell_test.go TestGetCellValue and TestSetCellValue
// at 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.
using System.IO.Compression;
using System.Xml.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Excelze.Net.Tests;

[TestClass]
public sealed class WorksheetXmlTests
{
    private const string Sheet = "Sheet1";

    private static File OpenRows(string xml, string? shared = null)
    {
        using var template = Excelize.NewFile();
        using var buffer = template.WriteToBuffer();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            static void Replace(ZipArchive archive, string part, string xml)
            {
                archive.GetEntry(part)!.Delete();
                using var writer = new StreamWriter(archive.CreateEntry(part).Open());
                writer.Write(xml);
            }

            Replace(archive, "xl/worksheets/sheet1.xml",
                $"<worksheet xmlns=\"{Constants.SpreadsheetNamespace}\"><sheetData>{xml}</sheetData></worksheet>");
            if (shared != null)
            {
                Replace(archive, "xl/sharedStrings.xml",
                    $"<sst xmlns=\"{Constants.SpreadsheetNamespace}\" count=\"3\" uniqueCount=\"2\">{shared}</sst>");
            }
        }

        buffer.Position = 0;
        return Excelize.Open(buffer);
    }

    [TestMethod]
    public void TestGetCellValue_ImplicitRowAndCellReferences()
    {
        using var file = OpenRows("""
            <row r="3"><c t="inlineStr"><is><t>A3</t></is></c></row>
            <row><c t="inlineStr"><is><t>A4</t></is></c><c t="inlineStr"><is><t>B4</t></is></c></row>
            <row r="7"><c t="inlineStr"><is><t>A7</t></is></c><c t="inlineStr"><is><t>B7</t></is></c></row>
            <row><c t="inlineStr"><is><t>A8</t></is></c><c t="inlineStr"><is><t>B8</t></is></c></row>
            """);
        var rows = file.GetRows(Sheet);
        Assert.AreEqual(8, rows.Count);
        string[][] expected = [[], [], ["A3"], ["A4", "B4"], [], [], ["A7", "B7"], ["A8", "B8"]];
        for (int i = 0; i < expected.Length; i++)
        {
            CollectionAssert.AreEqual(expected[i], rows[i].ToArray());
            foreach (string cell in expected[i])
            {
                Assert.AreEqual(cell, file.GetCellValue(Sheet, cell));
            }
        }

        var cols = file.GetCols(Sheet);
        Assert.AreEqual(2, cols.Count);
        CollectionAssert.AreEqual(new[] { "", "", "A3", "A4", "", "", "A7", "A8" }, cols[0].ToArray());
        CollectionAssert.AreEqual(new[] { "", "", "", "B4", "", "", "B7", "B8" }, cols[1].ToArray());
    }

    [TestMethod]
    [DataRow(1)]
    [DataRow(2)]
    public void TestGetCellValue_RepeatedRowIndex(int rowNumber)
    {
        using var file = OpenRows($"""
            <row r="{rowNumber}"><c r="A{rowNumber}" t="inlineStr"><is><t>A{rowNumber}</t></is></c></row>
            <row r="{rowNumber}"><c r="B{rowNumber}" t="inlineStr"><is><t>B{rowNumber}</t></is></c></row>
            """);
        var rows = file.GetRows(Sheet);
        Assert.AreEqual(rowNumber, rows.Count);
        CollectionAssert.AreEqual(new[] { $"A{rowNumber}", $"B{rowNumber}" }, rows[^1].ToArray());
    }

    [TestMethod]
    public void ImplicitCellsFollowExplicitColumnsAndEmptyRows()
    {
        using var file = OpenRows("""
            <row><c r="C1"><v>42</v></c><c><v>43</v></c></row><row/><row><c><v>44</v></c></row>
            """);
        Assert.AreEqual("43", file.GetCellValue(Sheet, "D1"));
        Assert.AreEqual("44", file.GetCellValue(Sheet, "A3"));
    }

    [TestMethod]
    public void TestSetCellValue_DuplicateSharedStringsKeepTheirIndexes()
    {
        using var file = OpenRows("""
            <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
            """, "<si><t>a</t></si><si><t>a</t></si><si><t>c</t></si>");
        Assert.AreEqual("a", file.GetCellValue(Sheet, "B1"));
        Assert.AreEqual("c", file.GetCellValue(Sheet, "C1"));
        file.SetCellStr(Sheet, "A1", "b");
        file.SetCellStr(Sheet, "D1", "b");
        using var buffer = file.WriteToBuffer();
        using var reopened = Excelize.Open(buffer);
        CollectionAssert.AreEqual(new[] { "b", "a", "c", "b" }, reopened.GetRows(Sheet)[0].ToArray());
    }

    [TestMethod]
    public void SparseWriteOrdersCellsAndPreservesDimensionOnlyRows()
    {
        using var file = Excelize.NewFile();
        file.SetCellInt(Sheet, "Z80", 80);
        file.SetCellInt(Sheet, "C4", 3);
        file.SetCellInt(Sheet, "B4", 2);
        file.SetRowHeight(Sheet, 6, 33);
        file.SetRowVisible(Sheet, 4, false);
        using var buffer = file.WriteToBuffer();
        using var zip = new ZipArchive(buffer, ZipArchiveMode.Read, leaveOpen: true);
        using var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var doc = XDocument.Load(stream);
        XNamespace ns = Constants.SpreadsheetNamespace;
        CollectionAssert.AreEqual(new[] { "4", "6", "80" },
            doc.Descendants(ns + "row").Select(r => (string?)r.Attribute("r")).ToArray());
        CollectionAssert.AreEqual(new[] { "B4", "C4", "Z80" },
            doc.Descendants(ns + "c").Select(c => (string?)c.Attribute("r")).ToArray());
        buffer.Position = 0;
        using var reopened = Excelize.Open(buffer);
        Assert.AreEqual(33d, reopened.GetRowHeight(Sheet, 6));
        Assert.IsFalse(reopened.GetRowVisible(Sheet, 4));
    }
}
