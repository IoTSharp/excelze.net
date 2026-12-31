// 中文说明：本文件迁移上游 worksheet、row 和 column 的基础生命周期测试。
// 重点验证工作表顺序、活动页、稀疏行列、尺寸、可见性以及边界异常。

using System.IO.Compression;
using Excelze.Net;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Excelze.Net.Tests;

/// <summary>验证工作表、行和列在内存模型中的生命周期行为。</summary>
[TestClass]
public sealed class WorksheetLifecycleTests
{
    /// <summary>迁移上游 TestNewSheet，验证新建、重名和删除初始工作表。</summary>
    [TestMethod]
    public void TestNewSheetLifecycle()
    {
        using var file = Excelize.NewFile();

        Assert.AreEqual(1, file.NewSheet("Sheet2"));
        Assert.AreEqual(1, file.NewSheet("sheet2"));
        file.SetActiveSheet(1);
        Assert.AreEqual(1, file.GetActiveSheetIndex());

        Assert.AreEqual(0, file.GetSheetIndex("Sheet1"));
        file.DeleteSheet("Sheet1");
        Assert.AreEqual("Sheet2", file.GetSheetName(file.GetActiveSheetIndex()));
        Assert.AreEqual(0, file.NewSheet("Sheet2"));

        Assert.Throws<ExcelizeException>(() => file.NewSheet(":\\/?*[]"));
    }

    /// <summary>迁移上游 TestDeleteSheet，验证删除活动页前置工作表后的活动页保持不变。</summary>
    [TestMethod]
    public void TestDeleteSheetKeepsActiveWorksheet()
    {
        using var file = Excelize.NewFile();
        var sheet2 = file.NewSheet("Sheet2");
        file.SetActiveSheet(sheet2);
        file.NewSheet("Sheet3");

        file.DeleteSheet("Sheet1");

        Assert.AreEqual("Sheet2", file.GetSheetName(file.GetActiveSheetIndex()));
        file.DeleteSheet("Sheet2");
        Assert.AreEqual("Sheet3", file.GetSheetName(file.GetActiveSheetIndex()));
    }

    /// <summary>迁移上游工作表名称和映射断言，验证顺序、大小写和重复名称规则。</summary>
    [TestMethod]
    public void TestSheetNameAndMapLifecycle()
    {
        using var file = Excelize.NewFile();
        file.NewSheet("Sheet2");

        var sheetMap = file.GetSheetMap();
        Assert.AreEqual("Sheet1", sheetMap[1]);
        Assert.AreEqual("Sheet2", sheetMap[2]);
        Assert.AreEqual(2, sheetMap.Count);
        Assert.AreEqual(string.Empty, file.GetSheetName(-1));
        Assert.AreEqual(string.Empty, file.GetSheetName(2));

        file.SetSheetName("Sheet1", "sheet1");
        Assert.AreEqual("sheet1", file.GetSheetName(0));
        Assert.Throws<ExcelizeException>(() => file.SetSheetName("sheet1", "Sheet2"));
        Assert.Throws<ExcelizeException>(() => file.GetSheetIndex("Sheet:1"));
    }

    /// <summary>迁移上游 TestRowHeight 和 TestRowVisibility 的可独立部分。</summary>
    [TestMethod]
    public void TestRowHeightAndVisibilityLifecycle()
    {
        using var file = Excelize.NewFile();

        Assert.Throws<ExcelizeException>(() => file.SetRowHeight("Sheet1", 0, 20));
        Assert.Throws<ExcelizeException>(() => file.SetRowHeight("Sheet1", 1, 409.6));
        file.SetRowHeight("Sheet1", 1, 111);
        Assert.AreEqual(111d, file.GetRowHeight("Sheet1", 1));
        Assert.AreEqual(15d, file.GetRowHeight("Sheet1", 5));

        file.SetRowVisible("Sheet1", 2, false);
        Assert.IsFalse(file.GetRowVisible("Sheet1", 2));
        file.SetRowVisible("Sheet1", 2, true);
        Assert.IsTrue(file.GetRowVisible("Sheet1", 2));
        Assert.IsTrue(file.GetRowVisible("Sheet1", 25));
        Assert.Throws<ExcelizeException>(() => file.GetRowVisible("Sheet1", 0));
    }

    /// <summary>迁移上游 TestRowsIterator 的稀疏分布断言，保留空行和列顺序。</summary>
    [TestMethod]
    public void TestRowsIteratorPreservesSparseRows()
    {
        using var file = Excelize.NewFile();
        file.SetCellInt("Sheet1", "C1", 1);
        file.SetCellInt("Sheet1", "E1", 2);
        file.SetCellInt("Sheet1", "A3", 3);
        file.SetCellInt("Sheet1", "B3", 4);
        file.SetCellInt("Sheet1", "C3", 5);
        file.SetCellInt("Sheet1", "D3", 6);
        file.SetCellInt("Sheet1", "E3", 7);

        using var rows = file.Rows("Sheet1");
        Assert.IsTrue(rows.Next());
        Assert.AreEqual(1, rows.RowNumber);
        CollectionAssert.AreEqual(new[] { "", "", "1", "", "2" }, rows.Columns().ToArray());
        Assert.IsTrue(rows.Next());
        Assert.AreEqual(3, rows.RowNumber);
        CollectionAssert.AreEqual(new[] { "3", "4", "5", "6", "7" }, rows.Columns().ToArray());
        Assert.IsFalse(rows.Next());
        Assert.AreEqual(0, rows.RowNumber);
        Assert.IsNull(rows.Error);

        var materialized = file.GetRows("Sheet1");
        Assert.AreEqual(3, materialized.Count);
        CollectionAssert.AreEqual(Array.Empty<string>(), materialized[1].ToArray());
    }

    /// <summary>迁移上游 TestColumnsIterator，验证稀疏单元格仍按工作表列顺序展开。</summary>
    [TestMethod]
    public void TestColumnsPreserveSparseDistribution()
    {
        using var file = Excelize.NewFile();
        foreach (var cell in new[] { "C2", "C3", "C4", "D2", "D3", "D4" })
        {
            file.SetCellInt("Sheet1", cell, 1);
        }

        var columns = file.GetCols("Sheet1");
        Assert.AreEqual(4, columns.Count);
        CollectionAssert.AreEqual(new[] { "", "", "", "" }, columns[0].ToArray());
        CollectionAssert.AreEqual(new[] { "", "", "", "" }, columns[1].ToArray());
        CollectionAssert.AreEqual(new[] { "", "1", "1", "1" }, columns[2].ToArray());
        CollectionAssert.AreEqual(new[] { "", "1", "1", "1" }, columns[3].ToArray());
    }

    /// <summary>迁移上游 TestCols，验证列迭代器保留稀疏单元格的行列顺序。</summary>
    [TestMethod]
    public void TestColumnsIteratorPreservesSparseDistribution()
    {
        using var file = Excelize.NewFile();
        foreach (var cell in new[] { "C2", "C3", "C4", "D2", "D3", "D4" })
        {
            file.SetCellInt("Sheet1", cell, 1);
        }

        using var columns = file.Cols("Sheet1");
        Assert.IsTrue(columns.Next());
        CollectionAssert.AreEqual(new[] { "", "", "", "" }, columns.Rows().ToArray());
        Assert.IsTrue(columns.Next());
        CollectionAssert.AreEqual(new[] { "", "", "", "" }, columns.Rows().ToArray());
        Assert.IsTrue(columns.Next());
        CollectionAssert.AreEqual(new[] { "", "1", "1", "1" }, columns.Rows().ToArray());
        Assert.IsTrue(columns.Next());
        CollectionAssert.AreEqual(new[] { "", "1", "1", "1" }, columns.Rows().ToArray());
        Assert.IsFalse(columns.Next());
        Assert.IsNull(columns.Error);
    }

    /// <summary>验证读取超出 Excel 行上限的 XML 时，行迭代器保留错误并在结束时报告。</summary>
    [TestMethod]
    public void TestRowsReportsMaximumRowErrorAfterValidRows()
    {
        using var file = OpenWorksheetXml($"""
            <worksheet xmlns="{Constants.SpreadsheetNamespace}"><sheetData>
                <row r="1"><c r="A1"><v>1</v></c></row>
                <row r="1048577" />
            </sheetData></worksheet>
            """);

        using var rows = file.Rows("Sheet1");
        Assert.IsTrue(rows.Next());
        Assert.AreEqual(1, rows.RowNumber);
        CollectionAssert.AreEqual(new[] { "1" }, rows.Columns().ToArray());
        Assert.IsFalse(rows.Next());
        Assert.AreEqual(Errors.MaxRows().Message, rows.Error?.Message);
        Assert.AreEqual(Errors.MaxRows().Message, Assert.Throws<ExcelizeException>(() => file.GetRows("Sheet1")).Message);
    }

    /// <summary>迁移上游 TestColumnVisibility 和 TestColWidth 的基础列生命周期断言。</summary>
    [TestMethod]
    public void TestColumnVisibilityAndWidthLifecycle()
    {
        using var file = Excelize.NewFile();

        file.SetColWidth("Sheet1", "B", "A", 12);
        Assert.AreEqual(12d, file.GetColWidth("Sheet1", "A"));
        Assert.AreEqual(12d, file.GetColWidth("Sheet1", "B"));
        Assert.AreEqual(8.43d, file.GetColWidth("Sheet1", "C"));

        file.SetColVisible("Sheet1", "F:V", false);
        Assert.IsFalse(file.GetColVisible("Sheet1", "F"));
        Assert.IsFalse(file.GetColVisible("Sheet1", "U"));
        file.SetColVisible("Sheet1", "V:F", true);
        Assert.IsTrue(file.GetColVisible("Sheet1", "F"));
        Assert.IsTrue(file.GetColVisible("Sheet1", "V"));

        Assert.Throws<ExcelizeException>(() => file.SetColVisible("Sheet1", "*", false));
        Assert.Throws<ExcelizeException>(() => file.GetColWidth("SheetN", "A"));
        Assert.Throws<ExcelizeException>(() => file.GetColVisible("Sheet:1", "A"));
    }

    /// <summary>迁移上游 TestSheetDimension，验证维度默认值、清空、边界和非法引用。</summary>
    [TestMethod]
    public void TestSheetDimensionLifecycle()
    {
        using var file = Excelize.NewFile();
        Assert.AreEqual("A1", file.GetSheetDimension("Sheet1"));

        file.SetSheetDimension("Sheet1", string.Empty);
        Assert.AreEqual(string.Empty, file.GetSheetDimension("Sheet1"));

        foreach (var dimension in new[] { "A1", "A1:D5", "A1:XFD1048576", "a1", "A1:d5" })
        {
            file.SetSheetDimension("Sheet1", dimension);
            Assert.AreEqual(dimension.ToUpperInvariant(), file.GetSheetDimension("Sheet1"));
        }

        using var buffer = file.WriteToBuffer();
        using var reopened = Excelize.Open(buffer);
        Assert.AreEqual("A1:D5", reopened.GetSheetDimension("Sheet1"));

        foreach (var invalid in new[] { "A-1", "A1:B-1", "A1:XFD1048577", "123", "A:B", ":B10", "XFE1", "A1048577", "ZZZ", "A1:B3:D5" })
        {
            Assert.Throws<ExcelizeException>(() => file.SetSheetDimension("Sheet1", invalid), invalid);
        }

        Assert.Throws<ErrSheetNotExist>(() => file.GetSheetDimension("SheetN"));
        Assert.Throws<ExcelizeException>(() => file.GetSheetDimension(string.Empty));
    }

    /// <summary>验证行列 API 接受 Excel 最大坐标并拒绝越界坐标。</summary>
    [TestMethod]
    public void TestRowAndColumnBoundaryValidation()
    {
        using var file = Excelize.NewFile();

        file.SetRowHeight("Sheet1", 1_048_576, 20);
        Assert.AreEqual(20d, file.GetRowHeight("Sheet1", 1_048_576));
        Assert.Throws<ExcelizeException>(() => file.SetRowHeight("Sheet1", 1_048_577, 20));
        Assert.Throws<ExcelizeException>(() => file.GetRowVisible("Sheet1", 1_048_577));

        file.SetColWidth("Sheet1", "XFD", "XFD", 12);
        Assert.AreEqual(12d, file.GetColWidth("Sheet1", "XFD"));
        Assert.Throws<ExcelizeException>(() => file.SetColWidth("Sheet1", "XFE", "XFE", 12));
        Assert.Throws<ExcelizeException>(() => file.GetColVisible("Sheet1", "XFE"));
    }

    /// <summary>验证工作表 XML 中的非法行号会保留为延迟迭代错误。</summary>
    [TestMethod]
    public void TestRowsRejectMalformedRowNumberAfterValidRows()
    {
        using var file = OpenWorksheetXml($"""
            <worksheet xmlns="{Constants.SpreadsheetNamespace}"><sheetData>
                <row r="1"><c r="A1"><v>1</v></c></row>
                <row r="0" />
            </sheetData></worksheet>
            """);

        using var rows = file.Rows("Sheet1");
        Assert.IsTrue(rows.Next());
        Assert.AreEqual(1, rows.RowNumber);
        Assert.IsFalse(rows.Next());
        Assert.AreEqual(Errors.InvalidRowNumber(0).Message, rows.Error?.Message);
        Assert.AreEqual(Errors.InvalidRowNumber(0).Message, Assert.Throws<ExcelizeException>(() => file.GetRows("Sheet1")).Message);
    }

    /// <summary>验证工作表 XML 中的非法单元格引用会在打开阶段拒绝。</summary>
    [TestMethod]
    public void TestWorksheetRejectsMalformedCellReference()
    {
        Assert.Throws<ExcelizeException>(() => OpenWorksheetXml($"<worksheet xmlns=\"{Constants.SpreadsheetNamespace}\"><sheetData><row r=\"1\"><c r=\"A\"><v>1</v></c></row></sheetData></worksheet>"));
    }

    private static Excelze.Net.File OpenWorksheetXml(string worksheetXml)
    {
        using var template = Excelize.NewFile();
        using var buffer = template.WriteToBuffer();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            archive.GetEntry("xl/worksheets/sheet1.xml")!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(worksheetXml);
        }

        buffer.Position = 0;
        return Excelize.Open(buffer);
    }
}
