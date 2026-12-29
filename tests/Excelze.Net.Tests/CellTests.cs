// Port of excelize/cell_test.go at 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Excelze.Net.Tests;

[TestClass]
public sealed class CellTests
{
    private const string Sheet = "Sheet1";

    [TestMethod]
    [DataRow("c2", "A1:AAZ32", true)]
    [DataRow("B9", "A1:B9", true)]
    [DataRow("C2", "C2:C2", true)]
    [DataRow("c2", "A4:AAZ32", false)]
    [DataRow("C4", "D6:A1", false)]
    [DataRow("AEF42", "BZ40:AEF41", false)]
    public void TestCheckCellInRangeRef(string cell, string range, bool expected)
    {
        Assert.AreEqual(expected, File.CheckCellInRangeRef(cell, range));
    }

    [TestMethod]
    public void TestCheckCellInRangeRef_Error()
    {
        Assert.AreEqual("invalid cell name \"A\"",
            Assert.ThrowsExactly<ExcelizeException>(() => File.CheckCellInRangeRef("A1", "A:B")).Message);
        Assert.AreEqual("invalid cell name \"AA0\"",
            Assert.ThrowsExactly<ExcelizeException>(() => File.CheckCellInRangeRef("AA0", "Z0:AB1")).Message);
    }

    [TestMethod]
    [DataRow(123d, -1, 64, "123")]
    [DataRow(123d, 1, 64, "123")]
    [DataRow(123.42, 1, 64, "123.4")]
    [DataRow(123.42, -1, 64, "123.42")]
    [DataRow(1.234567890123, -1, 32, "1.2345679")]
    [DataRow(-1.25e-7, -1, 64, "-0.000000125")]
    [DataRow(1.2345678901234567e20, -1, 64, "123456789012345000000")]
    public void TestSetCellFloat(double value, int precision, int bitSize, string expected)
    {
        using var file = Excelize.NewFile();
        file.SetCellFloat(Sheet, "A1", value, precision, bitSize);
        Assert.AreEqual(expected, file.GetCellValue(Sheet, "A1"));
        using var buffer = file.WriteToBuffer();
        using var reopened = Excelize.Open(buffer);
        Assert.AreEqual(expected, reopened.GetCellValue(Sheet, "A1"));
    }

    [TestMethod]
    public void ExplicitPrecisionRetainsRawZerosOnlyWhenRequested()
    {
        using var file = Excelize.NewFile();
        file.SetCellFloat(Sheet, "A1", 3.5, 3, 64);
        Assert.AreEqual("3.500", file.GetCellValue(Sheet, "A1", new Options { RawCellValue = true }));
        Assert.AreEqual("3.5", file.GetCellValue(Sheet, "A1"));
    }

    [TestMethod]
    public void TestSetCellFloat_Error()
    {
        using var file = Excelize.NewFile();
        Assert.AreEqual("invalid cell name \"A\"",
            Assert.ThrowsExactly<ExcelizeException>(() => file.SetCellFloat(Sheet, "A", 123.42, -1, 64)).Message);
        Assert.AreEqual(Errors.SheetNameInvalid().Message,
            Assert.ThrowsExactly<ExcelizeException>(() => file.SetCellFloat("Sheet:1", "A1", 123.42, -1, 64)).Message);
    }

    [TestMethod]
    public void TestSetCellUint()
    {
        using var file = Excelize.NewFile();
        file.SetCellValue(Sheet, "A1", byte.MaxValue);
        Assert.AreEqual("255", file.GetCellValue(Sheet, "A1"));
        file.SetCellValue(Sheet, "A1", ushort.MaxValue);
        Assert.AreEqual("65535", file.GetCellValue(Sheet, "A1"));
        file.SetCellValue(Sheet, "A1", uint.MaxValue);
        Assert.AreEqual("4294967295", file.GetCellValue(Sheet, "A1"));
        file.SetCellUint(Sheet, "A1", ulong.MaxValue);
        Assert.AreEqual("18446744073709551615", file.GetCellValue(Sheet, "A1"));
        Assert.AreEqual("sheet SheetN does not exist",
            Assert.ThrowsExactly<ErrSheetNotExist>(() => file.SetCellUint("SheetN", "A1", 1)).Message);
        Assert.AreEqual("invalid cell name \"A\"",
            Assert.ThrowsExactly<ExcelizeException>(() => file.SetCellUint(Sheet, "A", 1)).Message);
    }

    [TestMethod]
    public void TestSetCellValuesMultiByte()
    {
        using var file = Excelize.NewFile();
        const int limit = 32767;
        string[] row = [new('一', limit + 1), string.Concat(Enumerable.Repeat("<>", limit / 2)),
            new('>', limit - 1), new('>', limit + 1)];
        file.SetSheetRow(Sheet, "A1", row);
        using var buffer = file.WriteToBuffer();
        using var reopened = Excelize.Open(buffer);
        for (int i = 0; i < row.Length; i++)
        {
            var cell = Excelize.CoordinatesToCellName(i + 1, 1);
            string expected = row[i][..Math.Min(limit, row[i].Length)];
            Assert.AreEqual(expected, file.GetCellValue(Sheet, cell));
            Assert.AreEqual(expected, reopened.GetCellValue(Sheet, cell));
        }
    }

    [TestMethod]
    public void Utf16BoundaryPreservesSurrogatePairsForStringsAndUtf8()
    {
        using var file = Excelize.NewFile();
        string prefix = new('a', 32766);
        file.SetCellStr(Sheet, "A1", prefix + "😀");
        file.SetCellValue(Sheet, "B1", Encoding.UTF8.GetBytes(prefix + "😀"));
        file.SetCellStr(Sheet, "C1", prefix[1..] + "😀!");
        Assert.AreEqual(prefix.Length, file.GetCellValue(Sheet, "A1").Length);
        using var buffer = file.WriteToBuffer();
        using var reopened = Excelize.Open(buffer);
        Assert.AreEqual(prefix, reopened.GetCellValue(Sheet, "A1"));
        Assert.AreEqual(prefix, reopened.GetCellValue(Sheet, "B1"));
        Assert.AreEqual(prefix[1..] + "😀", reopened.GetCellValue(Sheet, "C1"));
    }

    [TestMethod]
    [DataRow(double.NaN, "NaN")]
    [DataRow(double.PositiveInfinity, "+Inf")]
    [DataRow(double.NegativeInfinity, "-Inf")]
    public void TestSetCellValue_NonFinite(double value, string expected)
    {
        using var file = Excelize.NewFile();
        file.SetCellValue(Sheet, "A1", value);
        file.SetCellFloat(Sheet, "B1", value);
        file.SetCellValue(Sheet, "C1", (float)value);
        using var buffer = file.WriteToBuffer();
        using var reopened = Excelize.Open(buffer);
        foreach (string cell in new[] { "A1", "B1", "C1" })
        {
            Assert.AreEqual(expected, file.GetCellValue(Sheet, cell));
            Assert.AreEqual(CellType.SharedString, reopened.GetCellType(Sheet, cell));
            Assert.AreEqual(expected, reopened.GetCellValue(Sheet, cell));
        }
    }

    [TestMethod]
    [DataRow(0.123456789012345678, "0.123456789012345")]
    [DataRow(-1234567890.12345678, "-1234567890.12345")]
    [DataRow(1234567890.1234, "1234567890.1234")]
    [DataRow(1234567890.12345678, "1234567890.12345")]
    [DataRow(123456789012345.67, "123456789012345")]
    [DataRow(1234567890123456d, "1234567890123450")]
    [DataRow(9007199254740993.01, "9007199254740990")]
    public void TestSetCellValue_DecimalPrecisionOverflow(double value, string expected)
    {
        using var file = Excelize.NewFile();
        file.SetCellValue(Sheet, "A1", value);
        Assert.AreEqual(expected, file.GetCellValue(Sheet, "A1"));
        Assert.AreEqual(expected, file.GetCellValue(Sheet, "A1", new Options { RawCellValue = true }));
        using var buffer = file.WriteToBuffer();
        using var reopened = Excelize.Open(buffer);
        Assert.AreEqual(CellType.Number, reopened.GetCellType(Sheet, "A1"));
        Assert.AreEqual(expected, reopened.GetCellValue(Sheet, "A1"));
    }

    [TestMethod]
    public void TestSetCellBool()
    {
        using var file = Excelize.NewFile();
        Assert.AreEqual("invalid cell name \"A\"",
            Assert.ThrowsExactly<ExcelizeException>(() => file.SetCellBool(Sheet, "A", true)).Message);
        Assert.AreEqual(Errors.SheetNameInvalid().Message,
            Assert.ThrowsExactly<ExcelizeException>(() => file.SetCellBool("Sheet:1", "A1", true)).Message);
    }

    [TestMethod]
    public void TestGetCellType()
    {
        using var file = Excelize.NewFile();
        Assert.AreEqual(CellType.Unset, file.GetCellType(Sheet, "A1"));
        file.SetCellValue(Sheet, "A1", "A1");
        Assert.AreEqual(CellType.SharedString, file.GetCellType(Sheet, "A1"));
        Assert.AreEqual("invalid cell name \"A\"",
            Assert.ThrowsExactly<ExcelizeException>(() => file.GetCellType(Sheet, "A")).Message);
        Assert.AreEqual(Errors.SheetNameInvalid().Message,
            Assert.ThrowsExactly<ExcelizeException>(() => file.GetCellType("Sheet:1", "A1")).Message);
    }
}
