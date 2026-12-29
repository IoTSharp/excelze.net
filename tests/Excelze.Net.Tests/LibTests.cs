// 中文说明：验证上游 lib.go 的坐标、单元格引用和 UTF-16 边界行为。
// Port of the first coordinate and cell-reference cases from upstream
// excelize/lib_test.go at commit 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using Excelze.Net;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Excelze.Net.Tests;

[TestClass]
public sealed class LibTests
{
    private static readonly (string Name, int Number)[] ValidColumns =
    [
        ("A", 1),
        ("Z", 26),
        ("AA", 27),
        ("AK", 37),
        ("ak", 37),
        ("Ak", 37),
        ("aK", 37),
        ("AZ", 52),
        ("ZZ", 702),
        ("AAA", 703),
    ];

    private static readonly (string Name, int Number)[] InvalidColumns =
    [
        ("", -1),
        (" ", -1),
        ("_", -1),
        ("__", -1),
        ("-1", -1),
        ("0", -1),
        (" A", -1),
        ("A ", -1),
        ("A1", -1),
        ("1A", -1),
        (" a", -1),
        ("a ", -1),
        ("a1", -1),
        ("1a", -1),
        (" _", -1),
        ("_ ", -1),
        ("_1", -1),
        ("1_", -1),
        ("CRPXNLSKVLJFHH", -1),
    ];

    private static readonly string[] InvalidCells =
    ["", "A", "AA", " A", "A ", "1A", "A1A", "A1 ", " A1", "1A1", "a-1", "A-1"];

    private static readonly int[] InvalidIndexes = [-100, -2, -1, 0];

    [TestMethod]
    public void TestColumnNameToNumber_OK()
    {
        foreach (var column in ValidColumns)
        {
            var actual = Excelize.ColumnNameToNumber(column.Name);
            Assert.AreEqual(column.Number, actual, $"Column {column.Name}");
        }
    }

    [TestMethod]
    public void TestColumnNameToNumber_Error()
    {
        foreach (var column in InvalidColumns)
        {
            Assert.Throws<ExcelizeException>(() => Excelize.ColumnNameToNumber(column.Name), $"Column {column.Name}");
        }

        var exception = Assert.Throws<ExcelizeException>(() => Excelize.ColumnNameToNumber("XFE"));
        StringAssert.Contains(exception.Message, "column number");
    }

    [TestMethod]
    public void TestColumnNumberToName_OK()
    {
        foreach (var column in ValidColumns)
        {
            var actual = Excelize.ColumnNumberToName(column.Number);
            Assert.AreEqual(column.Name.ToUpperInvariant(), actual, $"Column {column.Name}");
        }
    }

    [TestMethod]
    public void TestColumnNumberToName_Error()
    {
        foreach (var number in new[] { -1, 0, 16_385 })
        {
            Assert.Throws<ExcelizeException>(() => Excelize.ColumnNumberToName(number));
        }
    }

    [TestMethod]
    public void TestSplitCellName_OK()
    {
        for (var index = 0; index < ValidColumns.Length; index++)
        {
            var column = ValidColumns[index];
            var row = index + 1;
            var actual = Excelize.SplitCellName($"{column.Name}{row}");
            Assert.AreEqual(column.Name, actual.Column, $"Cell {column.Name}{row}");
            Assert.AreEqual(row, actual.Row, $"Cell {column.Name}{row}");
        }
    }

    [TestMethod]
    public void TestSplitCellName_Error()
    {
        foreach (var cell in InvalidCells)
        {
            Assert.Throws<ExcelizeException>(() => Excelize.SplitCellName(cell), $"Cell {cell}");
        }
    }

    [TestMethod]
    public void TestCellNameToCoordinates_OK()
    {
        for (var index = 0; index < ValidColumns.Length; index++)
        {
            var column = ValidColumns[index];
            var row = index + 1;
            var actual = Excelize.CellNameToCoordinates($"{column.Name}{row}");
            Assert.AreEqual(column.Number, actual.Column, $"Cell {column.Name}{row}");
            Assert.AreEqual(row, actual.Row, $"Cell {column.Name}{row}");
        }
    }

    [TestMethod]
    public void TestCellNameToCoordinates_Error()
    {
        foreach (var cell in InvalidCells)
        {
            Assert.Throws<ExcelizeException>(() => Excelize.CellNameToCoordinates(cell), $"Cell {cell}");
        }

        var exception = Assert.Throws<ExcelizeException>(() => Excelize.CellNameToCoordinates("A1048577"));
        StringAssert.Contains(exception.Message, "row number exceeds maximum limit");
    }

    [TestMethod]
    public void TestJoinCellName_OK()
    {
        for (var index = 0; index < ValidColumns.Length; index++)
        {
            var column = ValidColumns[index];
            var row = index + 1;
            Assert.AreEqual($"{column.Name.ToUpperInvariant()}{row}", Excelize.JoinCellName(column.Name, row));
        }
    }

    [TestMethod]
    public void TestJoinCellName_Error()
    {
        foreach (var column in InvalidColumns)
        {
            Assert.Throws<ExcelizeException>(() => Excelize.JoinCellName(column.Name, 1));
            foreach (var row in InvalidIndexes)
            {
                Assert.Throws<ExcelizeException>(() => Excelize.JoinCellName("A", row));
                Assert.Throws<ExcelizeException>(() => Excelize.JoinCellName(column.Name, row));
            }
        }
    }

    [TestMethod]
    public void TestCoordinatesToCellName_OK()
    {
        for (var index = 0; index < ValidColumns.Length; index++)
        {
            var column = ValidColumns[index];
            var row = index + 1;
            var actual = Excelize.CoordinatesToCellName(column.Number, row);
            Assert.AreEqual($"{column.Name.ToUpperInvariant()}{row}", actual);
        }

        Assert.AreEqual("$XFD$1048576", Excelize.CoordinatesToCellName(16_384, 1_048_576, true));
    }

    [TestMethod]
    public void TestCoordinatesToCellName_Error()
    {
        foreach (var column in InvalidIndexes)
        {
            Assert.Throws<ExcelizeException>(() => Excelize.CoordinatesToCellName(column, 1));
            foreach (var row in InvalidIndexes)
            {
                Assert.Throws<ExcelizeException>(() => Excelize.CoordinatesToCellName(1, row));
                Assert.Throws<ExcelizeException>(() => Excelize.CoordinatesToCellName(column, row));
            }
        }
    }

    [TestMethod]
    public void TestCoordinatesToRangeRef()
    {
        Assert.AreEqual(Errors.Coordinates().Message,
            Assert.ThrowsExactly<ExcelizeException>(() => Excelize.CoordinatesToRangeRef([])).Message);
        foreach (int[] coordinates in new int[][] { [1, -1, 1, 1], [1, 1, 1, -1] })
        {
            Assert.AreEqual("invalid cell reference [1, -1]",
                Assert.ThrowsExactly<ExcelizeException>(() => Excelize.CoordinatesToRangeRef(coordinates)).Message);
        }

        Assert.AreEqual("A1:A1", Excelize.CoordinatesToRangeRef([1, 1, 1, 1]));
        Assert.AreEqual("$A$1:$XFD$1048576", Excelize.CoordinatesToRangeRef([1, 1, 16384, 1048576], true));
    }

    [TestMethod]
    public void TestSortCoordinates()
    {
        Assert.AreEqual(Errors.Coordinates().Message,
            Assert.ThrowsExactly<ExcelizeException>(() => Excelize.SortCoordinates(new int[3])).Message);
        Span<int> coordinates = [4, 6, 1, 2];
        Excelize.SortCoordinates(coordinates);
        Assert.IsTrue(coordinates.SequenceEqual([1, 2, 4, 6]));
    }

    [TestMethod]
    [DataRow("ABC", 3, "ABC")]
    [DataRow("A😀B", 4, "A😀B")]
    [DataRow("ABCDE", 3, "ABC")]
    [DataRow("A😀B", 3, "A😀")]
    [DataRow("A😀B", 2, "A")]
    [DataRow("😀B", 1, "")]
    [DataRow("😀B", 2, "😀")]
    [DataRow("😀B", 3, "😀B")]
    [DataRow("😀😀B", 2, "😀")]
    [DataRow("😀😀B", 3, "😀")]
    [DataRow("😀😀B", 4, "😀😀")]
    public void TestTruncateUTF16Units(string input, int max, string expected)
    {
        string actual = Excelize.TruncateUtf16Units(input, max);
        Assert.AreEqual(expected, actual);
        Assert.IsTrue(Excelize.CountUtf16String(actual) <= max);
    }

    [TestMethod]
    public void CoordinateSpanOverloadsPreserveResults()
    {
        ReadOnlySpan<char> column = "AK";
        ReadOnlySpan<char> cell = "AK74";

        Assert.AreEqual(37, Excelize.ColumnNameToNumber(column));
        var coordinates = Excelize.CellNameToCoordinates(cell);
        Assert.AreEqual(37, coordinates.Column);
        Assert.AreEqual(74, coordinates.Row);
    }
}
