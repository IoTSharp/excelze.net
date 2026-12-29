using System.Globalization;
using Excelze.Net;

// Independent of MSTest and BenchmarkDotNet so the very same checks can run under Native AOT.
using (var workbook = Excelize.NewFile())
{
    workbook.SetSheetRow("Sheet1", "A1", ["一😀", 42, true, double.PositiveInfinity, 1234567890123456d]);
    workbook.MergeCell("Sheet1", "B3", "A2");
    workbook.SetCellStr("Sheet1", "A2", "merged");
    using var buffer = workbook.WriteToBuffer();
    using var reopened = Excelize.Open(buffer);
    if (!reopened.GetRows("Sheet1")[0].SequenceEqual(["一😀", "42", "TRUE", "+Inf", "1234567890123450"]) ||
        reopened.GetCellValue("Sheet1", "B3") != "merged" ||
        Excelize.CellNameToCoordinates("$XFD$1048576".AsSpan()) != (16384, 1048576))
    {
        throw new InvalidDataException("Workbook round trip failed.");
    }
    Console.WriteLine("Workbook round trip passed.");
}

if (args.Length == 0)
{
    return;
}

if (args.Length is not (1 or 2))
{
    throw new ArgumentException("Usage: Excelze.Net.Interop [workbook-directory [upstream-test-directory]]");
}

string[] implementations = ["Excelze.Net", "ClosedXML", "XLibur", "OpenXmlSdk"];
if (args.Length == 2)
{
    // excelize/cell_test.go TestOverflowNumericCell at 1449cf6548318e30cb4f1ae280ab5bd1332cbc80
    using var fixture = Excelize.OpenFile(Path.Combine(args[1], "OverflowNumericCell.xlsx"));
    if (fixture.GetCellValue("Sheet1", "A1") != "8595602512225")
    {
        throw new InvalidDataException("TestOverflowNumericCell failed.");
    }

    implementations = [.. implementations, "Excelize-Go"];
}

foreach (int rows in new[] { 128, 1024 })
{
    foreach (var name in implementations)
    {
        var path = Path.Combine(args[0], $"{name}-{rows}x16.xlsx");
        using var workbook = Excelize.OpenFile(path);
        if (!workbook.GetSheetList().SequenceEqual(["Sheet1"]))
        {
            throw new InvalidDataException($"{path} must contain only Sheet1.");
        }

        var data = workbook.GetRows("Sheet1");
        if (data.Count != rows || data.Any(row => row.Count != 16))
        {
            throw new InvalidDataException($"Unexpected dimensions in {path}.");
        }

        for (int row = 1; row <= rows; row++)
        {
            for (int col = 1; col <= 16; col++)
            {
                var address = Excelize.CoordinatesToCellName(col, row);
                var type = workbook.GetCellType("Sheet1", address);
                bool numeric = col % 4 == 0;
                var expected = numeric ? (row * col).ToString(CultureInfo.InvariantCulture) : $"R{row}C{col}";
                bool correctType = numeric ? type == CellType.Number : type is CellType.SharedString or CellType.InlineString;
                if (!correctType || data[row - 1][col - 1] != expected)
                {
                    throw new InvalidDataException($"{path} {address} expected {expected}, got {data[row - 1][col - 1]} ({type}).");
                }
            }
        }

        Console.WriteLine($"Verified {path} ({new FileInfo(path).Length} bytes).");
    }
}
