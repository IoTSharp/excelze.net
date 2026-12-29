using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Validators;
using BenchmarkDotNet.Toolchains.InProcess;
using BenchmarkDotNet.Toolchains.InProcess.Emit;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Excelze.Net;
using XLiburWorkbook = XLibur.Excel.XLWorkbook;

namespace Excelze.Net.Benchmarks;

/// <summary>
/// All targets create the same worksheet shape and
/// write the same text and numeric values to an in-memory XLSX package.
/// </summary>
[MemoryDiagnoser]
[Config(typeof(Net11InProcessConfig))]
public class WorkbookBenchmarks
{
    public sealed class Net11InProcessConfig : ManualConfig
    {
        public Net11InProcessConfig()
        {
            AddJob(Job.ShortRun
                .WithToolchain(InProcessEmitToolchain.Instance)
                .WithId(".NET 11 in-process"));
            AddValidator(InProcessValidator.DontFailOnError);
        }
    }

    [Params(128, 1024)]
    public int Rows { get; set; }

    [Params(16)]
    public int Columns { get; set; }

    // Only the untimed verification command sets this property.
    internal string? OutputDirectory { get; init; }

    private int Finish(MemoryStream buffer, string name)
    {
        if (OutputDirectory is not null)
        {
            var path = Path.Combine(OutputDirectory, $"{name}-{Rows}x{Columns}.xlsx");
            using var output = System.IO.File.Open(path, FileMode.CreateNew);
            buffer.WriteTo(output);
            Console.WriteLine($"{path} {buffer.Length} bytes");
        }

        return checked((int)buffer.Length);
    }

    [Benchmark(Baseline = true, Description = "Excelze.Net")]
    public int ExcelzeNet_CreateAndWrite()
    {
        using var workbook = Excelize.NewFile();
        WriteValues((row, column, value) => workbook.SetCellValue("Sheet1", Excelize.CoordinatesToCellName(column, row), value));
        using var buffer = workbook.WriteToBuffer();
        return Finish(buffer, "Excelze.Net");
    }

    [Benchmark(Description = "ClosedXML")]
    public int ClosedXml_CreateAndWrite()
    {
        using var workbook = new ClosedXML.Excel.XLWorkbook();
        var worksheet = workbook.Worksheets.Add("Sheet1");
        WriteValues((row, column, value) => worksheet.Cell(row, column).Value = value switch
        {
            string text => text,
            int number => number,
            _ => value.ToString(),
        });
        using var buffer = new MemoryStream();
        workbook.SaveAs(buffer);
        return Finish(buffer, "ClosedXML");
    }

    [Benchmark(Description = "XLibur")]
    public int XLibur_CreateAndWrite()
    {
        using var workbook = new XLiburWorkbook();
        var worksheet = workbook.Worksheets.Add("Sheet1");
        WriteValues((row, column, value) => worksheet.Cell(row, column).Value = value switch
        {
            string text => text,
            int number => number,
            _ => value.ToString(),
        });
        using var buffer = new MemoryStream();
        workbook.SaveAs(buffer);
        return Finish(buffer, "XLibur");
    }

    [Benchmark(Description = "Open XML SDK")]
    public int OpenXmlSdk_CreateAndWrite()
    {
        using var buffer = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(buffer, SpreadsheetDocumentType.Workbook, true))
        {
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new Workbook();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var sheetData = new SheetData();
            worksheetPart.Worksheet = new Worksheet(sheetData);
            var sheets = workbookPart.Workbook.AppendChild(new Sheets());
            sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = 1,
                Name = "Sheet1",
            });

            for (var rowNumber = 1; rowNumber <= Rows; rowNumber++)
            {
                var row = new Row { RowIndex = (uint)rowNumber };
                for (var columnNumber = 1; columnNumber <= Columns; columnNumber++)
                {
                    var cell = new Cell
                    {
                        CellReference = Excelize.CoordinatesToCellName(columnNumber, rowNumber),
                    };
                    if (columnNumber % 4 == 0)
                    {
                        cell.DataType = CellValues.Number;
                        cell.CellValue = new CellValue(rowNumber * columnNumber);
                    }
                    else
                    {
                        cell.DataType = CellValues.InlineString;
                        cell.InlineString = new InlineString(new Text(CellText(rowNumber, columnNumber)));
                    }

                    row.Append(cell);
                }

                sheetData.Append(row);
            }

            workbookPart.Workbook.Save();
            worksheetPart.Worksheet.Save();
        }

        return Finish(buffer, "OpenXmlSdk");
    }

    private void WriteValues(Action<int, int, object> setValue)
    {
        for (var row = 1; row <= Rows; row++)
        {
            for (var column = 1; column <= Columns; column++)
            {
                setValue(row, column, column % 4 == 0 ? row * column : CellText(row, column));
            }
        }
    }

    private static string CellText(int row, int column) => $"R{row}C{column}";
}
