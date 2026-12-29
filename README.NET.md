# Excelze.Net

Excelze.Net is the C# and .NET 11 Native AOT port of the upstream `excelize` spreadsheet library.

The port follows the upstream source file order. Each completed C# file names its upstream Go source path and the pinned upstream commit in a header. The Go comparison driver is confined to the benchmark suite.

## Current baseline

- Target framework `net11.0`
- Native AOT and trimming analyzers enabled through `IsAotCompatible`
- No third-party runtime dependencies
- Core workbook creation, worksheet management, cell values, row and column reading, row and column dimensions, merged cells, XLSX ZIP/XML writing, and reopening are implemented
- Upstream reference commit `1449cf6548318e30cb4f1ae280ab5bd1332cbc80`

The first milestone intentionally covers the basic workbook path. Advanced Excelize areas such as charts, drawings, styles, formulas, streaming readers, encryption, pivot tables, macros, and the complete XML model remain in the porting queue.

## Build and run the cross-platform tests

```powershell
dotnet test .\Excelze.Net.slnx -c Release
```

The test project uses MSTest and targets `net11.0`. It covers coordinates,
dates, numeric and text cells, sparse XML and workbook round trips.
The [roadmap](https://github.com/IoTSharp/excelze.net/blob/main/docs/roadmap.md)
tracks the remaining upstream cases.

## Run performance comparisons

```powershell
dotnet run --project .\benchmarks\Excelze.Net.Benchmarks\Excelze.Net.Benchmarks.csproj -c Release -- --filter '*WorkbookBenchmarks*'
```

The benchmark project uses BenchmarkDotNet and currently compares Excelze.Net,
ClosedXML, XLibur, and the Open XML SDK under one deterministic workbook-write
workload. CI includes the pinned Go Excelize benchmark and verifies the
outputs with both readers. See the [benchmark contract](https://github.com/IoTSharp/excelze.net/blob/main/docs/performance-baseline.md).

To perform a Native AOT publish for the smoke-test executable, supply a runtime identifier appropriate for the host.

```powershell
dotnet publish .\tests\Excelze.Net.Interop -c Release -r win-x64 -p:PublishAot=true
.\tests\Excelze.Net.Interop\bin\Release\net11.0\win-x64\publish\Excelze.Net.Interop.exe
```

The repository name requested for the IoTSharp organization is `excelze.net`. The local assembly and namespace use the same `Excelze.Net` identity.
