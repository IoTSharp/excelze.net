# Excelze.Net

<!-- 中文说明：本文件是项目对外入口，概述当前能力、运行方式和验证入口。 -->

Excelze.Net is a C# and .NET 11 Native AOT port of the upstream `excelize` spreadsheet library. The repository name requested for the IoTSharp organization is `excelze.net`.

## Porting approach

The port follows the upstream source file order. Each completed C# file records its upstream source path and pinned commit in the file header. This repository contains the C# implementation, tests, configuration, and project documentation.

The upstream reference is `https://github.com/qax-os/excelize` at commit `1449cf6548318e30cb4f1ae280ab5bd1332cbc80`. The detailed port map is available in [docs/porting-status.md](docs/porting-status.md).

## Current implementation

- .NET SDK 11.0.101 with target framework `net11.0`
- Native AOT and trimming analysis through `IsAotCompatible`
- No third-party runtime dependencies
- Workbook creation and reopening
- Worksheet lifecycle and active-sheet selection
- Primitive cell values, shared strings, and row traversal
- Row and column dimensions and visibility
- Sparse row and column iterators
- Deferred reporting of worksheet XML rows beyond Excel's maximum row
- Merged cell ranges
- XLSX ZIP and XML package writing
- Bounded unzip size checks

Advanced Excelize areas remain in the porting queue. They include charts, drawings, styles, formulas, streaming readers, encryption, pivot tables, macros, and the complete XML model.

## Build and test

```powershell
dotnet test .\Excelze.Net.slnx -c Release -p:NuGetAudit=false
```

The MSTest suite covers upstream-derived coordinates, dates, ranges, cell
types, numeric precision, Unicode limits, sparse worksheet XML and round trips.
See the [test migration roadmap](docs/roadmap.md) for the remaining cases.

Run the .NET component comparison with

```powershell
dotnet run --project .\benchmarks\Excelze.Net.Benchmarks\Excelze.Net.Benchmarks.csproj -c Release -- --filter '*WorkbookBenchmarks*'
```

[GitHub Actions](https://github.com/IoTSharp/excelze.net/actions/workflows/ci.yml)
runs MSTest on Windows, Linux and macOS, the pinned Go suite, and a Linux
Native AOT interoperability check. The comparison job reads all ten workbooks
with both libraries before measuring the [five writers](docs/performance-baseline.md).
Developing the .NET port locally requires no Go installation.

For a Windows Native AOT publish, set `OS=Windows_NT` in the publish process on hosts where the SDK does not export that variable.

```powershell
$env:OS = "Windows_NT"
dotnet publish .\tests\Excelze.Net.Interop -c Release -r win-x64 -p:PublishAot=true
.\tests\Excelze.Net.Interop\bin\Release\net11.0\win-x64\publish\Excelze.Net.Interop.exe
```

The resulting test executable is a verification artifact. Generated `bin` and `obj` directories are ignored by Git.

## License

The upstream implementation is distributed under the BSD 3-Clause License. See [LICENSE](LICENSE).
