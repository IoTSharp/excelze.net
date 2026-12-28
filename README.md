# Excelze.Net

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
- Merged cell ranges
- XLSX ZIP and XML package writing
- Bounded unzip size checks

Advanced Excelize areas remain in the porting queue. They include charts, drawings, styles, formulas, streaming readers, encryption, pivot tables, macros, and the complete XML model.

## Build and test

```powershell
dotnet build .\Excelze.Net.slnx -c Release -p:NuGetAudit=false
dotnet run --project .\tests\Excelze.Net.Tests\Excelze.Net.Tests.csproj -c Release --no-build
```

The smoke test covers coordinate conversion, worksheet management, primitive values, row extraction, saving, reopening, and core ZIP parts.

For a Windows Native AOT publish, set `OS=Windows_NT` in the publish process on hosts where the SDK does not export that variable.

```powershell
$env:OS = "Windows_NT"
dotnet publish .\tests\Excelze.Net.Tests\Excelze.Net.Tests.csproj -c Release -r win-x64 --self-contained true -p:PublishAot=true -p:NuGetAudit=false
```

The resulting test executable is a verification artifact. Generated `bin` and `obj` directories are ignored by Git.

## License

The upstream implementation is distributed under the BSD 3-Clause License. See [LICENSE](LICENSE).
