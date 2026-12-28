# Excelze.Net

Excelze.Net is the C# and .NET 11 Native AOT port of the upstream `excelize` spreadsheet library.

The port follows the upstream source file order. Each completed C# file names its upstream Go source path and the pinned upstream commit in a header. This repository contains only the C# implementation, tests, configuration, and project documentation.

## Current baseline

- Target framework `net11.0`
- Native AOT and trimming analyzers enabled through `IsAotCompatible`
- No third-party runtime dependencies
- Core workbook creation, worksheet management, cell values, row and column reading, row and column dimensions, merged cells, XLSX ZIP/XML writing, and reopening are implemented
- Upstream reference commit `1449cf6548318e30cb4f1ae280ab5bd1332cbc80`

The first milestone intentionally covers the basic workbook path. Advanced Excelize areas such as charts, drawings, styles, formulas, streaming readers, encryption, pivot tables, macros, and the complete XML model remain in the porting queue.

## Build and run the bounded smoke tests

```powershell
dotnet build .\Excelze.Net.slnx -c Release
dotnet run --project .\tests\Excelze.Net.Tests\Excelze.Net.Tests.csproj -c Release --no-build
```

To perform a Native AOT publish for the smoke-test executable, supply a runtime identifier appropriate for the host.

```powershell
dotnet publish .\tests\Excelze.Net.Tests\Excelze.Net.Tests.csproj -c Release -r win-x64 --self-contained true -p:PublishAot=true
```

The repository name requested for the IoTSharp organization is `excelze.net`. The local assembly and namespace use the same `Excelze.Net` identity.
