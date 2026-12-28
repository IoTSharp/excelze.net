# Excelze.Net porting status

## Source baseline

- Upstream repository `https://github.com/qax-os/excelize`
- Upstream branch `master`
- Pinned commit `1449cf6548318e30cb4f1ae280ab5bd1332cbc80`
- Local development branch `codex/dotnet11-aot` before the repository reset

## File mapping

| Upstream Go source | C# port | Status |
| --- | --- | --- |
| `lib.go` | `src/Excelze.Net/lib.cs`, `Constants.cs` | Core coordinate and reference helpers implemented |
| `errors.go` | `src/Excelze.Net/Errors.cs` | Initial public error set implemented |
| `excelize.go` | `src/Excelze.Net/excelize.cs` | File model, options, ZIP read path implemented |
| `file.go` | `src/Excelze.Net/file.cs` | Basic ZIP/XML write path implemented |
| `cell.go` | `src/Excelze.Net/cell.cs` | Primitive cell values and rows written implemented |
| `sheet.go` | `src/Excelze.Net/sheet.cs` | Basic worksheet lifecycle implemented |
| `rows.go` | `src/Excelze.Net/rows.cs` | In-memory row traversal implemented |
| `templates.go`, `xml*.go`, remaining sources | Pending | The upstream files are reference paths only and are not copied into this repository |

## Verification boundary

The smoke test covers coordinate conversions, workbook creation, two worksheets, primitive cell values, row extraction, saving, reopening, and the presence of core ZIP parts. It does not prove compatibility with the full upstream test suite or with every Excel application. Native AOT publish and external repository creation are separate checks.
