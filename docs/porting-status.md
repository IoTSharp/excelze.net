# Excelze.Net porting status

<!-- 中文说明：本文件记录上游源文件到 .NET 实现和测试证据的对应关系。 -->

## Source baseline

- Upstream repository `https://github.com/qax-os/excelize`
- Upstream branch `master`
- Pinned commit `1449cf6548318e30cb4f1ae280ab5bd1332cbc80`
- [Test coverage and remaining implementation milestones](roadmap.md)

## File mapping

| Upstream Go source | C# port | Status |
| --- | --- | --- |
| `lib.go` | `src/Excelze.Net/lib.cs`, `lib-continuation.cs`, `Constants.cs` | Core coordinate, reference, XML helper, escaped-string, fraction, namespace, and ZIP size behaviors implemented for the mapped tests |
| `errors.go` | `src/Excelze.Net/Errors.cs` | Initial public error set implemented |
| `excelize.go` | `src/Excelze.Net/excelize.cs` | File model, options, ZIP read path and deferred worksheet row errors implemented |
| `file.go` | `src/Excelze.Net/file.cs` | Basic ZIP/XML write path implemented |
| `cell.go` | `src/Excelze.Net/cell.cs` | Primitive and unsigned values, float precision, special values, Unicode limits and row writes |
| `sheet.go` | `src/Excelze.Net/sheet.cs` | Worksheet lifecycle and dimension APIs implemented, including active-sheet index adjustment, dimension normalization, XML round trip, and malformed dimension rejection |
| `rows.go` | `src/Excelze.Net/rows.cs` | In-memory row traversal, sparse rows, row height and visibility implemented for the mapped lifecycle cases, with deferred XML error propagation and invalid row boundary coverage |
| `col.go` | `src/Excelze.Net/col.cs` | Column values, `Cols` iterator, sparse column traversal, widths, visibility, and maximum column boundary coverage implemented for the mapped lifecycle cases |
| `date.go` | `src/Excelze.Net/date.cs` | Excel 1900 and 1904 date conversions implemented |
| `merge.go` | `src/Excelze.Net/merge.cs` | Basic merged range read, write, merge, and unmerge implemented |
| `templates.go`, `xml*.go`, remaining sources | Pending | The upstream files are reference paths only and are not copied into this repository |

## Verification boundary

MSTest covers the mapped cases in the roadmap. The independent Native AOT
executable checks workbook interchange. The original Go test job validates
the reference checkout. Its test count is separate from .NET port coverage.
