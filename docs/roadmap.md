# Excelze.Net test migration roadmap

<!-- 中文说明：本路线图记录上游测试迁移的已验证范围和下一批可检查交付物。 -->

The reference is [qax-os/excelize at 1449cf6](https://github.com/qax-os/excelize/tree/1449cf6548318e30cb4f1ae280ab5bd1332cbc80).
Follow the source mapping in [porting status](porting-status.md). For each
upstream test, preserve the function name, input table, expected output and
error cases. Add a failing MSTest first, implement the smallest matching
behavior, then check both the focused case and the full suite. Record partial
cases explicitly. A parameterized MSTest count differs from a Go function count.

## Current evidence and next cases

| Upstream cases | .NET evidence | Remaining work |
| --- | --- | --- |
| `lib_test.go` column, cell and coordinate conversions, `TestCoordinatesToRangeRef`, `TestSortCoordinates`, `TestTruncateUTF16Units`, `TestInStrSlice`, XML attribute defaults, boolean marshal/unmarshal, extensions, namespaces, escaped strings, ZIP limits and fractions | [LibTests](../tests/Excelze.Net.Tests/LibTests.cs) and [LibContinuationTests](../tests/Excelze.Net.Tests/LibContinuationTests.cs) cover the mapped cases, including all 11 UTF-16 boundary examples | Tighten broad exception checks, then continue with worksheet and row/column lifecycle cases. |
| `date_test.go` `TestTimeToExcelTime`, `TestTimeFromExcelTime`, 1904 system and `TestExcelDateToTime` | [DateTests](../tests/Excelze.Net.Tests/DateTests.cs) | Reconcile remaining tables, invalid dates, fractional precision and formatting in cells. |
| `cell_test.go` `TestCheckCellInRangeRef`, `TestSetCellFloat`, `TestSetCellUint`, `TestSetCellBool`, `TestGetCellType` | [CellTests](../tests/Excelze.Net.Tests/CellTests.cs) | Add concurrent operations from `TestConcurrency` as styles, images and iterators land. |
| `TestSetCellValuesMultiByte` and `TestSetCellValue` (partial) | In-memory rows, UTF-8, non-finite numbers, seven precision cases and shared-string indexes | Stream writer branch, row/column style inheritance, malformed character sets, date and duration formats. |
| `TestGetCellValue` (partial) and `TestOverflowNumericCell` | [WorksheetXmlTests](../tests/Excelze.Net.Tests/WorksheetXmlTests.cs) covers implicit references and repeated rows. [Interop](../tests/Excelze.Net.Interop/Program.cs) reads the original overflow fixture in CI. | Continue with zero-index rows, numeric display tables, dates, raw/error values, then `TestGetValueFrom`. |
| Basic worksheet, row, column, merge and package operations | [WorkbookTests](../tests/Excelze.Net.Tests/WorkbookTests.cs), [WorksheetLifecycleTests](../tests/Excelze.Net.Tests/WorksheetLifecycleTests.cs) and the sparse XML regression | The first worksheet, row-height/visibility, sparse row/column iteration, `Cols` column iteration, column visibility/width, sheet-map, active-sheet deletion and deferred maximum-row errors are mapped. Continue with remaining worksheet and row/column cases while preserving dimensions, iteration order and malformed-input behavior. |
| Worksheet dimensions and boundary/malformed input cases | [WorksheetLifecycleTests](../tests/Excelze.Net.Tests/WorksheetLifecycleTests.cs) | Dimension defaults, clearing, normalization, XML round trip, maximum row and column coordinates, deferred invalid row numbers, and malformed cell references are covered. |

## Implementation sequence

1. **Complete the existing read/write paths.** Finish the partial cases above,
   port worksheet and row/column lifecycle tests, and check XML relationships,
   invalid archives, cumulative size limits and cleanup. Include sparse and
   oversized inputs with bounded memory and time.
2. **Styles and calculations.** Bring over style inheritance, number/date
   formats, rich text, formulas, shared formulas and calculation errors.
   Verify raw and rendered values after reopening with both readers.
3. **Streaming and large files.** Port the stream reader and writer, rerun the
   multibyte cases in both modes, and measure peak memory, scratch-file cleanup
   and cancellation on large workbooks.
4. **Workbook features.** Port validation, tables, drawings, pictures, charts,
   pivot tables, macros and encrypted workbook support. Add positive and
   negative reference fixtures for each feature and preserve unrelated parts.
5. **Performance.** Repeat the [fixed workloads](performance-baseline.md)
   on an isolated runner. Investigate small-sheet overhead and allocations
   after grouping cells by row. Profile XML, shared strings, numeric conversion
   and compression. For measured hotspots compare scalar, Span and SIMD paths,
   retaining scalar fallbacks and identical MSTest/AOT checks. Consider unsafe
   code only with a reproducible benefit and explicit bounds tests. Move
   BenchmarkDotNet to isolated processes once the toolchain supports .NET 11.

## Verification in CI

[Excelze.Net CI](../.github/workflows/ci.yml) runs on main pushes, pull
requests and manual dispatch. Check all three MSTest reports, the independent
pinned Go test log and the native interoperability job. The comparison job
exports two shapes from five writers, validates all ten files with both
readers and publishes raw measurements and a summary. CI timings are smoke
data. A passing upstream test alone says nothing about the corresponding C#
implementation. Only mark a case complete after the mapped .NET assertions pass.
