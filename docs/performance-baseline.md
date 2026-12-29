# Performance baseline contract

## Purpose

The benchmark suite provides a repeatable comparison for the same workbook
write workload. It compares Excelze.Net with ClosedXML, XLibur, and the Open XML
SDK in the current .NET 11 process. A separate Go benchmark measures the
pinned upstream Excelize implementation on the same CI runner.

The result is a workload-specific measurement. It does not describe every
Excel feature or every file shape supported by the compared libraries.

## Workload contract

Each implementation must perform the following operations.

1. Create one workbook with one worksheet named `Sheet1`.
2. Write `Rows × Columns` values using the same deterministic pattern.
3. Write the integer `row * column` when the column number is divisible by four.
4. Use the text value `R{row}C{column}` for the remaining cells.
5. Serialize the workbook to an in-memory XLSX package.
6. Return the package length so the output cannot be optimized away.

The initial parameter set is 128 rows and 16 columns. The extended set is 1024
rows and 16 columns. Additional file shapes must be added as independent
scenarios so that a change in one workload does not invalidate an earlier
comparison.

## Measurement rules

- Use BenchmarkDotNet for .NET in-process measurements.
- Record the .NET SDK, runtime, operating system, processor, package versions,
  workload parameters, warmup count, iteration count, and GC mode.
- Keep managed allocation, elapsed time, and serialized package size as separate
  measurements.
- Treat a three-iteration run as a smoke result. Use a longer run for release
  decisions.
- Keep the upstream Go driver as a separate executable workload. A Go process
  startup measurement must not be presented as an in-process library result.
- Compare only outputs produced by the same workload contract. Run package
  reopen validation as a separate correctness pass so it does not contaminate
  the measured write and serialization path.

## First verified five-writer comparison

[Run 52483799609](https://github.com/IoTSharp/excelze.net/actions/runs/52483799609/job/162364664542)
measured [783ee52](https://github.com/IoTSharp/excelze.net/commit/783ee52c509de0ff124517d7d4ac3c811c06fb8d)
on Ubuntu 24.04 x64, AMD EPYC 9V74, four logical CPUs, .NET SDK 11.0.101,
runtime 11.0.1 and Go 1.26.0. Both readers verified all ten files before
timing. The [reference suite](https://github.com/IoTSharp/excelze.net/actions/runs/52483799609/job/162364664558)
passed 442 top-level Go tests and one example in its own job.

| Writer | Rows × columns | Mean ms/op | Allocated KiB/op | XLSX bytes |
| --- | --- | ---: | ---: | ---: |
| Excelze.Net | 128 × 16 | 3.687 | 2,390.88 | 16,242 |
| Go Excelize | 128 × 16 | 9.736 | 4,258.63 | 18,333 |
| ClosedXML 0.105.1 | 128 × 16 | 6.992 | 2,922.61 | 19,134 |
| XLibur.Bundle 0.961.1-rc.39 | 128 × 16 | 1.717 | 607.46 | 26,986 |
| Open XML SDK 3.5.1 | 128 × 16 | 6.067 | 2,748.99 | 10,547 |
| Excelze.Net | 1024 × 16 | 36.263 | 18,287.86 | 101,052 |
| Go Excelize | 1024 × 16 | 66.476 | 29,808.72 | 104,622 |
| ClosedXML 0.105.1 | 1024 × 16 | 48.771 | 20,186.22 | 104,922 |
| XLibur.Bundle 0.961.1-rc.39 | 1024 × 16 | 6.533 | 2,574.33 | 179,814 |
| Open XML SDK 3.5.1 | 1024 × 16 | 47.502 | 21,878.42 | 72,854 |

The coordinate means were 18.66 ns for strings and 18.56 ns for spans.
Neither reported a managed allocation. The difference is too small to
justify an optimization decision from this run. XLibur had the lowest
mean write time at both sizes and produced the largest packages. The
results describe this short run and this input pattern only.

## Historical .NET 11 smoke result

This early run predates the type check. The Open XML SDK writer stored numeric
columns as inline strings in that run. Its row cannot be compared directly
with the other rows. Current CI requires actual numeric cells before timing.

The first completed four-component run used BenchmarkDotNet 0.15.8 with three
warmup and three measurement iterations on Windows 11 and .NET 11.0.1. The benchmark used the
in-process emit toolchain because the installed BenchmarkDotNet runtime
enumeration does not yet recognize `net11.0` for its default isolated toolchain.

| Implementation | Rows | Columns | Mean | Allocated |
| --- | ---: | ---: | ---: | ---: |
| Excelze.Net | 128 | 16 | 4.461 ms | 2.13 MB |
| Open XML SDK | 128 | 16 | 8.269 ms | 2.79 MB |
| XLibur | 128 | 16 | 11.612 ms | 609.25 KB |
| ClosedXML | 128 | 16 | 16.328 ms | 2.86 MB |

The ClosedXML and XLibur samples had large three-sample deviations. The table
is a smoke baseline and not a release claim. The four-component run used
`XLibur.Bundle` version `0.961.1-rc.39`.

This run measured workbook creation and serialization only. It did not reopen
the generated package inside the timed method. The XLibur sample also reported
threading activity in BenchmarkDotNet, so later runs should record the impact
of its internal concurrency separately from the managed allocation result.

The coordinate microbenchmark also compared the string and `ReadOnlySpan<char>`
entry points. The preliminary means were 19.94 ns and 15.35 ns respectively,
with no managed allocation reported for either path. This result needs a longer
run before it is used to guide an optimization decision.

## Optimization stages

The first stage keeps the public behavior aligned with the upstream tests and
uses spans where a hot parser can avoid substring creation. The next stages
will profile XML tokenization, cell value conversion, shared-string lookup, and
ZIP package writing before introducing vectorized or pointer-based code.

Vector and pointer paths will be added only where a profile identifies a stable
hot path and where the managed and Native AOT implementations can share the
same behavior tests. Each such change must include a scalar reference path and
the same upstream-derived test cases.

## CI measurements

The repository pins the upstream reference at commit
`1449cf6548318e30cb4f1ae280ab5bd1332cbc80`. The [workflow](../.github/workflows/ci.yml)
checks the exact SHA, takes the Go version from its go.mod and verifies the
dependencies. A separate job runs the original test suite unchanged.

The comparison job first exports all packages, reads every cell with Go and
the Native AOT probe and checks the upstream overflow fixture. File I/O and
validation happen outside the timed loops. Go uses three 25-operation
`testing.B` samples with `-benchmem`. BenchmarkDotNet uses ShortRun and
MemoryDiagnoser. A missing size, method or measurement fails the summary.
The two runtimes account for allocations differently. Compare within a runtime
when evaluating allocation changes.

Open the run's job summary for a table of the five writers and two coordinate
paths. Download `workbook-comparison` for the input packages, raw results,
revision IDs, CPU, toolchain and package versions. Use those same-run numbers
for comparisons. A new optimization needs repeat runs on a stable host.
