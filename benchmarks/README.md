# Excelze.Net performance comparisons

The benchmark project uses BenchmarkDotNet and targets `net11.0`. It currently
uses one deterministic worksheet workload and compares the in-memory XLSX write
path of `Excelze.Net`, ClosedXML, XLibur, and the Open XML SDK. Each target receives the
same row count, column count, and value pattern. BenchmarkDotNet measures elapsed
time and managed allocations. The separate export pass records XLSX sizes.

Run the first comparison with

```powershell
dotnet run --project .\benchmarks\Excelze.Net.Benchmarks\Excelze.Net.Benchmarks.csproj -c Release -- --filter '*WorkbookBenchmarks*'
```

To check the eight .NET outputs locally, supply a fresh directory to the
exporter. It refuses to overwrite existing files.

```powershell
dotnet run --project benchmarks/Excelze.Net.Benchmarks -c Release -- --export-workbooks benchmarks/Excelze.Net.Benchmarks/bin/samples
dotnet run --project tests/Excelze.Net.Interop -c Release -- benchmarks/Excelze.Net.Benchmarks/bin/samples
```

For the complete comparison, run [Excelze.Net CI](../.github/workflows/ci.yml).
The Go driver is a named test file executed from the pinned upstream module.
Its imports resolve against that checkout. Both readers check both sizes for all
five writers. CI then runs Go and .NET benchmarks on the same host, writes
the [comparison](../docs/performance-baseline.md) to the job summary and
archives the source revisions, runtime details, JSON, raw logs and workbooks.

The benchmark output is an engineering comparison. It does not imply that a
library is generally faster for workloads outside this fixed scenario.
