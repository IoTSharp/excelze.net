using BenchmarkDotNet.Attributes;
using Excelze.Net;

namespace Excelze.Net.Benchmarks;

[MemoryDiagnoser]
[Config(typeof(WorkbookBenchmarks.Net11InProcessConfig))]
public class CoordinateBenchmarks
{
    private const string Cell = "XFD1048576";

    [Benchmark(Baseline = true)]
    public (int Column, int Row) ParseString() => Excelize.CellNameToCoordinates(Cell);

    [Benchmark]
    public (int Column, int Row) ParseReadOnlySpan() => Excelize.CellNameToCoordinates(Cell.AsSpan());
}
