using BenchmarkDotNet.Running;

namespace Excelze.Net.Benchmarks;

internal static class Program
{
    private static int Main(string[] args)
    {
        if (args is ["--export-workbooks", var directory])
        {
            Directory.CreateDirectory(directory);
            foreach (int rows in new[] { 128, 1024 })
            {
                var workload = new WorkbookBenchmarks { Rows = rows, Columns = 16, OutputDirectory = directory };
                workload.ExcelzeNet_CreateAndWrite();
                workload.ClosedXml_CreateAndWrite();
                workload.XLibur_CreateAndWrite();
                workload.OpenXmlSdk_CreateAndWrite();
            }

            return 0;
        }

        var summaries = BenchmarkSwitcher.FromAssembly(typeof(Program).Assembly).Run(args).ToArray();
        return summaries.Length > 0 && summaries.All(summary => !summary.HasCriticalValidationErrors &&
            summary.Reports.Any() && summary.Reports.All(report => report.Success && report.ResultStatistics != null))
            ? 0 : 1;
    }
}
