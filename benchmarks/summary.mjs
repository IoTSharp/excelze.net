// Fail the comparison if either harness silently omits a method, size or sample.
import { readFileSync, statSync } from "node:fs";
import { join } from "node:path";

const root = process.argv[2];
const read = path => readFileSync(join(root, path), "utf8");
const report = suite => JSON.parse(read(
    "bdn/results/Excelze.Net.Benchmarks." + suite + "Benchmarks-report-full-compressed.json"
)).Benchmarks;
const workbook = report("Workbook");
const coordinates = report("Coordinate");
const go = read("go.txt").split(/\r?\n/);
const writers = {
    ExcelzeNet_CreateAndWrite: "Excelze.Net",
    ClosedXml_CreateAndWrite: "ClosedXML",
    XLibur_CreateAndWrite: "XLibur",
    OpenXmlSdk_CreateAndWrite: "OpenXmlSdk",
};

function samples(benchmarks, method, parameters) {
    const matches = benchmarks.filter(b => b.Method === method && b.Parameters === parameters);
    const [result] = matches;
    if (matches.length !== 1 || !(result.Statistics?.Mean > 0) ||
        result.Statistics.N < 3 || !Number.isFinite(result.Memory?.BytesAllocatedPerOperation)) {
        throw new Error("Invalid BenchmarkDotNet result for " + method + " " + parameters);
    }
    return [result.Statistics.Mean, result.Memory.BytesAllocatedPerOperation];
}

const lines = [
    "## Workbook write smoke comparison",
    "",
    "Both harnesses time in-memory writes on this runner. Allocations use each runtime's own counters.",
    "XLSX sizes come from the separate interoperability pass. Three samples cannot establish a release ranking.",
    "",
    "| Writer | Shape | Mean ms/op | Allocated B/op | XLSX bytes |",
    "| --- | --- | ---: | ---: | ---: |",
];

for (const rows of [128, 1024]) {
    const shape = rows + "x16";
    function append(name, ns, allocated) {
        const size = statSync(join(root, "workbooks", name + "-" + shape + ".xlsx")).size;
        if (size === 0 || !(ns > 0) || !(allocated > 0)) throw new Error("Missing measurement for " + name);
        lines.push(["", name, shape, (ns / 1e6).toFixed(3), Math.round(allocated), size, ""].join(" | ").trim());
    }

    for (const [method, name] of Object.entries(writers)) {
        append(name, ...samples(workbook, method, "Rows=" + rows + "&Columns=16"));
    }

    const runs = go.filter(line => line.startsWith("BenchmarkWorkbook/" + shape))
        .map(line => line.trim().split(/\s+/));
    if (runs.length !== 3) throw new Error("Expected three Go runs for " + shape);
    function mean(unit) {
        return runs.reduce((sum, fields) => sum + Number(fields[fields.indexOf(unit) - 1]), 0) / runs.length;
    }
    append("Excelize-Go", mean("ns/op"), mean("B/op"));
}

lines.push("", "## Coordinate parsing", "", "| Method | Mean ns/op | Allocated B/op |", "| --- | ---: | ---: |");
for (const method of ["ParseString", "ParseReadOnlySpan"]) {
    const [ns, allocated] = samples(coordinates, method, "");
    lines.push("| " + method + " | " + ns.toFixed(2) + " | " + allocated + " |");
}
console.log(lines.join("\n"));
