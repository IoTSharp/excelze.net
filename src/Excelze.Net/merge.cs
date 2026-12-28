// Port of upstream excelize/merge.go merged-cell operations.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

namespace Excelze.Net;

/// <summary>Describes one merged cell range and its upper-left value.</summary>
public sealed record MergeCell(string Reference, string Value)
{
    public string GetCellValue() => Value;

    public string GetStartAxis() => Reference.Split(':', 2)[0];

    public string GetEndAxis() => Reference.Split(':', 2) is [_, var end] ? end : GetStartAxis();
}

public sealed partial class File
{
    /// <summary>Merges an inclusive cell range and keeps the upper-left value.</summary>
    public void MergeCell(string sheet, string topLeftCell, string bottomRightCell)
    {
        if (!TryParseMergeRange($"{topLeftCell}:{bottomRightCell}", out var range))
        {
            throw Errors.InvalidParameter();
        }

        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            worksheet.MergedRanges.RemoveAll(existing => existing.Overlaps(range));
            for (var column = range.StartColumn; column <= range.EndColumn; column++)
            {
                for (var row = range.StartRow; row <= range.EndRow; row++)
                {
                    if (column == range.StartColumn && row == range.StartRow)
                    {
                        continue;
                    }

                    worksheet.Cells.Remove((column, row));
                }
            }

            worksheet.MergedRanges.Add(range);
        }
    }

    /// <summary>Removes merged ranges that overlap the requested range.</summary>
    public void UnmergeCell(string sheet, string topLeftCell, string bottomRightCell)
    {
        if (!TryParseMergeRange($"{topLeftCell}:{bottomRightCell}", out var range))
        {
            throw Errors.InvalidParameter();
        }

        lock (_sync)
        {
            GetWorksheet(sheet).MergedRanges.RemoveAll(existing => existing.Overlaps(range));
        }
    }

    /// <summary>Gets merged ranges and their upper-left values.</summary>
    public IReadOnlyList<MergeCell> GetMergeCells(string sheet, bool withoutValues = false)
    {
        lock (_sync)
        {
            var worksheet = GetWorksheet(sheet);
            return worksheet.MergedRanges.Select(range =>
            {
                var reference = $"{Excelize.CoordinatesToCellName(range.StartColumn, range.StartRow)}:{Excelize.CoordinatesToCellName(range.EndColumn, range.EndRow)}";
                var value = withoutValues || !worksheet.Cells.TryGetValue((range.StartColumn, range.StartRow), out var cell)
                    ? string.Empty
                    : ResolveCellValue(cell);
                return new MergeCell(reference, value);
            }).ToArray();
        }
    }
}
