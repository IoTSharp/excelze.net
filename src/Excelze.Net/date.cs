// Port of upstream excelize/date.go date conversion helpers.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using System.Globalization;

namespace Excelze.Net;

public static partial class Excelize
{
    private static readonly DateTime Excel1900Epoch = new(1899, 12, 30, 0, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime Excel1904Epoch = new(1904, 1, 1, 0, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime ExcelMinimum1900 = new(1899, 12, 31, 0, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime ExcelMarchFirst1900 = new(1900, 3, 1, 0, 0, 0, DateTimeKind.Utc);

    /// <summary>Converts an Excel serial date to a UTC date and time.</summary>
    public static DateTime ExcelDateToTime(double excelDate, bool use1904Format = false)
    {
        if (double.IsNaN(excelDate) || double.IsInfinity(excelDate) || excelDate < 0)
        {
            throw Errors.InvalidExcelDate(excelDate);
        }

        var wholeDays = (long)Math.Truncate(excelDate);
        var fraction = excelDate - wholeDays;
        DateTime date;
        if (use1904Format)
        {
            date = Excel1904Epoch.AddDays(wholeDays);
        }
        else if (wholeDays == 0)
        {
            date = Excel1900Epoch;
        }
        else if (wholeDays < 60)
        {
            date = ExcelMinimum1900.AddDays(wholeDays);
        }
        else if (wholeDays == 60)
        {
            // Excel preserves the historical 1900 leap-year bug. There is no
            // representable 29 February 1900 in the .NET calendar, so the
            // serial maps to the preceding valid date.
            date = new DateTime(1900, 2, 28, 0, 0, 0, DateTimeKind.Utc);
        }
        else
        {
            date = Excel1900Epoch.AddDays(wholeDays);
        }

        if (fraction != 0)
        {
            // The upstream conversion keeps whole seconds from the fractional
            // day. Working in decimal avoids moving a value across a second
            // boundary because of binary floating-point noise.
            var fractionSeconds = (long)Math.Round((decimal)fraction * 86_400m, MidpointRounding.AwayFromZero);
            date = date.AddSeconds(fractionSeconds);
        }

        return date;
    }

    /// <summary>Converts a UTC date and time to an Excel serial date.</summary>
    public static double TimeToExcelTime(DateTime value, bool use1904Format = false)
    {
        var date = NormalizeUtc(value);
        var epoch = use1904Format ? Excel1904Epoch : ExcelMinimum1900;
        if (date < epoch)
        {
            return 0;
        }

        var result = (date - epoch).TotalDays;
        if (!use1904Format && date >= ExcelMarchFirst1900)
        {
            result += 1;
        }

        return result;
    }

    internal static int GetTimeNumFmt(DateTime value)
    {
        var nextMonth = value.AddMonths(1);
        if (value.Day == 1 && nextMonth.Day == 1)
        {
            return 17;
        }

        if (value.TimeOfDay == TimeSpan.Zero)
        {
            return 14;
        }

        return 22;
    }

    private static DateTime NormalizeUtc(DateTime value)
    {
        return value.Kind switch
        {
            DateTimeKind.Utc => value,
            DateTimeKind.Local => value.ToUniversalTime(),
            _ => DateTime.SpecifyKind(value, DateTimeKind.Utc)
        };
    }
}
