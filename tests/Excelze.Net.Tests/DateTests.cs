// 中文说明：验证 Excel 1900、1904 日期系统和日期边界转换。
// Port of the date conversion cases from upstream excelize/date_test.go at
// commit 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.

using Excelze.Net;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Excelze.Net.Tests;

[TestClass]
public sealed class DateTests
{
    private static readonly (double ExcelValue, DateTime UtcValue)[] ExcelTimeInputList =
    [
        (0, new DateTime(1899, 12, 30, 0, 0, 0, DateTimeKind.Utc)),
        (0.5, new DateTime(1899, 12, 30, 12, 0, 0, DateTimeKind.Utc)),
        (1, new DateTime(1900, 1, 1, 0, 0, 0, DateTimeKind.Utc)),
        (1.25, new DateTime(1900, 1, 1, 6, 0, 0, DateTimeKind.Utc)),
        (31, new DateTime(1900, 1, 31, 0, 0, 0, DateTimeKind.Utc)),
        (32, new DateTime(1900, 2, 1, 0, 0, 0, DateTimeKind.Utc)),
        (401_769, new DateTime(3000, 1, 1, 0, 0, 0, DateTimeKind.Utc)),
        (41_275, new DateTime(2013, 1, 1, 0, 0, 0, DateTimeKind.Utc)),
        (43_528.2123, new DateTime(2019, 3, 4, 5, 5, 43, DateTimeKind.Utc)),
        (44_450.3333333333, new DateTime(2021, 9, 11, 8, 0, 0, DateTimeKind.Utc)),
        (59, new DateTime(1900, 2, 28, 0, 0, 0, DateTimeKind.Utc)),
        (59.75, new DateTime(1900, 2, 28, 18, 0, 0, DateTimeKind.Utc)),
        (60, new DateTime(1900, 2, 28, 0, 0, 0, DateTimeKind.Utc)),
        (60.5, new DateTime(1900, 2, 28, 12, 0, 0, DateTimeKind.Utc)),
        (61, new DateTime(1900, 3, 1, 0, 0, 0, DateTimeKind.Utc)),
        (61.5, new DateTime(1900, 3, 1, 12, 0, 0, DateTimeKind.Utc)),
        (62, new DateTime(1900, 3, 2, 0, 0, 0, DateTimeKind.Utc)),
    ];

    private static readonly (double ExcelValue, DateTime UtcValue)[] TrueExpectedDateList =
    [
        (0, new DateTime(1899, 12, 30, 0, 0, 0, DateTimeKind.Utc)),
        (25_569, DateTime.UnixEpoch),
        (1, new DateTime(1900, 1, 1, 0, 0, 0, DateTimeKind.Utc)),
        (1.0000115740740740, new DateTime(1900, 1, 1, 0, 0, 1, DateTimeKind.Utc)),
        (1.0006944444444446, new DateTime(1900, 1, 1, 0, 1, 0, DateTimeKind.Utc)),
        (1.0416666666666667, new DateTime(1900, 1, 1, 1, 0, 0, DateTimeKind.Utc)),
        (2, new DateTime(1900, 1, 2, 0, 0, 0, DateTimeKind.Utc)),
        (43_269, new DateTime(2018, 6, 18, 0, 0, 0, DateTimeKind.Utc)),
        (43_542.611111111109, new DateTime(2019, 3, 18, 14, 40, 0, DateTimeKind.Utc)),
        (401_769, new DateTime(3000, 1, 1, 0, 0, 0, DateTimeKind.Utc)),
    ];

    [TestMethod]
    public void TestTimeToExcelTime()
    {
        foreach (var item in TrueExpectedDateList)
        {
            Assert.AreEqual(item.ExcelValue, Excelize.TimeToExcelTime(item.UtcValue, false), 1e-12, item.UtcValue.ToString("O"));
        }
    }

    [TestMethod]
    public void TestTimeFromExcelTime()
    {
        for (var hour = 0; hour < 24; hour++)
        {
            for (var minute = 0; minute < 60; minute++)
            {
                for (var second = 0; second < 60; second++)
                {
                    var date = new DateTime(2021, 12, 30, hour, minute, second, DateTimeKind.Utc);
                    var excel1900 = Excelize.TimeToExcelTime(date, false);
                    var output1900 = Excelize.ExcelDateToTime(excel1900, false);
                    Assert.AreEqual(hour, output1900.Hour);
                    Assert.AreEqual(minute, output1900.Minute);
                    Assert.AreEqual(second, output1900.Second, $"1900 round trip {hour:D2}:{minute:D2}:{second:D2} -> {output1900:O}");

                    var excel1904 = Excelize.TimeToExcelTime(date, true);
                    var output1904 = Excelize.ExcelDateToTime(excel1904, true);
                    Assert.AreEqual(hour, output1904.Hour);
                    Assert.AreEqual(minute, output1904.Minute);
                    Assert.AreEqual(second, output1904.Second);
                }
            }
        }
    }

    [TestMethod]
    public void TestTimeFromExcelTime_1904()
    {
        Assert.AreEqual(new DateTime(1904, 3, 2, 0, 0, 0, DateTimeKind.Utc), Excelize.ExcelDateToTime(61, true));
        Assert.AreEqual(new DateTime(1904, 3, 3, 0, 0, 0, DateTimeKind.Utc), Excelize.ExcelDateToTime(62, true));
    }

    [TestMethod]
    public void TestExcelDateToTime()
    {
        foreach (var item in ExcelTimeInputList)
        {
            Assert.AreEqual(item.UtcValue, Excelize.ExcelDateToTime(item.ExcelValue, false), $"Excel date {item.ExcelValue}");
        }

        Assert.Throws<ExcelizeException>(() => Excelize.ExcelDateToTime(-1, false));
    }
}
