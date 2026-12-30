using System;
using System.Globalization;
using System.Threading;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class ExcelCellValueTests
    {
        [Fact]
        public void FormatsDateOnlyAsIsoDate()
        {
            // Serial 46446 is 2027-02-28 (issue #250 repro).
            Assert.Equal("2027-02-28", ExcelCellValue.Format(46446.0, new DateTime(2027, 2, 28)));
        }

        [Fact]
        public void FormatsDateWithTimeAsIsoDateTime()
        {
            Assert.Equal("2027-02-28T14:30:00", ExcelCellValue.Format(46446.604166666664, new DateTime(2027, 2, 28, 14, 30, 0)));
            Assert.Equal("2027-02-28T09:05:12", ExcelCellValue.Format(46446.37861111111, new DateTime(2027, 2, 28, 9, 5, 12)));
        }

        [Fact]
        public void IgnoresSubSecondNoiseAtMidnight()
        {
            Assert.Equal("2027-02-28", ExcelCellValue.Format(46446.0, new DateTime(2027, 2, 28, 0, 0, 0, 1)));
        }

        [Fact]
        public void FormatsTimeOnlyWithout1899EpochDate()
        {
            Assert.Equal("14:30:00", ExcelCellValue.Format(0.6041666666666666, new DateTime(1899, 12, 30, 14, 30, 0)));
            Assert.Equal("00:00:00", ExcelCellValue.Format(0.0, new DateTime(1899, 12, 30, 0, 0, 0)));
        }

        [Fact]
        public void KeepsNumbersCurrencyTextBooleansErrorsAndEmptyUnchanged()
        {
            Assert.Equal("42.5", ExcelCellValue.Format(42.5, 42.5));
            // Currency: get_Value() yields decimal (VT_CY), Value2 yields double; raw Value2 wins.
            Assert.Equal("1234.56", ExcelCellValue.Format(1234.56d, 1234.5600m));
            Assert.Equal("0.123456", ExcelCellValue.Format(0.123456d, 0.1235m));
            Assert.Equal("28/02/2027", ExcelCellValue.Format("28/02/2027", "28/02/2027"));
            Assert.Equal("True", ExcelCellValue.Format(true, true));
            Assert.Equal("-2146826281", ExcelCellValue.Format(-2146826281, -2146826281));
            Assert.Equal("", ExcelCellValue.Format(null, null));
        }

        [Theory]
        [InlineData("hh:mm", true)]
        [InlineData("h:mm AM/PM", true)]
        [InlineData("[$-F400]h:mm:ss AM/PM", true)]   // Hebrew-locale time format from a real workbook
        [InlineData("[h]:mm:ss", true)]
        [InlineData("mm:ss", true)]
        [InlineData("yyyy-mm-dd hh:mm", false)]       // has a date part
        [InlineData("dd/mm/yyyy", false)]
        [InlineData("mm", false)]                      // month, not minutes
        [InlineData("0%", false)]
        [InlineData("General", false)]
        [InlineData("0.00 \"sec\"", false)]            // quoted text
        [InlineData("[Red]#,##0", false)]
        [InlineData(null, false)]
        public void RecognisesTimeFormats(string format, bool expected)
        {
            Assert.Equal(expected, ExcelCellValue.IsTimeFormat(format));
        }

        [Fact]
        public void FormatsTimeAndDurationCellsFromTheirNumberFormat()
        {
            // Excel returns these as plain doubles (checked in real Excel), so the number format decides.
            Assert.Equal("10:05:00", ExcelCellValue.Format(0.420138888888889, 0.420138888888889, () => "[$-F400]h:mm:ss AM/PM"));
            Assert.Equal("18:00:00", ExcelCellValue.Format(0.75, 0.75, () => "h:mm AM/PM"));
            Assert.Equal("36:00:00", ExcelCellValue.Format(1.5, 1.5, () => "[h]:mm:ss"));
            Assert.Equal("0.05", ExcelCellValue.Format(0.05, 0.05, () => "0%"));
            Assert.Equal("-0.5", ExcelCellValue.Format(-0.5, -0.5, () => "hh:mm"));
            Assert.Equal("0.5", ExcelCellValue.Format(0.5, 0.5));          // no format given: unchanged
            Assert.Equal("hello", ExcelCellValue.Format("hello", "hello", () => "hh:mm"));   // text is never a time
        }

        [Fact]
        public void LooksUpTheNumberFormatOnlyForDoubles()
        {
            int calls = 0;
            Assert.Equal("text", ExcelCellValue.Format("text", "text", () => { calls++; return "hh:mm"; }));
            Assert.Equal(0, calls);
        }

        [Fact]
        public void RoundsToTheSecondBeforeLookingAtMidnight()
        {
            Assert.Equal("2027-03-01", ExcelCellValue.Format(46446.99999999, new DateTime(2027, 2, 28, 23, 59, 59, 999)));
        }

        [Fact]
        public void FormatRangeAsksForTheFormatOfTheCellItReads()
        {
            var raw = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 3 }, new[] { 1, 1 });
            raw[1, 1] = 0.5; raw[1, 2] = 0.05; raw[1, 3] = 7.0;
            string text = ExcelCellValue.FormatRange(raw, raw, (r, c) => c == 1 ? "hh:mm" : "General");
            Assert.Equal("12:00:00\t0.05\t7" + Environment.NewLine, text);
        }

        [Fact]
        public void FormatsSingleCellRange()
        {
            Assert.Equal("2027-02-28", ExcelCellValue.FormatRange(46446.0, new DateTime(2027, 2, 28)));
            Assert.Equal("1234.56", ExcelCellValue.FormatRange(1234.56d, 1234.5600m));
            Assert.Equal("", ExcelCellValue.FormatRange(null, null));
        }

        [Fact]
        public void FormatsMultiCellOneBasedComRange()
        {
            // COM SAFEARRAYs from Excel Range.Value2 / Range.get_Value() are 1-based.
            var raw = (object[,])Array.CreateInstance(typeof(object), new[] { 2, 3 }, new[] { 1, 1 });
            var typed = (object[,])Array.CreateInstance(typeof(object), new[] { 2, 3 }, new[] { 1, 1 });

            raw[1, 1] = "Employee"; typed[1, 1] = "Employee";
            raw[1, 2] = 46446.0;    typed[1, 2] = new DateTime(2027, 2, 28);
            raw[1, 3] = 5000.5d;    typed[1, 3] = 5000.5000m;

            raw[2, 1] = null;       typed[2, 1] = null;
            raw[2, 2] = 0.5;        typed[2, 2] = new DateTime(1899, 12, 30, 12, 0, 0);
            raw[2, 3] = 46446.625;  typed[2, 3] = new DateTime(2027, 2, 28, 15, 0, 0);

            string expected = "Employee\t2027-02-28\t5000.5" + Environment.NewLine
                + "\t12:00:00\t2027-02-28T15:00:00" + Environment.NewLine;
            Assert.Equal(expected, ExcelCellValue.FormatRange(raw, typed));
        }

        [Fact]
        public void FallsBackToRawWhenTypedGridIsMissingOrMismatched()
        {
            var raw = new object[,] { { "A", 42 } };
            string expected = "A\t42" + Environment.NewLine;
            Assert.Equal(expected, ExcelCellValue.FormatRange(raw, null));
            Assert.Equal(expected, ExcelCellValue.FormatRange(raw, new object[,] { { "wrong" } }));
        }

        [Fact]
        public void UsesInvariantCultureForDates()
        {
            CultureInfo prev = Thread.CurrentThread.CurrentCulture;
            try
            {
                Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");
                Assert.Equal("2027-02-28", ExcelCellValue.Format(46446.0, new DateTime(2027, 2, 28)));
                Assert.Equal("2027-02-28T14:30:00", ExcelCellValue.Format(46446.604166666664, new DateTime(2027, 2, 28, 14, 30, 0)));
                Assert.Equal("14:30:00", ExcelCellValue.Format(0.6041666666666666, new DateTime(1899, 12, 30, 14, 30, 0)));
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = prev;
            }
        }
    }
}
