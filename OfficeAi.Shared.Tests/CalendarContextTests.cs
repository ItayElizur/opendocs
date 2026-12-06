using System;
using Xunit;
using OfficeAi.Shared;

public class CalendarContextTests
{
    [Fact]
    public void Span_IsFirstAndLastDay_RegardlessOfOrderOrTime()
    {
        var s = CalendarContext.Span(new[] { new DateTime(2026, 9, 9, 13, 0, 0), new DateTime(2026, 9, 7), new DateTime(2026, 9, 8) });
        Assert.Equal(("2026-09-07", "2026-09-09"), s.Value);
    }

    [Fact]
    public void Span_SingleDay_IsThatDayTwice() =>
        Assert.Equal(("2026-09-07", "2026-09-07"), CalendarContext.Span(new[] { new DateTime(2026, 9, 7) }).Value);

    [Fact]
    public void Span_NothingDisplayed_IsNull()
    {
        Assert.Null(CalendarContext.Span(new DateTime[0]));
        Assert.Null(CalendarContext.Span(null));
    }
}
