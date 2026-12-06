using System;
using Xunit;
using OfficeAi.Shared;

public class TableInsertTests
{
    [Theory]
    [InlineData(0, true, 3, 1)]
    [InlineData(0, false, 3, 2)]
    [InlineData(1, false, 3, 3)]
    [InlineData(2, true, 3, 3)]
    public void ExistingIndex_PicksSide(int index, bool before, int count, int expected)
    {
        Assert.Equal(expected, TableInsert.InsertBefore(index, before, count, "insert_row"));
    }

    [Theory]
    [InlineData(2, false, 3)]
    [InlineData(3, false, 3)]
    [InlineData(3, true, 3)]
    public void AfterLastOrIndexEqualsCount_Appends(int index, bool before, int count)
    {
        Assert.Null(TableInsert.InsertBefore(index, before, count, "insert_row"));
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(4)]
    public void OutOfRange_ThrowsWithRange(int index)
    {
        var ex = Assert.Throws<ArgumentOutOfRangeException>(() => TableInsert.InsertBefore(index, false, 3, "insert_col"));
        Assert.Contains("between 0 and 2", ex.Message);
        Assert.Contains("append", ex.Message);
    }
}
