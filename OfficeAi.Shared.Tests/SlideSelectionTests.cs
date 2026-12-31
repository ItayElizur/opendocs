using System.Collections.Generic;
using System.Text.Json;
using Xunit;
using OfficeAi.Shared;

public class SlideSelectionTests
{
    private static bool Parse(string json, int count, out List<int> slides, out string error)
    {
        return SlideSelection.TryParse(JsonDocument.Parse(json).RootElement, count, out slides, out error);
    }

    [Theory]
    [InlineData("{}")]
    [InlineData("{\"slides\":null}")]
    [InlineData("{\"slides\":[]}")]
    public void MissingNullOrEmpty_MeansAll(string json)
    {
        Assert.True(Parse(json, 5, out var s, out var e));
        Assert.Empty(s);
        Assert.Null(e);
    }

    [Fact]
    public void ValidList_IsKeptInOrder()
    {
        Assert.True(Parse("{\"slides\":[3,1]}", 5, out var s, out _));
        Assert.Equal(new[] { 3, 1 }, s);
    }

    [Theory]
    [InlineData("{\"slides\":[0]}")]
    [InlineData("{\"slides\":[6]}")]
    [InlineData("{\"slides\":[2,2]}")]
    [InlineData("{\"slides\":[1.5]}")]
    [InlineData("{\"slides\":[\"2\"]}")]
    [InlineData("{\"slides\":2}")]
    public void BadInput_IsRefused(string json)
    {
        Assert.False(Parse(json, 5, out _, out var e));
        Assert.False(string.IsNullOrEmpty(e));
    }
}
