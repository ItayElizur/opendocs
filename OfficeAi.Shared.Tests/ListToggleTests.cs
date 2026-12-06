using Xunit;
using OfficeAi.Shared;

public class ListToggleTests
{
    [Theory]
    [InlineData(0, ListWant.Bullet, ListStep.Apply)]
    [InlineData(0, ListWant.Number, ListStep.Apply)]
    [InlineData(2, ListWant.Bullet, ListStep.None)]
    [InlineData(3, ListWant.Number, ListStep.None)]
    [InlineData(3, ListWant.Bullet, ListStep.RemoveThenApply)]
    [InlineData(2, ListWant.Number, ListStep.RemoveThenApply)]
    [InlineData(4, ListWant.Number, ListStep.RemoveThenApply)]
    public void Decide(int current, ListWant want, ListStep expected)
        => Assert.Equal(expected, ListToggle.Decide(current, want));
}
