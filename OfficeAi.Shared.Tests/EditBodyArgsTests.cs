using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class EditBodyArgsTests
    {
        // (find, replace_with, insert, html, format, at)
        [Theory]
        [InlineData(true, true, false, false, false, null)]      // replace a passage
        [InlineData(true, false, false, true, false, null)]      // replace it with html
        [InlineData(true, false, false, false, true, null)]      // restyle it
        [InlineData(false, false, true, false, false, "start")]  // insert text
        [InlineData(false, false, false, true, false, "cursor")] // insert html
        public void GoodCombinations(bool find, bool rep, bool ins, bool html, bool fmt, string at)
            => Assert.Null(EditBodyArgs.Check(find, rep, ins, html, fmt, at));

        [Theory]
        [InlineData(true, true, false, true, false, null)]       // find with replace_with and html
        [InlineData(true, false, false, false, false, null)]     // find with nothing to do
        [InlineData(true, true, false, false, true, null)]       // find with replace_with and format
        [InlineData(true, false, true, false, false, "end")]     // find with insert
        [InlineData(false, false, true, true, false, "end")]     // insert and html together
        [InlineData(false, false, false, false, false, "end")]   // nothing at all
        [InlineData(false, false, false, true, true, "end")]     // format without find
        [InlineData(false, false, true, false, false, "middle")] // unknown at
        [InlineData(false, false, false, true, false, null)]     // no at
        public void BadCombinations(bool find, bool rep, bool ins, bool html, bool fmt, string at)
            => Assert.NotNull(EditBodyArgs.Check(find, rep, ins, html, fmt, at));
    }
}
