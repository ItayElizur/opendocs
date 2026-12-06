using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class ExcelEditHintTests
    {
        [Theory]
        [InlineData("set_cell: ERROR - Exception from HRESULT: 0x800A03EC")]
        [InlineData("Exception from HRESULT: 0x800AC472")]
        public void AddsTheHintToThoseErrorsWhileACellIsBeingEdited(string output) =>
            Assert.EndsWith(ExcelEditHint.Text, ExcelEditHint.Add(output, true));

        [Fact]
        public void LeavesTheOutputAloneWhenNoCellIsBeingEdited() =>
            Assert.Equal("set_cell: ERROR - Exception from HRESULT: 0x800A03EC", ExcelEditHint.Add("set_cell: ERROR - Exception from HRESULT: 0x800A03EC", false));

        [Fact]
        public void LeavesOtherOutputAlone()
        {
            Assert.Equal("done", ExcelEditHint.Add("done", true));
            Assert.Null(ExcelEditHint.Add(null, true));
        }
    }
}
