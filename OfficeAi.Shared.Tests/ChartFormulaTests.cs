using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class ChartFormulaTests
    {
        [Theory]
        [InlineData("=SERIES(Sheet1!$B$1,Sheet1!$A$2:$A$6,Sheet1!$B$2:$B$6,1)", "Sheet1!$A$2:$A$6")]
        [InlineData("=SERIES(\"Extra\",,Sheet1!$B$2:$B$6,3)", null)]                                  // a series with no categories
        [InlineData("=SERIES('Q1, Q2'!$B$1,'Q1, Q2'!$A$2:$A$6,'Q1, Q2'!$B$2:$B$6,1)", "'Q1, Q2'!$A$2:$A$6")] // a comma inside a sheet name
        [InlineData("=SERIES(\"a, b\",Sheet1!$A$2:$A$6,Sheet1!$B$2:$B$6,1)", "Sheet1!$A$2:$A$6")]       // a comma inside a literal name
        [InlineData("=SERIES(,Sheet1!$A$2:$A$6,Sheet1!$B$2:$B$6,1)", "Sheet1!$A$2:$A$6")]
        [InlineData("", null)]
        [InlineData(null, null)]
        [InlineData("not a formula", null)]
        public void CategoryReference_IsTheSecondArgument(string formula, string expected) =>
            Assert.Equal(expected, ChartFormula.CategoryReference(formula));
    }
}
