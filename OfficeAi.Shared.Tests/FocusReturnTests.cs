using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class FocusReturnTests
    {
        [Fact]
        public void ClickingTheDocumentDoesNotMoveFocusBack()
        {
            bool away = false;
            Assert.Equal(FocusReturnStep.Stop, FocusReturn.Next(true, ref away));
        }

        [Fact]
        public void WhileAnotherProgramIsInFrontItKeepsWaiting()
        {
            bool away = false;
            Assert.Equal(FocusReturnStep.Wait, FocusReturn.Next(false, ref away));
            Assert.Equal(FocusReturnStep.Wait, FocusReturn.Next(false, ref away));
            Assert.True(away);
        }

        [Fact]
        public void ComingBackAfterBeingAwayRestoresFocus()
        {
            bool away = false;
            FocusReturn.Next(false, ref away);
            Assert.Equal(FocusReturnStep.Restore, FocusReturn.Next(true, ref away));
        }

        [Fact]
        public void AClickInsideTheWindowAfterBeingAwayDoesNotStealFocus()
        {
            bool away = false;
            FocusReturn.Next(false, ref away);
            Assert.Equal(FocusReturnStep.Stop, FocusReturn.Next(true, ref away, true));
        }

        [Theory]
        [InlineData("EXCEL7", true, true)]     // the bug: click on the grid while the pane holds focus
        [InlineData("EXCEL7", false, false)]   // focus is already in Excel
        [InlineData("EXCEL6", true, false)]    // the cell editor / formula bar take focus themselves
        [InlineData("Chrome_RenderWidgetHostHWND", true, false)] // a click inside the pane keeps its focus
        [InlineData("", true, false)]
        public void OnlyAClickOnTheGridWhilePaneHasFocusMovesFocusToTheSheet(string cls, bool paneFocus, bool expected) =>
            Assert.Equal(expected, FocusReturn.ClickShouldMoveFocusToSheet(cls, paneFocus));
    }
}
