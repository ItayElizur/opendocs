using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class FocusReturnTests
    {
        [Theory]
        [InlineData(0, true, "EXCEL7", true)]    // a release taken from the queue, on the grid
        [InlineData(3, true, "EXCEL7", false)]   // a peek at the same release: Excel repeats it endlessly
        [InlineData(0, false, "EXCEL7", false)]  // a press, not a release
        [InlineData(0, true, "EXCEL6", false)]   // the cell editor, not the grid
        [InlineData(-1, true, "EXCEL7", false)]  // the hook's "pass it on" code
        public void ReleaseOnGrid_OnlyForARemovedReleaseOnTheGrid(int code, bool release, string cls, bool expected) =>
            Assert.Equal(expected, FocusReturn.ReleaseOnGrid(code, release, cls));

        [Theory]
        [InlineData(0, true)]
        [InlineData(3, false)]
        [InlineData(-1, false)]
        public void HookMessageIsNew_NotAPeek(int code, bool expected) => Assert.Equal(expected, FocusReturn.HookMessageIsNew(code));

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
