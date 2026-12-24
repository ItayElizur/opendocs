using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class ClosestPassageTests
    {
        [Fact]
        public void ReturnsTheExactStretchThatDiffersSlightly()
        {
            string text = "Hello Dana,\nwell done on the process.\nSome more notes: see below";
            Assert.Equal("well done on the process.\nSome more notes", TextAnchors.Closest(text, "well done on the process. Some  more notes"));
        }

        [Fact]
        public void UnrelatedTextGivesNothing()
        {
            Assert.Null(TextAnchors.Closest("Hello Dana", "quarterly budget review"));
            Assert.Null(TextAnchors.Closest("", "anything"));
        }
    }
}
