using System;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class ComIdentityTests
    {
        // A managed object has an IUnknown pointer too, so identity can be tested without Office.
        [Fact]
        public void Same_IsTrueForTheSameObjectAndFalseForAnother()
        {
            object a = new object(), b = new object();
            Assert.True(ComIdentity.Same(a, a));
            Assert.False(ComIdentity.Same(a, b));
        }

        [Fact]
        public void Same_IsFalseForNull()
        {
            Assert.False(ComIdentity.Same(null, new object()));
            Assert.False(ComIdentity.Same(new object(), null));
        }

        [Fact]
        public void SameOrUnknown_KeepsThePaneWhenTheLookupThrows()
        {
            Assert.True(ComIdentity.SameOrUnknown(new object(), () => { throw new InvalidOperationException("busy"); }));
        }

        [Fact]
        public void SameOrUnknown_KeepsThePaneWhenNothingWasRecorded()
        {
            Assert.True(ComIdentity.SameOrUnknown(null, () => new object()));
        }

        [Fact]
        public void SameOrUnknown_DetectsAChangedDocument()
        {
            object known = new object();
            Assert.True(ComIdentity.SameOrUnknown(known, () => known));
            Assert.False(ComIdentity.SameOrUnknown(known, () => new object()));
        }
    }
}
