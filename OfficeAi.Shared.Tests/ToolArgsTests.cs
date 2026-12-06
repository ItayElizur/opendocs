using System;
using System.Collections.Generic;
using System.Text.Json;
using Xunit;
using OfficeAi.Shared;

public class ToolArgsTests
{
    private static readonly Dictionary<string, string[]> Required = new Dictionary<string, string[]>
    {
        ["do_thing"] = new[] { "a", "b" },
    };

    private static JsonElement Parse(string json) => JsonDocument.Parse(json).RootElement;

    [Theory]
    [InlineData("{}")]
    [InlineData("{\"query\":\"\"}")]
    [InlineData("{\"query\":\"  \"}")]
    [InlineData("{\"query\":5}")]
    [InlineData("[]")]
    public void RequiredString_MissingBlankOrNotAString_Throws(string json)
    {
        Assert.Throws<ArgumentException>(() => ToolArgs.RequiredString(Parse(json), "query"));
    }

    [Fact]
    public void RequiredString_ReturnsTheValue()
    {
        Assert.Equal("dana", ToolArgs.RequiredString(Parse("{\"query\":\"dana\"}"), "query"));
    }

    [Theory]
    [InlineData("{}", 10)]
    [InlineData("{\"limit\":3}", 3)]
    [InlineData("{\"limit\":2.5}", 10)]
    [InlineData("{\"limit\":\"3\"}", 10)]
    [InlineData("[]", 10)]
    public void OptionalInt_FallsBackToTheDefault(string json, int expected)
    {
        Assert.Equal(expected, ToolArgs.OptionalInt(Parse(json), "limit", 10));
    }

    [Fact]
    public void ValidateRequired_UnknownKind_IsASilentNoOp()
    {
        // Deliberate current behavior: a kind with no entry in RequiredFields
        // is simply not validated, rather than treated as an error.
        ToolArgs.ValidateRequired("no_such_kind", Parse("{}"), Required, "Command");
    }

    [Fact]
    public void ValidateRequired_AllFieldsPresent_Passes()
    {
        ToolArgs.ValidateRequired("do_thing", Parse("{\"a\":1,\"b\":2}"), Required, "Command");
    }

    [Fact]
    public void ValidateRequired_MissingField_ThrowsWithExactMessageAndNoun()
    {
        var ex = Assert.Throws<ArgumentException>(() =>
            ToolArgs.ValidateRequired("do_thing", Parse("{\"a\":1}"), Required, "Command"));
        Assert.Equal("Command \"do_thing\" is missing required field \"b\".", ex.Message);
    }

    [Fact]
    public void ValidateRequired_UsesTheGivenNoun()
    {
        var ex = Assert.Throws<ArgumentException>(() =>
            ToolArgs.ValidateRequired("do_thing", Parse("{\"a\":1}"), Required, "Operation"));
        Assert.StartsWith("Operation ", ex.Message);
    }

    [Fact]
    public void ValidateRequired_NullValue_PassesWhenNoNonNullFieldsGiven()
    {
        // Matches Excel's call: no nonNullFields table at all, so a present-
        // but-null field passes - this is set_cell's "value: null clears the
        // cell" behavior, and it must stay bit-for-bit identical.
        ToolArgs.ValidateRequired("do_thing", Parse("{\"a\":1,\"b\":null}"), Required, "Operation");
    }

    [Fact]
    public void ValidateRequired_NullValue_ThrowsWhenFieldIsOptedIntoNonNull()
    {
        var nonNull = new Dictionary<string, string[]> { ["do_thing"] = new[] { "b" } };
        var ex = Assert.Throws<ArgumentException>(() =>
            ToolArgs.ValidateRequired("do_thing", Parse("{\"a\":1,\"b\":null}"), Required, "Command", nonNull));
        Assert.Equal("Command \"do_thing\" requires a non-null value for field \"b\".", ex.Message);
    }

    [Fact]
    public void ValidateRequired_FalseValue_StillPasses_EvenWhenFieldIsOptedIntoNonNull()
    {
        // The regression this design exists to prevent: false is falsy but
        // present and valid - only an explicit JSON null is rejected.
        var nonNull = new Dictionary<string, string[]> { ["do_thing"] = new[] { "b" } };
        ToolArgs.ValidateRequired("do_thing", Parse("{\"a\":1,\"b\":false}"), Required, "Command", nonNull);
    }

    [Fact]
    public void ValidateRequired_NullValue_PassesWhenFieldNotListedInNonNullFields()
    {
        var nonNull = new Dictionary<string, string[]> { ["do_thing"] = new[] { "a" } }; // "b" not listed
        ToolArgs.ValidateRequired("do_thing", Parse("{\"a\":1,\"b\":null}"), Required, "Command", nonNull);
    }

    [Fact]
    public void ValidateKnownFields_KnownSet_Passes()
    {
        var known = new HashSet<string> { "bold", "italic" };
        var fields = new HashSet<string> { "bold" };
        ToolArgs.ValidateKnownFields(fields, known, "updateTextStyle");
    }

    [Fact]
    public void ValidateKnownFields_UnknownField_ThrowsListingValidFields()
    {
        var known = new HashSet<string> { "bold", "italic" };
        var fields = new HashSet<string> { "bogus" };
        var ex = Assert.Throws<ArgumentException>(() => ToolArgs.ValidateKnownFields(fields, known, "updateTextStyle"));
        Assert.Contains("bold", ex.Message);
        Assert.Contains("italic", ex.Message);
        Assert.Contains("bogus", ex.Message);
    }

    [Fact]
    public void OptionalFloat_ReadsNumbersAndTreatsEverythingElseAsAbsent()
    {
        var input = Parse("{\"n\": 2.5, \"s\": \"7\", \"z\": null}");
        Assert.Equal(2.5f, ToolArgs.OptionalFloat(input, "n"));
        Assert.Null(ToolArgs.OptionalFloat(input, "s"));
        Assert.Null(ToolArgs.OptionalFloat(input, "z"));
        Assert.Null(ToolArgs.OptionalFloat(input, "missing"));
    }
}
