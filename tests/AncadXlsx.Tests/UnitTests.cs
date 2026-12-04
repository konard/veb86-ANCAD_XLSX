using AncadXlsx.Core.Internal;
using Xunit;

namespace AncadXlsx.Tests;

public class TagParserTests
{
    [Fact]
    public void ParsesZQueryStartWithAttributes()
    {
        Assert.True(TagParser.TryParseZQueryStart("<zquery source=\"Spec\" filter=\"Panel='{key}'\" sort='Name DESC' hideTags=true>", out var attributes));
        Assert.Equal("Spec", attributes["source"]);
        Assert.Equal("Panel='{key}'", attributes["filter"]);
        Assert.Equal("Name DESC", attributes["sort"]);
        Assert.Equal("true", attributes["HIDETAGS"]);
    }

    [Theory]
    [InlineData("</zquery>", true)]
    [InlineData(" </ZQuery> ", true)]
    [InlineData("<zquery>", false)]
    [InlineData("text", false)]
    public void RecognizesEndTag(string text, bool expected) => Assert.Equal(expected, TagParser.IsZQueryEnd(text));

    [Theory]
    [InlineData("true", true)]
    [InlineData("1", true)]
    [InlineData("Да", true)]
    [InlineData("false", false)]
    [InlineData("0", false)]
    [InlineData("нет", false)]
    [InlineData("maybe", null)]
    [InlineData(null, null)]
    public void ParsesBooleans(string? text, bool? expected) => Assert.Equal(expected, TagParser.ParseBool(text));
}

public class FormulaRewriterTests
{
    [Fact]
    public void RenamesTemplateSheetReferences()
    {
        var result = FormulaRewriter.Rewrite(
            "'<panel>Расчет'!D5+SUM('<panel>Расчет'!A1:A3)+Other!B1&\"<panel>Расчет\"",
            name => name == "<panel>Расчет" ? "ЩО-1Расчет" : null,
            literal => literal.Replace("<panel>", "ЩО-1"));

        Assert.Equal("'ЩО-1Расчет'!D5+SUM('ЩО-1Расчет'!A1:A3)+Other!B1&\"ЩО-1Расчет\"", result);
    }

    [Fact]
    public void ExpandsAreasEndingAtTemplateRow()
    {
        var result = FormulaRewriter.ExpandAreasEndingAt("SUM(E4:E4)+SUM($F$4:$F$4)+E3+SUM(E1:E2)", "Sheet", "Sheet", 4, 7);
        Assert.Equal("SUM(E4:E7)+SUM($F$4:$F$7)+E3+SUM(E1:E2)", result);
    }

    [Fact]
    public void ExpandsAreasOnOtherSheetOnlyWhenQualified()
    {
        var result = FormulaRewriter.ExpandAreasEndingAt("SUM(Data!E4:E4)+SUM(E4:E4)", "Summary", "Data", 4, 6);
        Assert.Equal("SUM(Data!E4:E6)+SUM(E4:E4)", result);
    }
}
