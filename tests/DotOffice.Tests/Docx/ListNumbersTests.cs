using DotOffice.Docx;

namespace DotOffice.Tests.Docx;

public class ListNumbersTests
{
    [Theory]
    [InlineData(1, "cardinalText", "One")]
    [InlineData(15, "cardinalText", "Fifteen")]
    [InlineData(21, "cardinalText", "Twenty-one")]
    [InlineData(105, "cardinalText", "One hundred five")]
    [InlineData(2000, "cardinalText", "Two thousand")]
    [InlineData(1, "ordinalText", "First")]
    [InlineData(12, "ordinalText", "Twelfth")]
    [InlineData(20, "ordinalText", "Twentieth")]
    [InlineData(23, "ordinalText", "Twenty-third")]
    [InlineData(100, "ordinalText", "One hundredth")]
    [InlineData(255, "hex", "FF")]
    [InlineData(3, "ordinal", "3rd")]
    public void Formats_a_list_number(int value, string format, string expected) =>
        Assert.Equal(expected, ListNumbers.Format(value, format));
}
