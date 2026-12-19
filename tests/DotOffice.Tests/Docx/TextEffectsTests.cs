using DotOffice.Core;
using DotOffice.Docx;
using DotOffice.Pdf;
using static DotOffice.Tests.Docx.DocxBuilder;

namespace DotOffice.Tests.Docx;

public class TextEffectsTests
{
    [Fact]
    public void Word_2010_text_fill_and_outline_are_read_with_their_theme_colors()
    {
        const string effects = """
            <w:color w:val="E7E6E6"/>
            <w14:textOutline w14:w="25400"><w14:solidFill><w14:srgbClr w14:val="1F3864"/></w14:solidFill></w14:textOutline>
            <w14:textFill><w14:solidFill><w14:srgbClr w14:val="FF0000"><w14:lumMod w14:val="50000"/></w14:srgbClr></w14:solidFill></w14:textFill>
            """;
        var doc = DocxReader.Read(new DocxBuilder { Body = P(R("a", effects) + R("b", "<w14:textFill><w14:noFill/></w14:textFill>")) }.BuildStream());
        var runs = ((Paragraph)doc.Sections[0].Blocks[0]).Inlines.Select(i => i.Properties).ToList();

        Assert.Equal(new Color(128, 0, 0), runs[0].Color);
        Assert.Equal(new TextStroke(new Color(0x1F, 0x38, 0x64), 2), runs[0].TextOutline);
        Assert.False(runs[0].NoTextFill);
        Assert.True(runs[1].NoTextFill);
        Assert.Null(runs[1].TextOutline);
    }

    [Theory]
    [InlineData(0, false, false, "")]
    [InlineData(2, false, false, "2 Tr 2 w ")]
    [InlineData(2, true, false, "1 Tr 2 w ")]
    [InlineData(0, true, false, "3 Tr ")]
    [InlineData(0, false, true, "2 Tr 0.3 w ")]
    public void The_text_render_mode_fills_strokes_or_hides_the_glyphs(double outline, bool noFill, bool fakeBold, string expected) =>
        Assert.Equal(expected, new TextStyle(FakeBold: fakeBold, OutlineWidth: outline, NoFill: noFill).RenderMode(10));
}
