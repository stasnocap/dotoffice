using DotOffice.Core;
using DotOffice.Xlsx;

namespace DotOffice.Tests.Xlsx;

public class XlsxOleObjectTests
{
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    private static Worksheet Read(string objects, string sheetRels, ConversionWarningList? warnings = null)
    {
        var png = PngTestEncoder.Encode(1, 1, 2, 8, [0, 0, 255]);
        var builder = new XlsxBuilder().AddSheet("S", "", "", "<legacyDrawing r:id=\"rId2\"/>" + objects)
            .AddPart("xl/worksheets/_rels/sheet1.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                $"<Relationship Id=\"rId2\" Type=\"{Rel}vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/>{sheetRels}</Relationships>")
            .AddPart("xl/drawings/vmlDrawing1.vml",
                "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">" +
                "<v:shape id=\"_x0000_s1025\" type=\"#_x0000_t75\"><v:imagedata o:relid=\"rId1\"/><x:ClientData ObjectType=\"Pict\"><x:Anchor>1, 4, 2, 8, 5, 0, 10, 2</x:Anchor></x:ClientData></v:shape></xml>")
            .AddPart("xl/drawings/_rels/vmlDrawing1.vml.rels",
                $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Rel}image\" Target=\"../media/ole.png\"/></Relationships>")
            .AddBinaryPart("xl/media/ole.png", png)
            .AddBinaryPart("xl/media/pr.png", png);
        return XlsxReader.Read(builder.BuildStream(), new XlsxReaderOptions { Warnings = warnings }).Sheets[0];
    }

    [Fact]
    public void An_embedded_object_is_printed_as_the_picture_of_its_VML_shape()
    {
        var sheet = Read("<oleObjects><oleObject progId=\"Package\" shapeId=\"1025\" r:id=\"rId3\"/></oleObjects>", "");
        var image = Assert.Single(sheet.Images);
        Assert.Equal((ImageAnchorKind.TwoCell, new AnchorPoint(1, 2, 3, 6), new AnchorPoint(5, 10, 0, 1.5)), (image.Anchor, image.From, image.To));
    }

    [Fact]
    public void The_Excel_2010_object_picture_wins_and_an_object_without_a_picture_is_reported()
    {
        var warnings = new ConversionWarningList();
        var objects = "<oleObjects>" +
            "<oleObject progId=\"Package\" shapeId=\"1025\" r:id=\"rId3\"><objectPr r:id=\"rId4\"><anchor>" +
            "<from><xdr:col xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">7</xdr:col><xdr:colOff xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">12700</xdr:colOff><xdr:row xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">3</xdr:row><xdr:rowOff xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">0</xdr:rowOff></from>" +
            "<to><xdr:col xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">9</xdr:col><xdr:colOff xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">0</xdr:colOff><xdr:row xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">6</xdr:row><xdr:rowOff xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">0</xdr:rowOff></to>" +
            "</anchor></objectPr></oleObject>" +
            "<oleObject progId=\"Package\" shapeId=\"1025\" r:id=\"rId3\"/>" +
            "<oleObject progId=\"Word.Document.12\" shapeId=\"1030\" r:id=\"rId5\"/></oleObjects>";
        var sheet = Read(objects, $"<Relationship Id=\"rId4\" Type=\"{Rel}image\" Target=\"../media/pr.png\"/>", warnings);
        var image = Assert.Single(sheet.Images);
        Assert.Equal((new AnchorPoint(7, 3, 1, 0), new AnchorPoint(9, 6, 0, 0)), (image.From, image.To));
        Assert.Contains(warnings.Warnings, w => w.Code == "xlsx.ole-object");
    }
}
