using DotOffice.Tests.Binary;

namespace DotOffice.Tests;

/// <summary>The documented exceptions and limits of the public API.</summary>
public class ConverterContractTests
{
    private static readonly FontCollection Fonts = new FontCollection().AddFile(TestAssets.Path("NotoSans-Regular.ttf"));
    private static readonly ConvertOptions Options = new() { Fonts = Fonts, UseSystemFonts = false };

    private static string Corpus(string name) => Path.Combine(AppContext.BaseDirectory, "Corpus", "Files", name);

    private static Task Convert(byte[] input, DocumentFormat from, ConvertOptions? options = null, CancellationToken ct = default) =>
        DocumentConverter.ConvertAsync(new MemoryStream(input), new MemoryStream(), from, DocumentFormat.Pdf, options ?? Options, ct);

    [Fact]
    public async Task Null_arguments_throw_ArgumentNullException()
    {
        await Assert.ThrowsAsync<ArgumentNullException>(() => DocumentConverter.ConvertAsync(null!, "out.pdf"));
        await Assert.ThrowsAsync<ArgumentNullException>(() => DocumentConverter.ConvertAsync("in.docx", null!));
        await Assert.ThrowsAsync<ArgumentNullException>(() => DocumentConverter.ConvertAsync(null!, new MemoryStream(), DocumentFormat.Docx, DocumentFormat.Pdf));
        await Assert.ThrowsAsync<ArgumentNullException>(() => DocumentConverter.ConvertAsync(new MemoryStream(), null!, DocumentFormat.Docx, DocumentFormat.Pdf));
        Assert.Throws<ArgumentNullException>(() => new FontCollection().Add((byte[])null!));
    }

    [Fact]
    public async Task Options_out_of_range_throw_ArgumentException()
    {
        var input = File.ReadAllBytes(Corpus("poi_test-data_document_Lists.doc"));
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => Convert(input, DocumentFormat.Doc, new ConvertOptions { Fonts = Fonts, UseSystemFonts = false, MaxPages = 0 }));
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => Convert(input, DocumentFormat.Doc, new ConvertOptions { Fonts = Fonts, UseSystemFonts = false, MaxUncompressedSize = -1 }));
        await Assert.ThrowsAsync<ArgumentException>(() => Convert(input, DocumentFormat.Doc, new ConvertOptions { UseSystemFonts = false }));
    }

    [Fact]
    public async Task Streams_that_cannot_be_read_or_written_throw_ArgumentException()
    {
        var closed = new MemoryStream();
        closed.Dispose();
        await Assert.ThrowsAsync<ArgumentException>(() => DocumentConverter.ConvertAsync(closed, new MemoryStream(), DocumentFormat.Docx, DocumentFormat.Pdf));
        await Assert.ThrowsAsync<ArgumentException>(() => DocumentConverter.ConvertAsync(new MemoryStream(), new MemoryStream([], writable: false), DocumentFormat.Docx, DocumentFormat.Pdf));
    }

    [Fact]
    public async Task Unsupported_conversions_and_extensions_throw_NotSupportedException()
    {
        await Assert.ThrowsAsync<NotSupportedException>(() => DocumentConverter.ConvertAsync(new MemoryStream(), new MemoryStream(), DocumentFormat.Pdf, DocumentFormat.Pdf));
        await Assert.ThrowsAsync<NotSupportedException>(() => DocumentConverter.ConvertAsync(new MemoryStream(), new MemoryStream(), DocumentFormat.Docx, DocumentFormat.Xlsx));
        await Assert.ThrowsAsync<NotSupportedException>(() => DocumentConverter.ConvertAsync("in.rtf", "out.pdf"));
    }

    [Theory]
    [InlineData(DocumentFormat.Docx)]
    [InlineData(DocumentFormat.Xlsx)]
    [InlineData(DocumentFormat.Pptx)]
    [InlineData(DocumentFormat.Doc)]
    [InlineData(DocumentFormat.Xls)]
    public async Task Password_protected_files_throw_NotSupportedException(DocumentFormat format)
    {
        // Office stores an encrypted file of any format as a compound file with EncryptionInfo and EncryptedPackage streams.
        var encrypted = DocReaderTests.Cfb(("EncryptionInfo", new byte[64]), ("EncryptedPackage", new byte[600]));
        var e = await Assert.ThrowsAsync<NotSupportedException>(() => Convert(encrypted, format));
        Assert.Contains("password", e.Message);
    }

    [Fact]
    public async Task A_97_2003_file_with_an_Office_Open_XML_extension_is_read_as_what_it_is()
    {
        var doc = File.ReadAllBytes(Corpus("poi_test-data_document_Lists.doc"));
        using var output = new MemoryStream();
        await DocumentConverter.ConvertAsync(new MemoryStream(doc), output, DocumentFormat.Docx, DocumentFormat.Pdf, Options);
        Assert.True(output.Length > 1000);
    }

    [Theory]
    [InlineData(DocumentFormat.Docx)]
    [InlineData(DocumentFormat.Xlsx)]
    [InlineData(DocumentFormat.Odt)]
    [InlineData(DocumentFormat.Doc)]
    [InlineData(DocumentFormat.Xls)]
    public async Task Garbage_throws_InvalidDataException(DocumentFormat format)
    {
        var garbage = new byte[4096];
        new Random(1).NextBytes(garbage);
        await Assert.ThrowsAsync<InvalidDataException>(() => Convert(garbage, format));
    }

    [Theory]
    [InlineData("lo_sw_qa_extras_ooxmlexport_data_tdf95033.docx", DocumentFormat.Docx)]
    [InlineData("lo_sc_qa_unit_data_xlsx_tdf139934.xlsx", DocumentFormat.Xlsx)]
    [InlineData("lo_duplicate-undo.odp", DocumentFormat.Odp)]
    public async Task More_pages_than_MaxPages_throw_InvalidDataException(string name, DocumentFormat format)
    {
        var input = File.ReadAllBytes(Corpus(name));
        await Convert(input, format, new ConvertOptions { Fonts = Fonts, UseSystemFonts = false, MaxPages = 100 });
        var e = await Assert.ThrowsAsync<InvalidDataException>(() => Convert(input, format, new ConvertOptions { Fonts = Fonts, UseSystemFonts = false, MaxPages = 1 }));
        Assert.Contains("MaxPages", e.Message);
    }

    [Fact]
    public async Task A_stream_that_cannot_seek_is_bounded_by_MaxUncompressedSize()
    {
        var input = new NonSeekable(new byte[100_000]);
        var e = await Assert.ThrowsAsync<InvalidDataException>(() => DocumentConverter.ConvertAsync(input, new MemoryStream(), DocumentFormat.Docx, DocumentFormat.Pdf,
            new ConvertOptions { Fonts = Fonts, UseSystemFonts = false, MaxUncompressedSize = 10_000 }));
        Assert.Contains("MaxUncompressedSize", e.Message);
    }

    [Fact]
    public async Task Cancellation_throws_OperationCanceledException()
    {
        var input = File.ReadAllBytes(Corpus("poi_test-data_document_Lists.doc"));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Convert(input, DocumentFormat.Doc, ct: new CancellationToken(canceled: true)));
    }

    [Fact]
    public void A_damaged_font_throws_InvalidDataException()
    {
        var font = File.ReadAllBytes(TestAssets.Path("NotoSans-Regular.ttf"))[..2000];
        Assert.Throws<InvalidDataException>(() => new FontCollection().Add(font));
        Assert.Throws<InvalidDataException>(() => new FontCollection().Add(new byte[] { 1, 2, 3 }));
    }

    private sealed class NonSeekable(byte[] data) : MemoryStream(data)
    {
        public override bool CanSeek => false;
    }
}
