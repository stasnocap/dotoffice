using DotOffice.Core;
using DotOffice.Docx;
using DotOffice.Fonts;
using DotOffice.Layout;
using DotOffice.Binary;
using DotOffice.Converter;
using DotOffice.Odf;
using DotOffice.Pptx;
using DotOffice.Xlsx;

namespace DotOffice;

public enum DocumentFormat { Docx, Xlsx, Pptx, Pdf, Ods, Odt, Odp, Xls, Doc }

public sealed class ConvertOptions
{
    /// <summary>Fonts consulted before system fonts (for example bundled fonts).</summary>
    public FontCollection? Fonts { get; init; }

    /// <summary>Also look up fonts installed on the machine. Disable for fully reproducible output.</summary>
    public bool UseSystemFonts { get; init; } = true;

    /// <summary>Receives warnings about unsupported content and font substitutions.</summary>
    public IConversionWarningSink? Warnings { get; init; }

    /// <summary>Embed (subsetted) fonts in the PDF. Without embedding, viewers must have the fonts installed.</summary>
    public bool EmbedFonts { get; init; } = true;

    /// <summary>Upper bound on bytes decompressed from the input package (zip bomb guard).</summary>
    public long MaxUncompressedSize { get; init; } = 512L * 1024 * 1024;
}

public static class DocumentConverter
{
    public static async Task ConvertAsync(string inputPath, string outputPath, ConvertOptions? options = null, CancellationToken ct = default)
    {
        var from = FormatFromPath(inputPath);
        var to = FormatFromPath(outputPath);
        EnsureSupported(from, to);
        await using var input = File.OpenRead(inputPath);
        using var buffer = new MemoryStream();
        await ConvertAsync(input, buffer, from, to, options, ct).ConfigureAwait(false);
        // Only create the output once conversion succeeded.
        await using var output = File.Create(outputPath);
        buffer.Position = 0;
        await buffer.CopyToAsync(output, ct).ConfigureAwait(false);
    }

    public static async Task ConvertAsync(Stream input, Stream output, DocumentFormat from, DocumentFormat to,
        ConvertOptions? options = null, CancellationToken ct = default)
    {
        EnsureSupported(from, to);
        options ??= new ConvertOptions();

        Stream source = input;
        if (!input.CanSeek)
        {
            var copy = new MemoryStream();
            await input.CopyToAsync(copy, ct).ConfigureAwait(false);
            copy.Position = 0;
            source = copy;
        }

        var layout = Layout(source, from, options, ct);

        ct.ThrowIfCancellationRequested();
        using var pdf = new MemoryStream();
        new PdfRenderer(options.EmbedFonts, options.Warnings).Render(layout, pdf);
        pdf.Position = 0;
        await pdf.CopyToAsync(output, ct).ConfigureAwait(false);
    }

    /// <summary>Reads <paramref name="source"/> and lays it out into pages (the conversion without the PDF writer).</summary>
    internal static LayoutDocument Layout(Stream source, DocumentFormat from, ConvertOptions options, CancellationToken ct = default)
    {
        ct.ThrowIfCancellationRequested();
        LayoutDocument layout;
        if (from is DocumentFormat.Xlsx or DocumentFormat.Ods or DocumentFormat.Xls)
        {
            var workbook = from == DocumentFormat.Xls
                ? XlsReader.Read(source, new BinaryReaderOptions { Warnings = options.Warnings, MaxFileSize = options.MaxUncompressedSize })
                : from == DocumentFormat.Ods
                ? OdsReader.Read(source, new OdfReaderOptions { Warnings = options.Warnings, MaxTotalUncompressedSize = options.MaxUncompressedSize })
                : XlsxReader.Read(source, new XlsxReaderOptions
                {
                    Warnings = options.Warnings,
                    MaxTotalUncompressedSize = options.MaxUncompressedSize,
                });
            ct.ThrowIfCancellationRequested();
            layout = new SheetLayoutEngine(new LayoutOptions { Fonts = CreateResolver(options), Warnings = options.Warnings }).Layout(workbook, ct);
        }
        else if (from is DocumentFormat.Pptx or DocumentFormat.Odp)
        {
            var presentation = from == DocumentFormat.Odp
                ? OdpReader.Read(source, new OdfReaderOptions { Warnings = options.Warnings, MaxTotalUncompressedSize = options.MaxUncompressedSize })
                : PptxReader.Read(source, new PptxReaderOptions
                {
                    Warnings = options.Warnings,
                    MaxTotalUncompressedSize = options.MaxUncompressedSize,
                });
            ct.ThrowIfCancellationRequested();
            layout = new SheetLayoutEngine(new LayoutOptions { Fonts = CreateResolver(options), Warnings = options.Warnings }).Layout(presentation, ct);
        }
        else
        {
            var document = from == DocumentFormat.Doc
                ? DocReader.Read(source, new BinaryReaderOptions { Warnings = options.Warnings, MaxFileSize = options.MaxUncompressedSize })
                : from == DocumentFormat.Odt
                ? OdtReader.Read(source, new OdfReaderOptions { Warnings = options.Warnings, MaxTotalUncompressedSize = options.MaxUncompressedSize })
                : DocxReader.Read(source, new DocxReaderOptions
                {
                    Warnings = options.Warnings,
                    MaxTotalUncompressedSize = options.MaxUncompressedSize,
                });
            ct.ThrowIfCancellationRequested();
            layout = new LayoutEngine(new LayoutOptions { Fonts = CreateResolver(options), Warnings = options.Warnings }).Layout(document, ct);
        }

        return layout;
    }

    private static FontResolver CreateResolver(ConvertOptions options) => (options.Fonts, options.UseSystemFonts) switch
    {
        (null, true) => FontResolver.CreateDefault(),
        (not null, true) => FontResolver.CreateDefault(options.Fonts),
        (not null, false) => new FontResolver(options.Fonts),
        _ => throw new ArgumentException("UseSystemFonts is false but no Fonts provider was given.", nameof(options)),
    };

    private static void EnsureSupported(DocumentFormat from, DocumentFormat to)
    {
        if (from is not (DocumentFormat.Docx or DocumentFormat.Xlsx or DocumentFormat.Pptx or DocumentFormat.Ods or DocumentFormat.Odt or DocumentFormat.Odp or DocumentFormat.Xls or DocumentFormat.Doc) || to != DocumentFormat.Pdf)
            throw new NotSupportedException($"Conversion {from} -> {to} is not implemented yet.");
    }

    internal static DocumentFormat FormatFromPath(string path) =>
        Path.GetExtension(path).ToLowerInvariant() switch
        {
            // Macro-enabled files and templates are the same packages; the macros are not run.
            ".docx" or ".docm" or ".dotx" or ".dotm" => DocumentFormat.Docx,
            ".xlsx" or ".xlsm" or ".xltx" or ".xltm" => DocumentFormat.Xlsx,
            ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm" => DocumentFormat.Pptx,
            ".ods" or ".ots" or ".fods" => DocumentFormat.Ods,
            ".odt" or ".ott" or ".fodt" => DocumentFormat.Odt,
            ".odp" or ".otp" or ".fodp" => DocumentFormat.Odp,
            ".doc" or ".dot" => DocumentFormat.Doc,
            ".xls" or ".xlt" => DocumentFormat.Xls,
            ".pdf" => DocumentFormat.Pdf,
            var ext => throw new NotSupportedException($"Unknown format '{ext}'."),
        };
}