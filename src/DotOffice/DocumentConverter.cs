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

/// <summary>A document format, for <see cref="DocumentConverter"/>.</summary>
public enum DocumentFormat
{
    /// <summary>Word document (.docx, .docm, .dotx, .dotm).</summary>
    Docx,
    /// <summary>Excel workbook (.xlsx, .xlsm, .xltx, .xltm).</summary>
    Xlsx,
    /// <summary>PowerPoint presentation (.pptx, .pptm, .potx, .potm, .ppsx, .ppsm).</summary>
    Pptx,
    /// <summary>PDF; the only output format.</summary>
    Pdf,
    /// <summary>OpenDocument spreadsheet (.ods, .ots, .fods).</summary>
    Ods,
    /// <summary>OpenDocument text (.odt, .ott, .fodt).</summary>
    Odt,
    /// <summary>OpenDocument presentation (.odp, .otp, .fodp).</summary>
    Odp,
    /// <summary>Excel 97-2003 workbook (.xls, .xlt).</summary>
    Xls,
    /// <summary>Word 97-2003 document (.doc, .dot).</summary>
    Doc,
}

/// <summary>Options for <see cref="DocumentConverter"/>. The defaults suit most uses; the limits guard against hostile input.</summary>
public sealed class ConvertOptions
{
    /// <summary>Fonts consulted before installed fonts, for example fonts shipped with the application. Null means none.</summary>
    public FontCollection? Fonts { get; init; }

    /// <summary>
    /// Also use the fonts installed on the machine (default true). Set to false, with <see cref="Fonts"/>, for output that is
    /// the same on every machine.
    /// </summary>
    public bool UseSystemFonts { get; init; } = true;

    /// <summary>Receives warnings about content that is not supported or approximated, and about substituted fonts.</summary>
    public IConversionWarningSink? Warnings { get; init; }

    /// <summary>Embed the fonts used (subsetted) in the PDF (default true). Without them, viewers must have the fonts installed.</summary>
    public bool EmbedFonts { get; init; } = true;

    /// <summary>
    /// Most bytes the input may hold once decompressed, in total (default 512 MiB): a guard against zip bombs. Larger input
    /// throws <see cref="InvalidDataException"/>.
    /// </summary>
    public long MaxUncompressedSize { get; init; } = 512L * 1024 * 1024;

    /// <summary>Most pages the output may have (default 10,000). A document that lays out to more throws <see cref="InvalidDataException"/>.</summary>
    public int MaxPages { get; init; } = 10_000;

    internal void Validate()
    {
        if (MaxUncompressedSize <= 0) throw new ArgumentOutOfRangeException(nameof(MaxUncompressedSize), MaxUncompressedSize, "Must be positive.");
        if (MaxPages <= 0) throw new ArgumentOutOfRangeException(nameof(MaxPages), MaxPages, "Must be positive.");
        if (!UseSystemFonts && Fonts is null) throw new ArgumentException("UseSystemFonts is false but no Fonts were given.", nameof(Fonts));
    }
}

/// <summary>
/// Converts office documents to PDF. Methods are thread-safe: conversions may run in parallel, each with its own streams.
/// </summary>
/// <remarks>
/// Conversion is CPU-bound and runs on the calling thread; the methods are asynchronous only where they read and write
/// streams. To bound the time spent on one document, pass a token from <c>new CancellationTokenSource(timeout)</c>.
/// </remarks>
public static class DocumentConverter
{
    /// <summary>Converts the file at <paramref name="inputPath"/> to <paramref name="outputPath"/>; the extensions give the formats.</summary>
    /// <param name="inputPath">The document to convert; its extension gives the format (see <see cref="DocumentFormat"/>).</param>
    /// <param name="outputPath">Where to write the PDF. It is written only when the conversion succeeds.</param>
    /// <param name="options">Options, or null for the defaults.</param>
    /// <param name="ct">Cancels the conversion.</param>
    /// <exception cref="ArgumentNullException">A path is null.</exception>
    /// <exception cref="ArgumentException">An option is out of range.</exception>
    /// <exception cref="NotSupportedException">
    /// An extension is unknown, the output is not PDF, or the input is password-protected or a format version that is not
    /// supported (Word 6/95, Excel 5/95, PowerPoint 97-2003).
    /// </exception>
    /// <exception cref="InvalidDataException">The input is damaged, is not in the format its extension says, or exceeds a limit of <paramref name="options"/>.</exception>
    /// <exception cref="OperationCanceledException"><paramref name="ct"/> was cancelled.</exception>
    /// <exception cref="IOException">Reading the input or writing the output failed.</exception>
    public static async Task ConvertAsync(string inputPath, string outputPath, ConvertOptions? options = null, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(inputPath);
        ArgumentNullException.ThrowIfNull(outputPath);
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

    /// <summary>Converts the document read from <paramref name="input"/> and writes the result to <paramref name="output"/>.</summary>
    /// <param name="input">The document, read from its current position. Streams that cannot seek are first copied to memory.</param>
    /// <param name="output">Receives the PDF, written only when the conversion succeeds. Neither stream is closed.</param>
    /// <param name="from">The input format.</param>
    /// <param name="to">The output format; only <see cref="DocumentFormat.Pdf"/>.</param>
    /// <param name="options">Options, or null for the defaults.</param>
    /// <param name="ct">Cancels the conversion.</param>
    /// <exception cref="ArgumentNullException">A stream is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="input"/> cannot be read, <paramref name="output"/> cannot be written, or an option is out of range.</exception>
    /// <exception cref="NotSupportedException">
    /// <paramref name="to"/> is not PDF, <paramref name="from"/> is PDF, or the input is password-protected or a format
    /// version that is not supported (Word 6/95, Excel 5/95, PowerPoint 97-2003).
    /// </exception>
    /// <exception cref="InvalidDataException">The input is damaged, is not in the format <paramref name="from"/>, or exceeds a limit of <paramref name="options"/>.</exception>
    /// <exception cref="OperationCanceledException"><paramref name="ct"/> was cancelled.</exception>
    /// <exception cref="IOException">Reading or writing a stream failed.</exception>
    public static async Task ConvertAsync(Stream input, Stream output, DocumentFormat from, DocumentFormat to,
        ConvertOptions? options = null, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(output);
        if (!input.CanRead) throw new ArgumentException("The input stream cannot be read.", nameof(input));
        if (!output.CanWrite) throw new ArgumentException("The output stream cannot be written.", nameof(output));
        EnsureSupported(from, to);
        options ??= new ConvertOptions();
        options.Validate();

        Stream source = input;
        if (!input.CanSeek)
        {
            var copy = new MemoryStream();
            var chunk = new byte[81920];
            int n;
            while ((n = await input.ReadAsync(chunk, ct).ConfigureAwait(false)) > 0)
            {
                if (copy.Length + n > options.MaxUncompressedSize)
                    throw new InvalidDataException($"The input is larger than {options.MaxUncompressedSize} bytes (ConvertOptions.MaxUncompressedSize).");
                copy.Write(chunk, 0, n);
            }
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
        from = Sniff(source, from, options);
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
            layout = new SheetLayoutEngine(new LayoutOptions { Fonts = CreateResolver(options), Warnings = options.Warnings, MaxPages = options.MaxPages }).Layout(workbook, ct);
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
            layout = new SheetLayoutEngine(new LayoutOptions { Fonts = CreateResolver(options), Warnings = options.Warnings, MaxPages = options.MaxPages }).Layout(presentation, ct);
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
            layout = new LayoutEngine(new LayoutOptions { Fonts = CreateResolver(options), Warnings = options.Warnings, MaxPages = options.MaxPages }).Layout(document, ct);
        }

        return layout;
    }

    /// <summary>
    /// Checks the first bytes against the stated format. An Office Open XML name on a compound (OLE) file is either a
    /// password-protected file, which Office stores as an encrypted package inside a compound file, or a 97-2003 file with
    /// the wrong extension; a 97-2003 name on a zip package is an Office Open XML file. Both are read as what they are.
    /// Formats Office opens but DotOffice does not read (Word 1/2, RTF, Excel 2-4, XML spreadsheets) are reported as such.
    /// </summary>
    private static DocumentFormat Sniff(Stream source, DocumentFormat from, ConvertOptions options)
    {
        if (from is not (DocumentFormat.Docx or DocumentFormat.Xlsx or DocumentFormat.Pptx or DocumentFormat.Doc or DocumentFormat.Xls)) return from;
        Span<byte> header = stackalloc byte[8];
        long start = source.Position;
        int read = source.ReadAtLeast(header, header.Length, throwOnEndOfStream: false);
        source.Position = start;
        header = header[..read];

        if (from is DocumentFormat.Doc or DocumentFormat.Xls)
        {
            if (header.StartsWith("PK\u0003\u0004"u8)) return from == DocumentFormat.Doc ? DocumentFormat.Docx : DocumentFormat.Xlsx;
            if (CompoundFile.HasSignature(header)) return from;
            if (header.StartsWith("{\\rtf"u8)) throw new NotSupportedException("RTF documents are not supported.");
            if (from == DocumentFormat.Doc && read >= 2 && header[1] == 0xA5 && header[0] is 0x9B or 0xDB or 0xDC)
                throw new NotSupportedException("Word 2.0 and earlier documents are not supported.");
            if (from == DocumentFormat.Xls && read >= 2 && header[1] is 0x00 or 0x02 or 0x04 && header[0] == 0x09)
                throw new NotSupportedException("Excel 4.0 and earlier (BIFF2-4) workbooks are not supported.");
            if (from == DocumentFormat.Xls && header.StartsWith("<?xml"u8))
                throw new NotSupportedException("XML Spreadsheet 2003 files are not supported.");
            return from; // a bare BIFF8 stream is read by XlsReader; anything else is rejected there as damaged
        }

        if (!CompoundFile.HasSignature(header)) return from;
        var file = new CompoundFile(source, new BinaryReaderOptions { MaxFileSize = options.MaxUncompressedSize });
        source.Position = start;
        if (file.Contains("EncryptedPackage"))
            throw new NotSupportedException("The document is password-protected (encrypted); remove the password and convert it again.");
        if (file.Contains("WordDocument")) return DocumentFormat.Doc;
        if (file.Contains("Workbook") || file.Contains("Book")) return DocumentFormat.Xls;
        if (file.Contains("PowerPoint Document")) throw new NotSupportedException("PowerPoint 97-2003 (.ppt) presentations are not supported.");
        throw new InvalidDataException($"The input is a compound (OLE) file, not a {from} package.");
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

    /// <summary>
    /// The format a file name's extension stands for, as <see cref="ConvertAsync(string, string, ConvertOptions?, CancellationToken)"/>
    /// reads it: for example the name of an uploaded file, to pass to the stream overload. The content is not looked at.
    /// </summary>
    /// <param name="fileName">A file name or path, such as <c>report.docx</c>.</param>
    /// <param name="format">The format, when the method returns true.</param>
    /// <returns>Whether the extension is one DotOffice knows.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="fileName"/> is null.</exception>
    public static bool TryGetFormat(string fileName, out DocumentFormat format)
    {
        ArgumentNullException.ThrowIfNull(fileName);
        var known = FormatOf(Path.GetExtension(fileName).ToLowerInvariant());
        format = known ?? default;
        return known is not null;
    }

    internal static DocumentFormat FormatFromPath(string path) =>
        FormatOf(Path.GetExtension(path).ToLowerInvariant()) ?? throw new NotSupportedException($"Unknown format '{Path.GetExtension(path)}'.");

    private static DocumentFormat? FormatOf(string extension) =>
        extension switch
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
            _ => null,
        };
}