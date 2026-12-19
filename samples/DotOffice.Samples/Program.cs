using DotOffice;
using DotOffice.Samples;

// Usage:
//   DotOffice.Samples convert <input.docx|input.xlsx|input.pptx> <output.pdf> [--fonts <dir>] [--no-system-fonts]
//   DotOffice.Samples batch <input-dir> <output-dir> [--fonts <dir>] [--no-system-fonts]
//   DotOffice.Samples showcase <output.docx> [image.jpg]
//   DotOffice.Samples showcase-xlsx <output.xlsx>

switch (args.Length > 0 ? args[0] : "")
{
    case "convert" when args.Length >= 3:
        return await Convert(args[1], args[2], args[3..]);
    case "batch" when args.Length >= 3:
        return await Batch(args[1], args[2], args[3..]);
    case "showcase" when args.Length >= 2:
        ShowcaseDocx.Write(args[1], args.Length > 2 ? File.ReadAllBytes(args[2]) : null);
        Console.WriteLine($"Wrote {args[1]}");
        return 0;
    case "showcase-xlsx" when args.Length >= 2:
        ShowcaseXlsx.Write(args[1]);
        Console.WriteLine($"Wrote {args[1]}");
        return 0;
    default:
        return Usage();
}

static int Usage()
{
    Console.Error.WriteLine("Usage: DotOffice.Samples convert <input.docx|input.xlsx|input.pptx> <output.pdf> [--fonts <dir>] [--no-system-fonts]");
    Console.Error.WriteLine("       DotOffice.Samples batch <input-dir> <output-dir> [--fonts <dir>] [--no-system-fonts]");
    Console.Error.WriteLine("       DotOffice.Samples showcase <output.docx> [image.jpg]");
    Console.Error.WriteLine("       DotOffice.Samples showcase-xlsx <output.xlsx>");
    return 1;
}

static FontCollection? FontsFrom(string[] flags)
{
    for (int i = 0; i < flags.Length - 1; i++)
        if (flags[i] == "--fonts") return new FontCollection().AddDirectory(flags[i + 1]);
    return null;
}

// Converts every document in a folder, several at a time. One FontCollection is shared by all conversions (it is thread-safe and
// parses each font once); every conversion gets its own warning list. A file that cannot be converted is reported and skipped.
static async Task<int> Batch(string inputDir, string outputDir, string[] flags)
{
    var fonts = FontsFrom(flags);
    bool systemFonts = !flags.Contains("--no-system-fonts");
    Directory.CreateDirectory(outputDir);
    var files = Directory.EnumerateFiles(inputDir)
        .Where(f => DocumentConverter.TryGetFormat(f, out var format) && format != DocumentFormat.Pdf).ToList();
    int failed = 0;
    var sw = System.Diagnostics.Stopwatch.StartNew();
    await Parallel.ForEachAsync(files, async (file, ct) =>
    {
        var warnings = new ConversionWarningList();
        var output = Path.Combine(outputDir, Path.GetFileNameWithoutExtension(file) + ".pdf");
        try
        {
            await DocumentConverter.ConvertAsync(file, output, new ConvertOptions { Fonts = fonts, UseSystemFonts = systemFonts, Warnings = warnings }, ct);
            Console.WriteLine($"ok    {Path.GetFileName(file)} ({warnings.Warnings.Count} warnings)");
        }
        catch (Exception e) when (e is NotSupportedException or InvalidDataException or IOException)
        {
            Interlocked.Increment(ref failed);
            Console.WriteLine($"FAIL  {Path.GetFileName(file)}: {e.GetType().Name}: {e.Message}");
        }
    });
    Console.WriteLine($"{files.Count - failed} of {files.Count} converted in {sw.Elapsed.TotalSeconds:N1} s");
    return failed == 0 ? 0 : 2;
}

static async Task<int> Convert(string input, string output, string[] flags)
{
    var warnings = new ConversionWarningList();
    var fonts = FontsFrom(flags);

    var options = new ConvertOptions
    {
        Fonts = fonts,
        UseSystemFonts = !flags.Contains("--no-system-fonts"),
        Warnings = warnings,
    };
    var sw = System.Diagnostics.Stopwatch.StartNew();
    await DocumentConverter.ConvertAsync(input, output, options);
    Console.WriteLine($"Wrote {output} ({new FileInfo(output).Length:N0} bytes) in {sw.ElapsedMilliseconds} ms");
    foreach (var warning in warnings.Warnings) Console.WriteLine($"  warning {warning}");
    return 0;
}
