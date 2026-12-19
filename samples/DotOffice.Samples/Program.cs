using DotOffice.Converter;
using DotOffice.Core;
using DotOffice.Fonts;
using DotOffice.Samples;

// Usage:
//   DotOffice.Samples convert <input.docx|input.xlsx|input.pptx> <output.pdf> [--fonts <dir>] [--no-system-fonts]
//   DotOffice.Samples showcase <output.docx> [image.jpg]
//   DotOffice.Samples showcase-xlsx <output.xlsx>

switch (args.Length > 0 ? args[0] : "")
{
    case "convert" when args.Length >= 3:
        return await Convert(args[1], args[2], args[3..]);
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
    Console.Error.WriteLine("       DotOffice.Samples showcase <output.docx> [image.jpg]");
    Console.Error.WriteLine("       DotOffice.Samples showcase-xlsx <output.xlsx>");
    return 1;
}

static async Task<int> Convert(string input, string output, string[] flags)
{
    var warnings = new ConversionWarningList();
    FontCollection? fonts = null;
    for (int i = 0; i < flags.Length; i++)
        if (flags[i] == "--fonts" && i + 1 < flags.Length) fonts = new FontCollection().AddDirectory(flags[++i]);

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
