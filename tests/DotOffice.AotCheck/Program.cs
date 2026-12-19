using DotOffice;

// Converts args[0] to args[1] from a Native AOT build.
var warnings = new ConversionWarningList();
await DocumentConverter.ConvertAsync(args[0], args[1], new ConvertOptions { Warnings = warnings });
Console.WriteLine($"Wrote {args[1]} ({new FileInfo(args[1]).Length:N0} bytes, {warnings.Warnings.Count} warnings)");
