# DotOffice

Pure managed .NET library for converting office documents — no LibreOffice, no native binaries, MIT licensed.

> **Status:** preview. DOCX, XLSX and PPTX to PDF are usable. The API may still change before 1.0.

```
dotnet add package DotOffice --prerelease
```

```csharp
using DotOffice;

await DocumentConverter.ConvertAsync("invoice.docx", "invoice.pdf");

// Streams, bundled fonts and warnings:
await DocumentConverter.ConvertAsync(input, output, DocumentFormat.Xlsx, DocumentFormat.Pdf, new ConvertOptions
{
    Fonts = myFonts,            // consulted before installed fonts
    UseSystemFonts = false,     // reproducible output
    Warnings = myWarningSink,   // unsupported content, font substitutions
});
```

## Support

Formats marked *preview* below are not covered by the 1.0 compatibility promise: their output may change in a minor release as support grows.

| Input | State |
|---|---|
| DOCX | Usable: styles, lists, tables, headers/footers, images, fields, floats, columns, footnotes, charts, complex scripts (bidi, Indic, Southeast Asian) |
| XLSX | Usable: cell styles, number formats, merges, page setup, print areas and titles, breaks, headers/footers, charts |
| PPTX | Usable: slide/layout/master inheritance, shapes and text, bullets and fields, tables, charts, SmartArt, pictures, OLE and media previews, shadows, hyperlinks |
| ODS | *Preview*. First version: cached cell values, number/date formats, cell styles (font, fill, borders, alignment), merges, column widths and row heights, hidden sheets/rows/columns, page size, margins and scaling. Also headers and footers (regions, page number, page count, sheet name) and print ranges. Not yet: formulas without cached values, drawings, images, charts, comments |
| ODT | *Preview*. First version: paragraphs and headings with styles and inheritance, spans, white-space rules, lists (bullets, numbers, indents), tables (spans, widths, borders, shading), pictures and text boxes (inline and floating), hyperlinks and bookmarks, footnotes, page number fields, page size and margins, headers and footers. Also tab stops and page-style changes (a new section where a paragraph or table names another page style; a first-page style is read as the style that follows it). Not yet: text sections, outline numbering of headings, drawing shapes, charts, columns, tracked changes |
| ODP | *Preview*. First version: slide size and master-page objects (footer, date and slide number follow the page's display flags), backgrounds (color, gradient, picture), text frames with outline levels, bullets and numbering, tables (template styles, spans, borders), pictures with cropping, rectangles, ellipses, lines and connectors with arrowheads, polygons, simple custom-shape presets and paths, fills (solid, gradient, picture, hatch), outlines, shadows, rotation. Not yet: charts, custom shapes defined by formulas (drawn as rectangles), arcs in paths, animations, notes, text auto-fit |
| Flat ODF (`.fods`, `.fodt`, `.fodp`) | *Preview*. Read like the zipped formats |
| XLS | *Preview*. First version (Excel 97-2003, BIFF8, inside a compound file whose sector chains are checked for loops and sizes): cached cell values and formula results, shared strings, number and date formats, cell styles (fonts, fills, borders, alignment, rotation), merges, column widths and row heights, hidden sheets/rows/columns, page size, margins, scaling and fit-to-page, headers and footers. Encrypted files are rejected. Not yet: drawings, charts, images, comments, print areas, BIFF5 (Excel 5/95) |
| DOC | *Preview*. First version (Word 97-2003): paragraph and character styles, lists, tables, headers and footers with page numbers, footnotes and endnotes, section page numbering, frames, floating text boxes, shapes and pictures, inline pictures. Not yet: Word 6/95 files, picture cropping, WordArt |
| PPT | Not supported |

For an upload, `DocumentConverter.TryGetFormat(fileName, out var format)` gives the format to pass to the stream overload.
[samples/DotOffice.Samples.Web](https://github.com/stasnocap/dotoffice/tree/main/samples/DotOffice.Samples.Web) is an ASP.NET Core
endpoint with a Dockerfile that bundles fonts; [samples/DotOffice.Samples](https://github.com/stasnocap/dotoffice/tree/main/samples/DotOffice.Samples)
converts single files or whole folders (`batch`).

Fonts the document names but that are not available are substituted (metric-compatible Liberation, Carlito and Caladea fonts are
preferred when installed) and reported through `ConvertOptions.Warnings`. On Linux and in containers, install those fonts or pass
your own through `ConvertOptions.Fonts` for output that matches Word.

The API (see [Package](#package)) may still change in a 0.x release; breaking changes are listed in the [changelog](https://github.com/stasnocap/dotoffice/blob/main/CHANGELOG.md).

## Errors and limits

| Exception | When |
|---|---|
| `NotSupportedException` | Unknown extension, output other than PDF, a password-protected file, or Word 6/95, Excel 5/95 and PowerPoint 97-2003 files |
| `InvalidDataException` | The input is damaged or not in the stated format, or it exceeds a limit |
| `ArgumentException` | A null or unusable stream or path, or an option out of range |
| `OperationCanceledException` | The `CancellationToken` was cancelled |
| `IOException` | Reading or writing failed |

`ConvertOptions.MaxUncompressedSize` (default 512 MiB) and `ConvertOptions.MaxPages` (default 10,000) bound the work one document can cause. Conversion runs on the calling thread; to bound its time, pass a token from `new CancellationTokenSource(timeout)`. Conversions can run in parallel.

## Versioning and support

- Versions follow [Semantic Versioning](https://semver.org/). Before 1.0 a preview or minor release may break the API; from 1.0, breaking API changes only come in a major version.
- Output is not part of the API: a minor or patch release may change layout when it gets closer to Office.
- The package targets every [.NET version Microsoft supports](https://dotnet.microsoft.com/platform/support/policy/dotnet-core) (now .NET 8 and .NET 10). A .NET version is dropped in the first DotOffice minor release after Microsoft ends its support.
- Fixes go to the latest release only; security fixes are described in [SECURITY.md](https://github.com/stasnocap/dotoffice/blob/main/SECURITY.md).

## Goals

- DOCX/XLSX/PPTX → PDF with high fidelity
- 100% managed code: runs anywhere .NET runs (containers, Linux, AOT)
- No GPL/AGPL or restrictive-license dependencies

## Package

One package, `DotOffice`. Its public API is `DocumentConverter`, `ConvertOptions`, `DocumentFormat`, `FontCollection`, `ConversionWarning`, `IConversionWarningSink` and `ConversionWarningList`, all in the `DotOffice` namespace; everything else is internal. The source is split by area under `src/DotOffice`: `Core` (document model and shared OPC/DrawingML/number-format helpers), `Fonts` (OpenType parsing, shaping, subsetting), `Pdf` (PDF writer), `Layout` (line breaking, pagination, tables, sheets and slides), `Docx`, `Xlsx`, `Pptx`, `Odf` and `Binary` (readers) and `Converter`.

The public surface is recorded in `src/DotOffice/PublicAPI.Shipped.txt`/`PublicAPI.Unshipped.txt`; the build fails when it changes without them.

Versions up to 0.1.0-preview.1 were published as ten packages (`DotOffice.Converter`, `DotOffice.Core`, ...); they are replaced by `DotOffice`.

## More

- [CHANGELOG.md](https://github.com/stasnocap/dotoffice/blob/main/CHANGELOG.md): what changed in each release
- [docs/implementation-notes.md](https://github.com/stasnocap/dotoffice/blob/main/docs/implementation-notes.md): what is supported in detail, decisions and known divergences from Office
- [CONTRIBUTING.md](https://github.com/stasnocap/dotoffice/blob/main/CONTRIBUTING.md)

## License

[MIT](https://github.com/stasnocap/dotoffice/blob/main/LICENSE)
