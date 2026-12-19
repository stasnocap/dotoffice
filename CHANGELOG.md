# Changelog

All notable changes to DotOffice. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and versions follow [Semantic Versioning](https://semver.org/); until 1.0 a minor or preview release may break the API.

## [Unreleased]

### Added
- `DocumentConverter.TryGetFormat(fileName, out format)`: the format a file name's extension stands for, for the stream overload.
- Samples: an ASP.NET Core endpoint with a Dockerfile that bundles fonts, and a `batch` command that converts a folder in parallel.
- XLSX: embedded and linked objects (OLE) are printed as the picture Excel saved for them.
- Charts: 3-D pie, bar, line and area charts are drawn flat, as their 2-D kind, with a warning (they were left out).
- DOCX: Word 2010 text effects `w14:textFill` (solid, gradient as one color, none) and `w14:textOutline` are drawn; outlined text with a light fill no longer disappears.

### Fixed
- A DOCX, XLSX, PPTX or ODF input shorter than 22 bytes, read from a `FileStream` or an ASP.NET Core upload stream, throws `InvalidDataException` (was `IOException` or `ArgumentOutOfRangeException`).
- Sheets: a sheet with drawings but no cells is printed from A1, as Excel prints it.
- DOCX: a body that ends with several `w:sectPr` makes one section, as in Word (it printed an empty page).
- XLSX: a shape or picture turned by 45° to 135° (or 225° to 315°) is placed as Excel places it (its cell anchor holds the frame turned a quarter), and the printed range covers turned objects whole.
- Sheets: printed gridlines are black hairlines, as Excel prints them (were 0.5 pt gray).
- Charts: a pie of one unnamed series has no automatic "Series1" title, as in Excel.
- DOCX/DOC: list numbers in words (`cardinalText`, `ordinalText`) and in hexadecimal (`hex`); they were shown as digits.
- XLSX: columns are measured in whole-pixel digits of the workbook's default font, or of the font used in its place, as Excel does (a Verdana workbook's columns were too narrow, and dates in an Aptos Narrow workbook showed as `####`).
- Sheets: a number shows as `####` only when it does not fit on Excel's whole-pixel screen measure, so dates that fill a column are shown; a General number that does not fit drops decimals, then switches to scientific notation, before it shows as `####`.
- A Word or Excel 2007+ file with a `.doc` or `.xls` name is read as what it is, and a BIFF8 workbook stream saved without its compound file is read.
- Word 1.x/2.0 documents, RTF files named `.doc`, Excel 2.x-4.0 workbooks and XML Spreadsheet 2003 files throw `NotSupportedException` naming the format (was `InvalidDataException`).
- An ODF file whose manifest has a document type declaration, as OpenOffice.org 2 wrote, is read (was `InvalidDataException`), and a password-protected one of them throws `NotSupportedException`.

## [0.1.0-preview.4] - 2026-12-19

### Added
- `FontCollection.AddDirectory` and the installed-font index also read `.otf` (CFF) fonts, after all `.ttf`/`.ttc` files, so a family that exists both ways keeps its TrueType faces.
- Symbol packages (`.snupkg`) with SourceLink, so a debugger can step into DotOffice.
- A versioning and support policy (README) and SECURITY.md; ODF, DOC and XLS input are marked preview.

### Fixed
- A damaged XLS workbook's error names the record, offset and sheet where reading stopped.

## [0.1.0-preview.3] - 2026-12-19

### Breaking
- Password-protected files, and Word 6/95 and Excel 5/95 files, throw `NotSupportedException` (was `InvalidDataException`); a password-protected DOCX, XLSX or PPTX is now recognized as such (was "not a valid zip package").
- `ConversionWarningList.Warnings` returns a snapshot (was the live list).

### Added
- `ConvertOptions.MaxPages` (default 10,000): a document that lays out to more pages throws `InvalidDataException`.
- XML documentation of the public API, with the exceptions each method throws; the README has an "Errors and limits" section.
- A Word or Excel 97-2003 file with a `.docx` or `.xlsx` name is read as what it is.
- Tests: layout snapshots of 111 real-world documents in all eight input formats, and a CI job that publishes with Native AOT.
- Tests: every corpus file is damaged in seeded ways and must convert or be rejected with `InvalidDataException`/`NotSupportedException` (20 mutations per file on each push, 2000 weekly).

### Fixed
- An input stream that cannot seek is copied only up to `MaxUncompressedSize` (was unbounded).
- Options are validated: `MaxPages` and `MaxUncompressedSize` must be positive (`ArgumentOutOfRangeException`); null arguments and streams that cannot be read or written throw `ArgumentException`s.
- `FontCollection.Add` and `AddFile` add every face of a `.ttc` collection (was only the first), and a damaged font throws `InvalidDataException`.
- A missing package part now throws `InvalidDataException` (was `FileNotFoundException`), and an XLSX pivot table whose part is missing is skipped with an `xlsx.pivot` warning, as Excel repairs it.
- `FontCollection.AddDirectory` and the system font index read font files in a fixed (ordinal) order, so the fallback font, and the output, no longer depend on the file system.

## [0.1.0-preview.2] - 2026-12-19

### Breaking
- One package, `DotOffice`, replaces the ten packages of preview.1 (`DotOffice.Converter`, `DotOffice.Core`, `DotOffice.Fonts`, `DotOffice.Pdf`, `DotOffice.Layout`, `DotOffice.Docx`, `DotOffice.Xlsx`, `DotOffice.Pptx`, `DotOffice.Odf`, `DotOffice.Binary`), which are deprecated.
- The public API is `DocumentConverter`, `ConvertOptions`, `DocumentFormat`, `FontCollection`, `ConversionWarning`, `IConversionWarningSink` and `ConversionWarningList`, all in the `DotOffice` namespace (was `DotOffice.Converter`, `DotOffice.Core` and `DotOffice.Fonts`). The document model, readers, layout engine, font and PDF writer types are internal.
- `ConvertOptions.Fonts` is a `FontCollection` (was `IFontProvider`).

### Migrating from preview.1
```
dotnet remove package DotOffice.Converter
dotnet add package DotOffice --prerelease
```
Replace `using DotOffice.Converter;`, `using DotOffice.Core;` and `using DotOffice.Fonts;` with `using DotOffice;`.

### Added
- DOC: section page numbering (restart, start number and format).

### Fixed
- DOCX/DOC layout: the space after a paragraph that references footnotes must fit above the footnotes, as in Word.

## [0.1.0-preview.1] - 2026-11-27

First preview.

- DOCX, XLSX and PPTX to PDF: usable (see the support table in the README).
- ODS, ODT, ODP (and flat ODF), XLS (BIFF8) and DOC (Word 97-2003): first versions.
- Pure managed code with font embedding and subsetting, OpenType shaping for complex scripts, and font substitution with warnings.

[Unreleased]: https://github.com/stasnocap/dotoffice/compare/0.1.0-preview.4...HEAD
[0.1.0-preview.4]: https://github.com/stasnocap/dotoffice/compare/0.1.0-preview.3...0.1.0-preview.4
[0.1.0-preview.3]: https://github.com/stasnocap/dotoffice/compare/0.1.0-preview.2...0.1.0-preview.3
[0.1.0-preview.2]: https://github.com/stasnocap/dotoffice/compare/0.1.0-preview.1...0.1.0-preview.2
[0.1.0-preview.1]: https://github.com/stasnocap/dotoffice/releases/tag/0.1.0-preview.1
