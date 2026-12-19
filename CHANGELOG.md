# Changelog

All notable changes to DotOffice. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and versions follow [Semantic Versioning](https://semver.org/); until 1.0 a minor or preview release may break the API.

## [Unreleased]

### Added
- Tests: layout snapshots of 111 real-world documents in all eight input formats, and a CI job that publishes with Native AOT.
- Tests: every corpus file is damaged in seeded ways and must convert or be rejected with `InvalidDataException`/`NotSupportedException` (20 mutations per file on each push, 2000 weekly).

### Fixed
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

[Unreleased]: https://github.com/stasnocap/dotoffice/compare/0.1.0-preview.2...HEAD
[0.1.0-preview.2]: https://github.com/stasnocap/dotoffice/compare/0.1.0-preview.1...0.1.0-preview.2
[0.1.0-preview.1]: https://github.com/stasnocap/dotoffice/releases/tag/0.1.0-preview.1
