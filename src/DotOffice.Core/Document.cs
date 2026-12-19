namespace DotOffice.Core;

/// <summary>A format-neutral flow document: a sequence of sections holding blocks.</summary>
internal sealed class Document
{
    public List<Section> Sections { get; } = [];

    /// <summary>Endnotes in reference order; laid out after the last section.</summary>
    public List<Note> Endnotes { get; } = [];

    public DocumentSettings Settings { get; init; } = new();

    /// <summary>
    /// The document's font table (w:fonts, the .doc FFNs) by font name, or null when the format has none. When it is set,
    /// fonts that are not installed are replaced as Word does: by the declared alternative name, else by Cambria (roman
    /// family) or Calibri (any other family, or a font that is not declared).
    /// </summary>
    public Dictionary<string, FontDeclaration>? Fonts { get; set; }

    /// <summary>
    /// The story drawn above footnotes (the separator line's paragraph), whose height is the gap the separator takes; null for a 12-point gap.
    /// </summary>
    public List<Block>? NoteSeparator { get; set; }

    public string? Title { get; set; }
    public string? Author { get; set; }
}

/// <summary>A font table entry: the alternative name to use when the font is missing, and whether it is of the roman (serif) family.</summary>
internal sealed record FontDeclaration(string? AltName, bool Roman);

internal sealed class DocumentSettings
{
    /// <summary>Distance between implicit tab stops.</summary>
    public double DefaultTabStop { get; init; } = 36;

    /// <summary>Use the even header/footer on even-numbered pages.</summary>
    public bool EvenAndOddHeaders { get; init; }

    /// <summary>Mirror margins (w:mirrorMargins): <see cref="Section.Margins"/> are inside/outside, swapped on even pages.</summary>
    public bool MirrorMargins { get; init; }

    /// <summary>
    /// When true (Word 2016 in compatibility mode 15), a left-aligned table has the outer edge of its left border at its indent
    /// and cell content keeps clear of the cell's side borders; when false (legacy Word behavior) the table is shifted left by
    /// its first cell's left margin so cell text lines up with surrounding paragraphs.
    /// </summary>
    public bool TableEdgeAtIndent { get; init; } = true;

    /// <summary>
    /// When true, a paragraph with w:pageBreakBefore that starts a page loses its space before (Word 2016 in compatibility mode 15);
    /// when false (modes 14 and 12) it keeps it.
    /// </summary>
    public bool PageBreakBeforeDropsSpaceBefore { get; init; } = true;

    /// <summary>Break long words at hyphenation points (w:autoHyphenation); English patterns only.</summary>
    public bool AutoHyphenation { get; init; }

    /// <summary>Width at the right margin, in points, in which a word is not hyphenated (w:hyphenationZone; Word's default is 360 twips).</summary>
    public double HyphenationZone { get; init; } = 18;

    /// <summary>Maximum number of consecutive lines ending in a hyphen; 0 is no limit (w:consecutiveHyphenLimit).</summary>
    public int ConsecutiveHyphenLimit { get; init; }

    /// <summary>Words in capitals are not hyphenated (w:doNotHyphenateCaps).</summary>
    public bool DoNotHyphenateCaps { get; init; }

    /// <summary>
    /// The space between two paragraphs is the larger of the first one's space after and the second one's space before, not their sum
    /// (Word's HTML paragraph auto spacing, on when compatibility option w:doNotUseHTMLParagraphAutoSpacing is off).
    /// </summary>
    public bool CollapseParagraphSpacing { get; init; }

    /// <summary>When false, lines ending in a manual line break are not stretched in justified paragraphs.</summary>
    public bool JustifyLinesEndingWithBreak { get; init; } = true;
}

internal enum Orientation { Portrait, Landscape }

internal enum SectionStart { NextPage, Continuous, EvenPage, OddPage }

internal enum PageNumberFormat { Decimal, UpperRoman, LowerRoman, UpperLetter, LowerLetter }

internal sealed class Section
{
    public double PageWidth { get; init; } = 612;
    public double PageHeight { get; init; } = 792;
    public Orientation Orientation { get; init; }
    public Thickness Margins { get; init; } = new(72, 72, 72, 72);

    /// <summary>Direction of the lines of the section (<c>w:textDirection</c>); vertical sections lay out on the page turned a quarter.</summary>
    public CellTextDirection TextDirection { get; init; }

    /// <summary>Distance from the top page edge to the top of the header.</summary>
    public double HeaderDistance { get; init; } = 36;

    /// <summary>Distance from the bottom page edge to the bottom of the footer.</summary>
    public double FooterDistance { get; init; } = 36;

    public SectionStart Start { get; init; }
    public bool DifferentFirstPage { get; init; }
    public int? PageNumberStart { get; init; }
    public PageNumberFormat PageNumberFormat { get; init; }

    public HeaderFooter? DefaultHeader { get; init; }
    public HeaderFooter? FirstHeader { get; init; }
    public HeaderFooter? EvenHeader { get; init; }
    public HeaderFooter? DefaultFooter { get; init; }
    public HeaderFooter? FirstFooter { get; init; }
    public HeaderFooter? EvenFooter { get; init; }

    public SectionColumns Columns { get; init; } = SectionColumns.Single;

    /// <summary>Line numbers in the margin (w:lnNumType), or null.</summary>
    public LineNumbering? LineNumbering { get; init; }

    /// <summary>Page borders (w:pgBorders), or null.</summary>
    public PageBorders? PageBorders { get; init; }

    public List<Block> Blocks { get; } = [];

    public double ContentWidth => PageWidth - Margins.Left - Margins.Right;
}

internal enum LineNumberRestart { NewPage, NewSection, Continuous }

/// <summary>Line numbering of a section (w:lnNumType): every <see cref="CountBy"/>th line gets its number, <see cref="Distance"/> points left of the text.</summary>
internal sealed record LineNumbering
{
    public int CountBy { get; init; } = 1;
    public int Start { get; init; } = 1;

    /// <summary>Space between the number and the text; null is Word's automatic distance.</summary>
    public double? Distance { get; init; }
    public LineNumberRestart Restart { get; init; } = LineNumberRestart.Continuous;
}

internal enum PageBorderDisplay { AllPages, FirstPage, NotFirstPage }

/// <summary>Borders around the page (w:pgBorders). <see cref="Border.Space"/> is the distance from the page edge
/// or, when <see cref="OffsetFromText"/>, from the text area to the line.</summary>
internal sealed record PageBorders
{
    public Border Top { get; init; } = Border.None;
    public Border Bottom { get; init; } = Border.None;
    public Border Left { get; init; } = Border.None;
    public Border Right { get; init; } = Border.None;
    public bool OffsetFromText { get; init; }
    public PageBorderDisplay Display { get; init; }
    public bool InFront { get; init; } = true;

    public bool HasAny => Top.IsVisible || Bottom.IsVisible || Left.IsVisible || Right.IsVisible;
}

/// <summary>One text column of explicit width, followed by <see cref="SpaceAfter"/> before the next column.</summary>
internal readonly record struct ColumnDefinition(double Width, double SpaceAfter);

/// <summary>Text columns of a section.</summary>
internal sealed record SectionColumns
{
    public static SectionColumns Single { get; } = new();

    public int Count { get; init; } = 1;

    /// <summary>Gap between equal-width columns.</summary>
    public double Spacing { get; init; } = 36;

    /// <summary>Explicit columns; when empty, <see cref="Count"/> equal columns separated by <see cref="Spacing"/> are used.</summary>
    public IReadOnlyList<ColumnDefinition> Definitions { get; init; } = [];

    /// <summary>Draw a vertical line between columns.</summary>
    public bool Separator { get; init; }

    /// <summary>Column x offsets (relative to the left margin) and widths for a text area of <paramref name="contentWidth"/>.</summary>
    public IReadOnlyList<(double X, double Width)> Resolve(double contentWidth)
    {
        if (Definitions.Count > 1)
        {
            double total = Definitions.Sum(d => d.Width) + Definitions.Take(Definitions.Count - 1).Sum(d => d.SpaceAfter);
            double scale = total > contentWidth && total > 0 ? contentWidth / total : 1;
            var explicitColumns = new List<(double, double)>(Definitions.Count);
            double x = 0;
            foreach (var d in Definitions)
            {
                explicitColumns.Add((x, d.Width * scale));
                x += (d.Width + d.SpaceAfter) * scale;
            }
            return explicitColumns;
        }
        int count = Math.Clamp(Count, 1, 45);
        double spacing = Math.Clamp(Spacing, 0, contentWidth / count);
        double width = (contentWidth - spacing * (count - 1)) / count;
        if (count == 1 || width < 9) return [(0, contentWidth)];
        return Enumerable.Range(0, count).Select(i => (i * (width + spacing), width)).ToList();
    }
}

/// <summary>Header or footer content (a small block story).</summary>
internal sealed class HeaderFooter
{
    public List<Block> Blocks { get; } = [];
}