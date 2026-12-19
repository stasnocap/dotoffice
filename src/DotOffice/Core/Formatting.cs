namespace DotOffice.Core;

internal enum UnderlineStyle { None, Single, Double, Thick, Dotted, Dashed, Wavy, Words }

internal enum EmphasisMark { None, Dot, Comma, Circle, UnderDot }

internal enum VerticalPosition { Baseline, Superscript, Subscript }

/// <summary>Fully resolved character formatting. All lengths in points.</summary>
internal sealed record RunProperties
{
    public static RunProperties Default { get; } = new();

    /// <summary>Font for ASCII characters.</summary>
    public string FontFamily { get; init; } = "Times New Roman";

    /// <summary>Font for non-ASCII Latin/Cyrillic/Greek text; null means <see cref="FontFamily"/>.</summary>
    public string? HighAnsiFontFamily { get; init; }

    /// <summary>Font for CJK text; null means <see cref="HighAnsiFontFamily"/>.</summary>
    public string? EastAsianFontFamily { get; init; }

    public double FontSize { get; init; } = 10;
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public UnderlineStyle Underline { get; init; }
    public bool Strike { get; init; }
    public bool DoubleStrike { get; init; }

    /// <summary>A shadow cast by the text itself (a DrawingML run's outer shadow); null means none.</summary>
    public ShapeShadow? TextShadow { get; init; }

    /// <summary>An outline drawn around each glyph (Word's w14:textOutline, a DrawingML a:ln on text); null means none.</summary>
    public TextStroke? TextOutline { get; init; }

    /// <summary>The glyphs are not filled (w14:textFill with noFill): only an outline, if any, is drawn.</summary>
    public bool NoTextFill { get; init; }

    /// <summary>Text color; null means automatic (black on light backgrounds).</summary>
    public Color? Color { get; init; }

    public Color? Highlight { get; init; }

    /// <summary>Run background shading (drawn like highlight, below it).</summary>
    public Color? Shading { get; init; }

    public VerticalPosition VerticalPosition { get; init; }

    /// <summary>Box drawn around the run (w:bdr); null for none.</summary>
    public Border? Border { get; init; }

    /// <summary>Emphasis mark drawn over (or under) every character (w:em).</summary>
    public EmphasisMark Emphasis { get; init; }
    public bool Caps { get; init; }
    public bool SmallCaps { get; init; }
    public bool Hidden { get; init; }

    /// <summary>Language tag of the text (w:lang), e.g. "de-AT"; null when the document names none.</summary>
    public string? Language { get; init; }

    /// <summary>Optional ligatures (liga, clig) may form. On by default; DOCX turns them off unless the run asks (w14:ligatures).</summary>
    public bool Ligatures { get; init; } = true;

    /// <summary>Extra space added after every character.</summary>
    public double CharacterSpacing { get; init; }

    /// <summary>Baseline raise (positive) or lowering (negative), independent of super/subscript.</summary>
    public double BaselineShift { get; init; }

    /// <summary>Font for complex-script text (Arabic, Hebrew…); null means <see cref="FontFamily"/>.</summary>
    public string? ComplexScriptFontFamily { get; init; }

    /// <summary>Size, bold and italic of complex-script text; null means the same as other text.</summary>
    public double? ComplexScriptFontSize { get; init; }
    public bool? ComplexScriptBold { get; init; }
    public bool? ComplexScriptItalic { get; init; }

    /// <summary>The run is right-to-left: its neutral characters and digits read right to left.</summary>
    public bool RightToLeft { get; init; }

    /// <summary>Format all characters of the run with the complex-script properties.</summary>
    public bool ComplexScript { get; init; }

    /// <summary>Apply font kerning at this size and above (null: no kerning, as in Word by default).</summary>
    public double? KerningMinSize { get; init; }
}

internal enum ParagraphAlignment { Left, Center, Right, Justify, Distribute }

internal enum LineSpacingRule
{
    /// <summary><see cref="LineSpacing.Value"/> is a multiple of the font's natural line height.</summary>
    Auto,
    /// <summary><see cref="LineSpacing.Value"/> is the exact line height in points.</summary>
    Exact,
    /// <summary><see cref="LineSpacing.Value"/> is the minimum line height in points.</summary>
    AtLeast,
}

internal readonly record struct LineSpacing(double Value, LineSpacingRule Rule)
{
    public static LineSpacing Single { get; } = new(1, LineSpacingRule.Auto);
}

internal enum TabAlignment { Left, Center, Right, Decimal, Bar }

internal enum TabLeader { None, Dot, Hyphen, Underscore, MiddleDot }

/// <summary>A tab stop; <see cref="Position"/> is measured from the start of the text area (left margin).</summary>
internal readonly record struct TabStop(double Position, TabAlignment Alignment, TabLeader Leader = TabLeader.None);

internal enum BorderStyle { None, Single, Double, Dotted, Dashed, Thick }

/// <summary>One border line. <see cref="Space"/> is the gap between border and content.</summary>
internal readonly record struct Border(BorderStyle Style, double Width, Color? Color, double Space = 0)
{
    public static Border None { get; } = new(BorderStyle.None, 0, null);
    public bool IsVisible => Style != BorderStyle.None && Width > 0;
}

/// <summary>Borders for a paragraph, table or cell. <see cref="InsideHorizontal"/> doubles as the
/// "between" border for paragraph groups.</summary>
internal sealed record BorderSet
{
    public static BorderSet Empty { get; } = new();

    public Border Top { get; init; } = Border.None;
    public Border Bottom { get; init; } = Border.None;
    public Border Left { get; init; } = Border.None;
    public Border Right { get; init; } = Border.None;
    public Border InsideHorizontal { get; init; } = Border.None;
    public Border InsideVertical { get; init; } = Border.None;

    public bool HasAny => Top.IsVisible || Bottom.IsVisible || Left.IsVisible || Right.IsVisible
                          || InsideHorizontal.IsVisible || InsideVertical.IsVisible;
}

/// <summary>A paragraph frame (<c>w:framePr</c>): the paragraph floats; consecutive paragraphs with equal frames share one.</summary>
internal sealed record FrameProperties
{
    /// <summary>Frame width in points; null means as wide as the text, up to the column.</summary>
    public double? Width { get; init; }

    /// <summary>Frame height in points; null means as tall as the text.</summary>
    public double? Height { get; init; }

    /// <summary>The height is fixed (w:hRule exact) rather than a minimum.</summary>
    public bool HeightExact { get; init; }

    /// <summary>For a drop cap (w:dropCap drop or margin): how many lines of the following paragraph it spans (w:lines).</summary>
    public int? DropLines { get; init; }

    public FloatPosition Horizontal { get; init; } = new(FloatReference.Column, FloatAlignment.Offset, 0);
    public FloatPosition Vertical { get; init; } = new(FloatReference.Paragraph, FloatAlignment.Offset, 0);
    public Thickness Distance { get; init; }
    public TextWrap Wrap { get; init; } = TextWrap.Square;
}

/// <summary>Fully resolved paragraph formatting. All lengths in points.</summary>
internal sealed record ParagraphProperties
{
    public static ParagraphProperties Default { get; } = new();

    /// <summary>Opaque style identifier, used for contextual spacing between same-style paragraphs.</summary>
    public string? StyleId { get; init; }

    public ParagraphAlignment Alignment { get; init; }
    public double LeftIndent { get; init; }
    public double RightIndent { get; init; }

    /// <summary>First-line offset relative to <see cref="LeftIndent"/>; negative values are hanging indents.</summary>
    public double FirstLineIndent { get; init; }

    public double SpaceBefore { get; init; }

    /// <summary><see cref="SpaceBefore"/> is automatic (w:beforeAutospacing) rather than a set amount.</summary>
    public bool SpaceBeforeAuto { get; init; }
    public double SpaceAfter { get; init; }
    public LineSpacing LineSpacing { get; init; } = LineSpacing.Single;

    /// <summary>Ignore spacing between consecutive paragraphs with the same <see cref="StyleId"/>.</summary>
    public bool ContextualSpacing { get; init; }

    public bool KeepWithNext { get; init; }

    /// <summary>Set when the paragraph floats in a frame (w:framePr).</summary>
    public FrameProperties? Frame { get; init; }

    /// <summary>The paragraph's lines are not numbered (w:suppressLineNumbers).</summary>
    public bool SuppressLineNumbers { get; init; }

    /// <summary>The paragraph's words are not hyphenated (w:suppressAutoHyphens).</summary>
    public bool SuppressAutoHyphens { get; init; }

    /// <summary>A quarter em separates East Asian text from Latin text (w:autoSpaceDE, on by default).</summary>
    public bool AutoSpaceLatin { get; init; } = true;

    /// <summary>A quarter em separates East Asian text from digits (w:autoSpaceDN, on by default).</summary>
    public bool AutoSpaceDigits { get; init; } = true;
    public bool KeepLinesTogether { get; init; }
    public bool PageBreakBefore { get; init; }
    public bool WidowControl { get; init; } = true;

    /// <summary>Custom tab stops sorted by position.</summary>
    public IReadOnlyList<TabStop> TabStops { get; init; } = [];

    public BorderSet Borders { get; init; } = BorderSet.Empty;
    public Color? Shading { get; init; }

    /// <summary>
    /// Right-to-left paragraph: lines start at the right, and alignment, indents and tab stops are measured
    /// from the right edge (<see cref="ParagraphAlignment.Left"/> and <see cref="LeftIndent"/> mean the start side).
    /// </summary>
    public bool RightToLeft { get; init; }
}

/// <summary>The outline of text glyphs: its color and width in points.</summary>
internal sealed record TextStroke(Color Color, double Width);
