using DotOffice.Core;

namespace DotOffice.Layout;

internal sealed partial class SheetLayoutEngine
{
    private static readonly Color ChartText = new(0, 0, 0);
    private static readonly Color ChartRadarSpoke = new(0xD9, 0xD9, 0xD9);
    private const double ChartPad = 7;

    private enum Anchor { Start, Middle, End }

    /// <summary>The font with the parts that a chart text style sets replaced.</summary>
    private static RunProperties Styled(RunProperties font, ChartTextStyle? style) => style is null ? font : font with
    {
        FontSize = style.Size ?? font.FontSize, Color = style.Color ?? font.Color, Bold = style.Bold ?? font.Bold,
        Italic = style.Italic ?? font.Italic, FontFamily = style.Family ?? font.FontFamily,
    };

    /// <summary>The text style of one data label that differs from the series' labels (null when it does not).</summary>
    /// <summary>Which side of its anchor a data label's text lies on; <c>Auto</c> keeps the chart type's usual spot.</summary>
    private enum LabelSide { Auto, Center, Above, Below, Left, Right }

    private static ChartLabelPlacement? LabelPlacementAt(ChartSeries series, int index) =>
        series.LabelPlacements is { } places && index < places.Count ? places[index] : null;

    private static ChartTextStyle? LabelStyleAt(ChartSeries series, int index) => series.LabelStyles is { } styles && index < styles.Count ? styles[index] : null;

    /// <summary>The plot rectangle of the chart being drawn when its layout is manual and inner (set by <see cref="EmitChart"/>).</summary>
    private (double X, double Y, double Width, double Height)? _manualPlot;

    /// <summary>The frame of the chart being drawn (set by <see cref="EmitChart"/>), for labels that are placed relative to the chart.</summary>
    private (double X, double Y, double Width, double Height) _chartRect;

    /// <summary>Draws a chart of a text document into the box at (<paramref name="x"/>, <paramref name="y"/>).</summary>
    internal void DrawChart(SheetChart chart, double x, double y, double w, double h, List<LayoutItem> items) =>
        EmitChart(chart, x, y, w, h, (x, y, w, h), items);

    /// <summary>
    /// Draws a chart into its frame: background, title, legend, axes with gridlines and the series (columns, bars, lines or pie slices).
    /// Everything is clipped to the frame.
    /// </summary>
    private void EmitChart(SheetChart chart, double x, double y, double w, double h,
        (double X, double Y, double Width, double Height) visible, List<LayoutItem> items)
    {
        items.Add(new PushItem(visible));
        items.Add(new PushItem((x, y, w, h)));
        _chartRect = (x, y, w, h);
        if (chart.Background is { } background) items.Add(new RectItem(x, y, w, h, background));
        if (chart.Border is { } border)
        {
            double bw = chart.BorderWidth;
            if (chart.WordLayout)
            {
                // Word strokes the frame centred on its edge (measured: 0,0 to W,H at 0.5 pt).
                items.Add(new PathItem([new(x, y, PathPointKind.Move), new(x + w, y, PathPointKind.Line), new(x + w, y + h, PathPointKind.Line), new(x, y + h, PathPointKind.Line), new(0, 0, PathPointKind.Close)], null, border, bw));
            }
            else
            {
                items.Add(new RectItem(x, y, w, bw, border));
                items.Add(new RectItem(x, y + h - bw, w, bw, border));
                items.Add(new RectItem(x, y, bw, h, border));
                items.Add(new RectItem(x + w - bw, y, bw, h, border));
            }
        }

        var font = RunProperties.Default with { FontFamily = "Calibri", FontSize = chart.FontSize, Color = chart.DefaultTextColor ?? chart.TextColor ?? ChartText };
        double left = x + ChartPad, top = y + ChartPad, right = x + w - ChartPad, bottom = y + h - ChartPad;

        // ---- title
        double wordBand = 0;
        if (!string.IsNullOrEmpty(chart.Title))
        {
            var titleFont = Styled(font with { FontSize = chart.TitleSize }, chart.TextStyles.Title);
            if (chart.TitlePosition is { } at) PlaceText(chart.Title, titleFont, x + at.X * w, y + at.Y * h, Anchor.Start, false, 0, items);
            else
            {
                // Word sets the title's baseline an ascent plus 0.034 em + 0.48 pt below the 7 pt padding, without the shared line's half-leading (fitted to 10, 14, 18, 24 and 32 pt
                // within 0.06 pt, Word 2021). It wraps at the spaces to lines of at most 0.8 W - 6.1 (bracketed to 0.3 pt at 18, 24 and 32 pt), each centred, 1.15 em apart.
                if (chart.WordLayout)
                {
                    var (pitch, ascent, descent) = LineMetrics(titleFont);
                    double lift = 0.034 * titleFont.FontSize + 0.48 - (pitch - (ascent + descent)) / 2, step = 1.15 * titleFont.FontSize;
                    var lines = chart.Title.Split('\n').SelectMany(part => WrapLegendName(part, titleFont, 0.8 * w - 6.1)).ToList(); // paragraphs: wrapped each (INFERRED)
                    for (int i = 0; i < lines.Count; i++) PlaceText(lines[i], titleFont, (left + right) / 2, top + lift + i * step, Anchor.Middle, false, 0, items);
                    top += pitch + (lines.Count - 1) * step + 4;
                    wordBand = WordLineHeight(titleFont) + (lines.Count - 1) * step + 9;
                }
                else top += PlaceText(chart.Title, titleFont, (left + right) / 2, top, Anchor.Middle, false, 0, items) + 4;
            }
        }
        if (UseWordLayout(chart) && EmitWordChart(chart, x, y, w, h, wordBand, font, items))
        {
            items.Add(new PopItem());
            items.Add(new PopItem());
            return;
        }

        // ---- legend
        var legendEntries = chart.Kind is ChartKind.Pie or ChartKind.Doughnut
            ? chart.Categories.Select((c, i) => (Name: c, Color: chart.Series.FirstOrDefault()?.PointColors is { } pc && i < pc.Count ? pc[i] : ChartColor(i), Series: (ChartSeries?)null, Kind: chart.Kind)).ToList()
            : chart.Series.Select(s => (Name: s.Name, Color: s.Color, Series: (ChartSeries?)s, Kind: chart.Kind))
                .Concat(chart.ExtraGroups.SelectMany(g => g.Series.Select(s => (Name: s.Name, Color: s.Color, Series: (ChartSeries?)s, Kind: g.Kind)))).ToList();
        if (chart.Legend != LegendPosition.None && legendEntries.Count > 0 && right > left && bottom > top)
        {
            var legendFont = Styled(font, chart.TextStyles.Legend);
            double entryHeight = legendFont.FontSize * 1.25 + 3, swatch = legendFont.FontSize * 0.8;
            var widths = legendEntries.Select(e => MeasureChartText(e.Name, legendFont)).ToList();
            bool vertical = chart.Legend is LegendPosition.Right or LegendPosition.Left;
            double stackedPitch = legendFont.FontSize * 1.81; // the rows of an automatic legend: 18.1 pt at the 10 pt measured in PowerPoint and Excel 2016; the scaling with the font is inferred
            if (chart.LegendBox is { } legendBox)
            {
                // A manual legend sits where the layout puts it and runs along its position's direction. Unless it overlays the plot,
                // the plot gives way to it by the legend's own size on the side of its position.
                double lx = x + legendBox.X * w, ly = y + legendBox.Y * h;
                double boxWidth = legendBox.Width * w, boxHeight = legendBox.Height * h;
                if (!chart.LegendOverlay)
                {
                    double room = vertical ? (boxWidth > swatch + 8 ? boxWidth : widths.Max() + swatch + 12) + 6 : (boxHeight >= entryHeight ? boxHeight : entryHeight) + 4;
                    switch (chart.Legend)
                    {
                        case LegendPosition.Right: right -= room; break;
                        case LegendPosition.Left: left += room; break;
                        case LegendPosition.Top: top += room; break;
                        default: bottom -= room; break;
                    }
                }
                if (boxWidth > swatch + 8 && boxHeight >= entryHeight)
                {
                    // A manual size makes the entries flow inside the box: down the columns of a vertical legend, along the rows of a horizontal one.
                    double columnWidth = widths.Max() + swatch + 14, cursorX = 0, cursorY = 0;
                    for (int i = 0; i < legendEntries.Count; i++)
                    {
                        double entryWidth = widths[i] + swatch + 14;
                        if (vertical && cursorY + entryHeight > boxHeight + 0.5 && cursorY > 0) { cursorX += columnWidth; cursorY = 0; }
                        else if (!vertical && cursorX + entryWidth > boxWidth + 0.5 && cursorX > 0) { cursorY += entryHeight; cursorX = 0; }
                        DrawLegendEntry(chart, legendEntries[i].Name, legendEntries[i].Color, legendEntries[i].Series, legendEntries[i].Kind, lx + cursorX, ly + cursorY, swatch, entryHeight, legendFont, items);
                        if (vertical) cursorY += entryHeight; else cursorX += entryWidth;
                    }
                }
                else if (vertical)
                {
                    for (int i = 0; i < legendEntries.Count; i++)
                        DrawLegendEntry(chart, legendEntries[i].Name, legendEntries[i].Color, legendEntries[i].Series, legendEntries[i].Kind, lx, ly + i * entryHeight, swatch, entryHeight, legendFont, items);
                }
                else
                {
                    for (int i = 0; i < legendEntries.Count; i++)
                    {
                        DrawLegendEntry(chart, legendEntries[i].Name, legendEntries[i].Color, legendEntries[i].Series, legendEntries[i].Kind, lx, ly, swatch, entryHeight, legendFont, items);
                        lx += widths[i] + swatch + 14;
                    }
                }
            }
            else if (vertical)
            {
                double boxWidth = widths.Max() + swatch + 12;
                double lx = chart.Legend == LegendPosition.Right ? right - boxWidth : left;
                // A column that does not fit starts at the top and drops the last entries, as PowerPoint and Excel 2016 did with 36 series.
                int shown = Math.Clamp((int)Math.Floor((bottom - top + 0.5) / stackedPitch), 1, legendEntries.Count);
                double ly = shown < legendEntries.Count ? top : (top + bottom) / 2 - shown * stackedPitch / 2;
                for (int i = 0; i < shown; i++)
                    DrawLegendEntry(chart, legendEntries[i].Name, legendEntries[i].Color, legendEntries[i].Series, legendEntries[i].Kind, lx, ly + i * stackedPitch, swatch, stackedPitch, legendFont, items);
                if (chart.Legend == LegendPosition.Right) right -= boxWidth + 6; else left += boxWidth + 6;
            }
            else
            {
                double total = widths.Sum() + legendEntries.Count * (swatch + 14), available = right - left;
                int count = legendEntries.Count, columns = count, rows = 1;
                double columnWidth = widths.Max() + swatch + 14;
                if (total > available + 0.5 && count > 1)
                {
                    // Entries that do not fit one row wrap into rows of equal-width columns. The row count is the fewest that fit, the
                    // entries then split evenly over the rows (inferred from one Office sample, 14 entries in two rows of 7).
                    int fit = Math.Max(1, (int)Math.Floor((available + 0.5) / columnWidth));
                    rows = (count + fit - 1) / fit;
                    columns = (count + rows - 1) / rows;
                }
                double rowHeight = rows > 1 ? stackedPitch : entryHeight, legendHeight = rows * rowHeight, ly0 = chart.Legend == LegendPosition.Top ? top : bottom - legendHeight + (rows > 1 ? legendFont.FontSize * 0.4 : 0); // wrapped rows sit 4 pt lower at 10 pt, as measured; the scaling is inferred
                for (int row = 0; row < rows; row++)
                {
                    int first = row * columns, last = Math.Min(count, first + columns);
                    double lx = rows == 1 ? (left + right) / 2 - total / 2 : (left + right) / 2 - columns * columnWidth / 2;
                    for (int i = first; i < last; i++)
                    {
                        DrawLegendEntry(chart, legendEntries[i].Name, legendEntries[i].Color, legendEntries[i].Series, legendEntries[i].Kind, lx, ly0 + row * rowHeight, swatch, rowHeight, legendFont, items);
                        lx += rows == 1 ? widths[i] + swatch + 14 : columnWidth;
                    }
                }
                if (chart.Legend == LegendPosition.Top) top += legendHeight + 4; else bottom -= legendHeight + 4;
            }
        }
        // A manual plot-area layout replaces the automatic one; an inner layout fixes the plot itself (below the axis labels).
        _manualPlot = null;
        if (chart.PlotArea is { } box)
        {
            var rect = (X: x + box.X * w, Y: y + box.Y * h, Width: box.Width * w, Height: box.Height * h);
            if (box.Inner && chart.Kind is not (ChartKind.Pie or ChartKind.Doughnut or ChartKind.Radar)) _manualPlot = rect;
            else (left, top, right, bottom) = (rect.X, rect.Y, rect.X + rect.Width, rect.Y + rect.Height);
        }
        if (right - left < 20 || bottom - top < 20)
        {
            items.Add(new PopItem());
            items.Add(new PopItem());
            return;
        }

        if (chart.Kind is ChartKind.Pie or ChartKind.Doughnut) EmitPie(chart, left, top, right, bottom, font, items);
        else if (chart.Kind == ChartKind.Radar) EmitRadar(chart, left, top, right, bottom, font, items);
        else if (chart.Kind is ChartKind.Scatter or ChartKind.Bubble) EmitScatter(chart, left, top, right, bottom, font, items);
        else EmitAxisChart(chart, left, top, right, bottom, font, items);
        items.Add(new PopItem());
        items.Add(new PopItem());
    }

    private static Color ChartColor(int index) => new[] { new Color(0x44, 0x72, 0xC4), new Color(0xED, 0x7D, 0x31), new Color(0xA5, 0xA5, 0xA5), new Color(0xFF, 0xC0, 0x00), new Color(0x5B, 0x9B, 0xD5), new Color(0x70, 0xAD, 0x47) }[index % 6];

    /// <summary>
    /// Draws the marker of point <paramref name="index"/> (the <c>c:idx</c> of its <c>c:dPt</c>, i.e. the position in the series' values,
    /// null values included). A point states its own visibility, symbol, size and style; what it does not state comes from the series (a style replaces the series' as a whole, not per property: what it leaves out is automatic, not the series'), and
    /// <paramref name="seriesShows"/> says whether the series draws markers at all. A series without per-point markers draws as always.
    /// </summary>
    private static void DrawMarkerAt(List<LayoutItem> items, double x, double y, ChartSeries s, int index, bool seriesShows)
    {
        var own = s.PointMarkers is { } map && map.TryGetValue(index, out var found) ? found : null;
        if (!(own?.Visible ?? seriesShows)) return;
        if (own is null) { DrawMarker(items, x, y, s.MarkerSymbol, s.MarkerDiameter, s.AutomaticMarker, s.MarkerStyle); return; }
        // Word, Excel and PowerPoint 2016: a point that states a symbol but no size has size 5, not the series'.
        double size = own.Size ?? (own.Symbol is not null ? 5 : s.MarkerDiameter);
        DrawMarker(items, x, y, own.Symbol ?? s.MarkerSymbol, size, s.AutomaticMarker, own.Style ?? s.MarkerStyle);
    }

    private static readonly ChartMarkerSymbol[] AutomaticSymbols =
    [
        ChartMarkerSymbol.Diamond, ChartMarkerSymbol.Square, ChartMarkerSymbol.Triangle, ChartMarkerSymbol.X, ChartMarkerSymbol.Star,
        ChartMarkerSymbol.Circle, ChartMarkerSymbol.Plus, ChartMarkerSymbol.Dot, ChartMarkerSymbol.Dash,
    ];

    /// <summary>
    /// Draws one marker centered on (x, y), <paramref name="d"/> points across, as Excel and PowerPoint 2016 draw it (no halo). An automatic
    /// symbol is picked by the series' <c>c:idx</c> modulo 9: diamond, square, triangle, x, star, circle, plus, dot, dash (the order of the last two
    /// as measured, dot at 7). Whatever <paramref name="style"/> (<c>c:marker/c:spPr</c>, null when absent) leaves automatic comes from
    /// <paramref name="auto"/>: the fill is the automatic color and the outline the automatic outline, thin, also for a fill-only or
    /// no-fill style; only an outline of its own, or <c>a:ln</c> with <c>a:noFill</c>, changes that. Dash is a bar as wide as the marker and
    /// 0.2 of its size high, dot the right half of that bar (from the point outward). Plus, x and star have no interior: they are
    /// stroked in the outline's color and width, over a filled box of the marker size when the style states a fill.
    /// </summary>
    private static void DrawMarker(List<LayoutItem> items, double x, double y, ChartMarkerSymbol symbol, double d, ChartAutoMarker auto, ChartMarkerStyle? style)
    {
        if (symbol is ChartMarkerSymbol.Auto) symbol = AutomaticSymbols[auto.Index % AutomaticSymbols.Length];
        double r = d / 2;
        Color? fill = style is { NoFill: true } ? null : style?.Fill ?? auto.Color;
        double fillAlpha = style?.Fill is null ? 1 : style.FillAlpha;
        bool outlined = !(style?.NoLine ?? false);
        var line = style?.Line ?? auto.Outline;
        double lineAlpha = style?.Line is null ? 1 : style.LineAlpha;
        double width = style?.LineWidth ?? (style?.Line is not null ? 0.75 : auto.OutlineWidth);
        if (symbol is ChartMarkerSymbol.Plus or ChartMarkerSymbol.X or ChartMarkerSymbol.Star)
        {
            if (style?.Fill is { } boxFill && !style.NoFill)
            {
                var box = Polygon((x - r, y - r), (x + r, y - r), (x + r, y + r), (x - r, y + r));
                // Office draws the square fill unoutlined; only the symbol's own strokes carry the outline.
                AddFaded(items, fillAlpha, new PathItem(box, boxFill, null));
            }
            if (!outlined) return;
            var strokes = new List<LayoutItem>();
            if (symbol is ChartMarkerSymbol.Plus) { strokes.Add(new LineItem(x - r, y, x + r, y, width, line)); strokes.Add(new LineItem(x, y - r, x, y + r, width, line)); }
            else
            {
                strokes.Add(new LineItem(x - r, y - r, x + r, y + r, width, line)); strokes.Add(new LineItem(x - r, y + r, x + r, y - r, width, line));
                if (symbol is ChartMarkerSymbol.Star) strokes.Add(new LineItem(x, y - r, x, y + r, width, line));
            }
            foreach (var stroke in strokes) AddFaded(items, lineAlpha, stroke);
            return;
        }
        double bar = d * 0.2 / 2;
        PathPoint[] outline = symbol switch
        {
            ChartMarkerSymbol.Square => Polygon((x - r, y - r), (x + r, y - r), (x + r, y + r), (x - r, y + r)),
            ChartMarkerSymbol.Dash => Polygon((x - r, y - bar), (x + r, y - bar), (x + r, y + bar), (x - r, y + bar)),
            ChartMarkerSymbol.Diamond => Polygon((x, y - r), (x + r, y), (x, y + r), (x - r, y)),
            ChartMarkerSymbol.Triangle => Polygon((x, y - r), (x + r, y + r), (x - r, y + r)),
            ChartMarkerSymbol.Dot => Polygon((x, y - bar), (x + r, y - bar), (x + r, y + bar), (x, y + bar)),
            _ => Circle(x, y, r),
        };
        if (fill is { } f) AddFaded(items, fillAlpha, new PathItem(outline, f, null));
        if (outlined) AddFaded(items, lineAlpha, new PathItem(outline, null, line, width));
    }

    private static PathPoint[] Polygon(params (double X, double Y)[] corners) =>
        corners.Select((p, i) => new PathPoint(p.X, p.Y, i == 0 ? PathPointKind.Move : PathPointKind.Line)).Append(new PathPoint(0, 0, PathPointKind.Close)).ToArray();

    private static PathPoint[] Circle(double x, double y, double r)
    {
        const double k = 0.5522847498;
        double c = r * k;
        return
        [
            new(x + r, y, PathPointKind.Move),
            new(x + r, y + c, PathPointKind.Curve), new(x + c, y + r, PathPointKind.Curve), new(x, y + r, PathPointKind.Curve),
            new(x - c, y + r, PathPointKind.Curve), new(x - r, y + c, PathPointKind.Curve), new(x - r, y, PathPointKind.Curve),
            new(x - r, y - c, PathPointKind.Curve), new(x - c, y - r, PathPointKind.Curve), new(x, y - r, PathPointKind.Curve),
            new(x + c, y - r, PathPointKind.Curve), new(x + r, y - c, PathPointKind.Curve), new(x + r, y, PathPointKind.Curve),
            new(0, 0, PathPointKind.Close),
        ];
    }

    private void DrawLegendEntry(SheetChart chart, string name, Color color, ChartSeries? series, ChartKind kind, double x, double y, double swatch, double height, RunProperties font, List<LayoutItem> items)
    {
        double cy = y + height / 2;
        bool lineStyle = kind is ChartKind.Line or ChartKind.Scatter || (kind == ChartKind.Radar && !chart.Filled);
        if (lineStyle)
        {
            bool joined = series?.Line ?? true;
            if (joined) items.Add(new LineItem(x, cy, x + swatch + 4, cy, series?.StrokeWidth ?? 2.25, series?.StrokeColor ?? color));
            if (series is null || series.Marker || !joined && !series.MarkerNone)
                DrawMarker(items, x + (swatch + 4) / 2, cy, series?.MarkerSymbol ?? ChartMarkerSymbol.Auto, 6, series?.AutomaticMarker ?? new ChartAutoMarker(0, color, color, 0.75, 5), series?.MarkerStyle);
            PlaceText(name, font, x + swatch + 8, cy, Anchor.Start, true, 0, items);
        }
        else if (kind == ChartKind.Bubble)
        {
            items.Add(new EllipseItem(x, cy - swatch / 2, swatch, swatch, color));
            PlaceText(name, font, x + swatch + 4, cy, Anchor.Start, true, 0, items);
        }
        else
        {
            items.Add(new RectItem(x, cy - swatch / 2, swatch, swatch, color));
            PlaceText(name, font, x + swatch + 4, cy, Anchor.Start, true, 0, items);
        }
    }

    /// <summary>The outline of a bar that states none (see <see cref="ChartSeries.BarOutline"/>): four strips centered on its edges.</summary>
    private static void AddBarOutline(List<LayoutItem> items, ChartSeries s, double x, double y, double w, double h)
    {
        if (s.BarOutline is not { } c) return;
        double t = s.BarOutlineWidth, a = t / 2;
        items.Add(new RectItem(x - a, y - a, w + t, t, c));
        items.Add(new RectItem(x - a, y + h - a, w + t, t, c));
        items.Add(new RectItem(x - a, y + a, t, Math.Max(h - t, 0), c));
        items.Add(new RectItem(x + w - a, y + a, t, Math.Max(h - t, 0), c));
    }

    private double MeasureChartText(string text, RunProperties font) => BuildBlock(ChartCell(text, font), text, 1e7).Width;

    private static Cell ChartCell(string text, RunProperties font) =>
        new() { Text = text, Kind = CellValueKind.Text, Style = CellStyle.Default with { Font = font } };

    /// <summary>
    /// Draws one line of text anchored at (<paramref name="ax"/>, <paramref name="ay"/>): horizontally by <paramref name="anchor"/>, and
    /// either with its top at <paramref name="ay"/> or, when <paramref name="centerVertically"/>, centered on it. The text may be turned
    /// counter-clockwise about the anchor. Returns the height of the text.
    /// </summary>
    private double PlaceText(string text, RunProperties font, double ax, double ay, Anchor anchor, bool centerVertically, double rotation, List<LayoutItem> items)
    {
        if (text.Length == 0) return 0;
        if (text.Contains('\n') && rotation == 0)
        {
            // The paragraphs and line breaks of a rich label: one line each, stacked, every line aligned to the anchor.
            var parts = text.Split('\n');
            double pitchOf(string part) => part.Length == 0 ? BuildBlock(ChartCell("x", font), "x", 1e7).Height : BuildBlock(ChartCell(part, font), part, 1e7).Height;
            double total = parts.Sum(pitchOf), at = centerVertically ? ay - total / 2 : ay;
            foreach (var part in parts)
            {
                PlaceText(part, font, ax, at, anchor, false, 0, items);
                at += pitchOf(part);
            }
            return total;
        }
        text = text.Replace('\n', ' ');
        var block = BuildBlock(ChartCell(text, font), text, 1e7);
        if (block.Lines.Count == 0) return 0;
        double y = centerVertically ? ay - block.Height / 2 : ay;
        if (rotation != 0) items.Add(new PushItem(null, rotation, ax, ay));
        var (pitch, ascent, descent) = block.Metrics[0];
        double width = block.Width;
        double x0 = anchor switch { Anchor.Middle => ax - width / 2, Anchor.End => ax - width, _ => ax };
        if (block.Lines[0].Atoms.Count > 0)
            EmitLine(block.Lines[0], x0, y + (pitch - (ascent + descent)) / 2 + ascent, ax - 1e5, ax + 1e5, items);
        if (rotation != 0) items.Add(new PopItem());
        return pitch;
    }

    /// <summary>A label under the axis at <paramref name="cx"/>, turned counter-clockwise by <paramref name="angle"/>: it ends at its tick, or starts there when turned clockwise.</summary>
    private void PlaceTurnedBelow(string text, RunProperties font, double cx, double y, double angle, List<LayoutItem> items)
    {
        if (angle == 0) { PlaceText(text, font, cx, y, Anchor.Middle, false, 0, items); return; }
        double height = font.FontSize * 1.25;
        double turn = Math.Pow(Math.Sin(angle * Math.PI / 180), 2) * (3 + height / 2);
        if (angle > 0) PlaceText(text, font, cx + 3 - turn, y + 1, Anchor.End, false, angle, items);
        else PlaceText(text, font, cx - 3 + turn, y + 1, Anchor.Start, false, angle, items);
    }

    // ------------------------------------------------------------------ axes, columns, bars, lines and areas

    private void EmitAxisChart(SheetChart chart, double left, double top, double right, double bottom, RunProperties font, List<LayoutItem> items)
    {
        bool horizontalBars = chart.Kind == ChartKind.Bar;
        int categories = Math.Max(chart.Categories.Count, 1);
        double fontSize = chart.FontSize;
        bool secondary = chart.ShowSecondaryAxis && chart.ExtraGroups.Any(g => g.Secondary);
        var styles = chart.TextStyles;
        var valueFont = Styled(font, styles.ValueAxis);
        var categoryFont = Styled(font, styles.CategoryAxis);
        var secondaryFont = Styled(font, styles.SecondaryAxis);

        // ---- room for axis titles and labels
        var horizontalTitleFont = Styled(font with { FontSize = fontSize + 1 }, horizontalBars ? styles.ValueAxisTitle : styles.CategoryAxisTitle);
        var verticalTitleFont = Styled(font with { FontSize = fontSize + 1 }, horizontalBars ? styles.CategoryAxisTitle : styles.ValueAxisTitle);
        var secondaryTitleFont = Styled(font with { FontSize = fontSize + 1 }, styles.SecondaryAxisTitle);
        string? horizontalTitle = horizontalBars ? chart.ValueAxisTitle : chart.CategoryAxisTitle, verticalTitle = horizontalBars ? chart.CategoryAxisTitle : chart.ValueAxisTitle;
        if (horizontalTitle is { Length: > 0 })
        {
            PlaceText(horizontalTitle, horizontalTitleFont, (left + right) / 2, bottom - horizontalTitleFont.FontSize - 2, Anchor.Middle, false, 0, items);
            bottom -= horizontalTitleFont.FontSize + 7;
        }
        if (verticalTitle is { Length: > 0 })
        {
            PlaceText(verticalTitle, verticalTitleFont, left + verticalTitleFont.FontSize / 2 + 1, (top + bottom) / 2, Anchor.Middle, true, 90, items);
            left += verticalTitleFont.FontSize + 7;
        }
        if (secondary && chart.SecondaryAxisTitle is { Length: > 0 } secondaryTitle)
        {
            PlaceText(secondaryTitle, secondaryTitleFont, right - secondaryTitleFont.FontSize / 2 - 1, (top + bottom) / 2, Anchor.Middle, true, -90, items);
            right -= secondaryTitleFont.FontSize + 7;
        }

        // Labels of the value axis (the side labels of columns and lines, the bottom ones of bars) and of the bars' category axis may be turned.
        double valueAngle = Math.Clamp(styles.ValueAxis?.Rotation ?? 0, -90, 90), barCategoryAngle = Math.Clamp(styles.CategoryAxis?.Rotation ?? 0, -90, 90);
        static double Across(double width, double height, double angle) => width * Math.Abs(Math.Cos(angle * Math.PI / 180)) + height * Math.Abs(Math.Sin(angle * Math.PI / 180));
        static double Along(double width, double height, double angle) => width * Math.Abs(Math.Sin(angle * Math.PI / 180)) + height * Math.Abs(Math.Cos(angle * Math.PI / 180));
        double tickWidth = chart.ShowValueAxis ? chart.Ticks.Select(t => horizontalBars ? 0 : Across(MeasureChartText(t.Label, valueFont), valueFont.FontSize * 1.25, valueAngle)).DefaultIfEmpty(0).Max() : 0;
        double secondaryWidth = secondary ? chart.SecondaryTicks.Select(t => MeasureChartText(t.Label, secondaryFont)).DefaultIfEmpty(0).Max() + 6 : 0;
        double categoryWidth = chart.ShowCategoryAxis ? chart.Categories.Select(c => MeasureChartText(c, categoryFont)).DefaultIfEmpty(0).Max() : 0;
        // Room for one line of the axis labels along the bottom (categories, or the values of horizontal bars) and of those along the side.
        double labelHeight = (horizontalBars ? valueFont : categoryFont).FontSize * 1.25;
        if (horizontalBars)
        {
            categoryWidth = chart.ShowCategoryAxis ? chart.Categories.Select(c => Across(MeasureChartText(c, categoryFont), categoryFont.FontSize * 1.25, barCategoryAngle)).DefaultIfEmpty(0).Max() : 0;
            if (chart.ShowValueAxis && valueAngle != 0)
                labelHeight = chart.Ticks.Select(t => Along(MeasureChartText(t.Label, valueFont), valueFont.FontSize * 1.25, valueAngle)).DefaultIfEmpty(0).Max();
        }

        // With a reversed value axis the category axis crosses at the value axis' minimum, which now lies at the top (or, for bars, right).
        bool labelsAtFar = chart.ReverseValues && chart.ShowCategoryAxis;
        double plotLeft, plotRight, plotTop, plotBottom;
        bool rotateLabels = false;
        double stride = 1, labelAngle = 0;
        if (!horizontalBars)
        {
            plotLeft = left + (chart.ShowValueAxis ? tickWidth + 6 : 0);
            plotRight = right - 4 - secondaryWidth;
            plotTop = top + labelHeight / 2;
            if (_wordPlot is { } wp) (plotLeft, plotTop, plotRight) = (wp.X, wp.Y, wp.X + wp.Width);
            double bandWidth = (plotRight - plotLeft) / (chart.CategoriesBetween ? categories : Math.Max(categories - 1, 1));
            // The labels turn by the angle the axis asks for, or by 45° when they would overlap.
            if (styles.CategoryAxis?.Rotation is { } asked) labelAngle = Math.Clamp(asked, -90, 90);
            // Word keeps the labels upright as long as the widest one is no wider than its slot (measured: 26.06 in 31.68).
            rotateLabels = chart.ShowCategoryAxis && (labelAngle != 0 || styles.CategoryAxis?.Rotation is null && categoryWidth > (_wordPlot is null ? bandWidth * 0.95 - 2 : bandWidth));
            if (rotateLabels && labelAngle == 0) labelAngle = 45;
            double sine = Math.Abs(Math.Sin(labelAngle * Math.PI / 180)), cosine = Math.Abs(Math.Cos(labelAngle * Math.PI / 180));
            double below = !chart.ShowCategoryAxis ? 0 : rotateLabels ? categoryWidth * sine + labelHeight * cosine + 6 : labelHeight + 5;
            if (labelsAtFar) { plotTop = top + below; plotBottom = bottom - labelHeight / 2; }
            else if (_wordPlot is { } wordPlot) plotBottom = wordPlot.Y + wordPlot.Height - (rotateLabels && _wordCategories is null ? below - (labelHeight + 5) : 0);
            else plotBottom = bottom - below;
            stride = !chart.ShowCategoryAxis ? 1 : Math.Max(1, Math.Ceiling((rotateLabels ? labelHeight * 1.1 / Math.Max(sine, 0.25) : categoryWidth + 6) / Math.Max(bandWidth, 1)));
            if (_wordPlot is not null && !rotateLabels && categoryWidth <= bandWidth) stride = 1; // Word shows every label unless neighbours would overlap
            if (_wordCategories is { } wordLabels && chart.ShowCategoryAxis) (rotateLabels, labelAngle, stride) = (wordLabels.Angle != 0, wordLabels.Angle, wordLabels.Stride);
        }
        else
        {
            plotLeft = left + (chart.ShowCategoryAxis && !labelsAtFar ? categoryWidth + 6 : 0);
            plotRight = right - (labelsAtFar ? categoryWidth + 12 : 8);
            plotTop = top + 4;
            plotBottom = bottom - (chart.ShowValueAxis ? labelHeight + 5 : 0);
            if (_wordPlot is { } wp) (plotLeft, plotTop, plotRight, plotBottom) = (wp.X, wp.Y, wp.X + wp.Width, wp.Y + wp.Height);
        }
        if (_manualPlot is { } manual) (plotLeft, plotTop, plotRight, plotBottom) = (manual.X, manual.Y, manual.X + manual.Width, manual.Y + manual.Height);
        if (_wordPlot is null && (plotRight - plotLeft < 10 || plotBottom - plotTop < 10) || plotRight <= plotLeft || plotBottom <= plotTop) return;
        double plotWidth = plotRight - plotLeft, plotHeight = plotBottom - plotTop;
        if (chart.PlotBackground is { } plotFill) items.Add(new RectItem(plotLeft, plotTop, plotWidth, plotHeight, plotFill));
        if (chart.PlotBorder is { } plotLine) StrokeRect(plotLeft, plotTop, plotWidth, plotHeight, plotLine, chart.PlotBorderWidth, items); // centred on the plot's edge (measured, Word 2021)
        var primary = chart.ValueScale;
        var secondaryScale = chart.SecondaryScale;

        // Positions along the value axis (of the primary or the secondary scale) and the category axis.
        double ValueX(AxisScale scale, double v) => plotLeft + plotWidth * scale.Fraction(v);
        double ValueY(AxisScale scale, double v) => plotBottom - plotHeight * scale.Fraction(v);
        double ValuePosition(AxisScale scale, double v) => horizontalBars ? ValueX(scale, v) : ValueY(scale, v);
        double Baseline(AxisScale scale) => scale.LogBase > 1 ? scale.Min : Math.Clamp(0, scale.Min, scale.Max);
        int Slot(int i) => chart.ReverseCategories ? categories - 1 - i : i;
        bool between = chart.CategoriesBetween || chart.Kind is ChartKind.Column or ChartKind.Bar;
        // t is the zero-based category position, fractional for points between categories (trendlines).
        double SlotAt(double t) => chart.ReverseCategories ? categories - 1 - t : t;
        double CategoryAt(double t) => between ? plotLeft + (SlotAt(t) + 0.5) * plotWidth / categories
            : categories > 1 ? plotLeft + SlotAt(t) * plotWidth / (categories - 1) : plotLeft + plotWidth / 2;
        double CategoryX(int i) => CategoryAt(i);
        var errorBars = new List<(ChartSeries Series, int Index, double Across, double Value, AxisScale Scale)>();

        // ---- gridlines and value labels
        // Word: a bar chart's axis of one interval shows its last label and gridline only while the plot is at least as wide as that label (measured in Word 2021
        // at 8, 10 and 14 pt with "10", "100" and "1000": bracketed to 0.987..1.030 of the width by 30 samples, t54); the plot still gives way by half of it.
        bool hideLastTick = horizontalBars && _wordPlot is not null && chart.Ticks.Count == 2 && plotWidth < MeasureChartText(chart.Ticks[^1].Label, valueFont);
        foreach (var tick in chart.Ticks)
        {
            if (hideLastTick && tick == chart.Ticks[^1]) break;
            if (horizontalBars)
            {
                double tx = ValueX(primary, tick.Value);
                if (chart.MajorGridlines) items.Add(new LineItem(tx, plotTop, tx, plotBottom, chart.GridlineWidth, chart.GridlineColor));
                if (chart.ShowValueAxis && _wordPlot is not null && chart.ReverseCategories && valueAngle == 0) PlaceText(tick.Label, valueFont, tx, plotTop - 18.9 * valueFont.FontSize / 10, Anchor.Middle, false, 0, items); // Word: above the plot, baseline 8.78 pt over it, scaling with the font INFERRED (measured)
                else if (chart.ShowValueAxis) PlaceTurnedBelow(tick.Label, valueFont, tx, plotBottom + LabelDrop(valueFont), valueAngle, items);
            }
            else
            {
                double ty = ValueY(primary, tick.Value);
                if (chart.MajorGridlines) items.Add(new LineItem(plotLeft, ty, plotRight, ty, chart.GridlineWidth, chart.GridlineColor));
                if (!chart.ShowValueAxis) { }
                else if (valueAngle == 0 && _wordPlot is not null && chart.ReverseCategories) PlaceText(tick.Label, valueFont, plotRight + 8.67 * valueFont.FontSize / 10, ty + CenterShift(valueFont), Anchor.Start, true, 0, items); // Word: right of the axis, 8.67 pt (measured)
                else if (valueAngle == 0) PlaceText(tick.Label, valueFont, plotLeft - AxisLabelGap(valueFont), ty + CenterShift(valueFont), Anchor.End, true, 0, items);
                else
                {
                    // A turned label is centered in the box it fills, which ends 5 pt left of the axis.
                    double across = Across(MeasureChartText(tick.Label, valueFont), valueFont.FontSize * 1.25, valueAngle);
                    PlaceText(tick.Label, valueFont, plotLeft - 5 - across / 2, ty, Anchor.Middle, true, valueAngle, items);
                }
            }
        }
        if (secondary && !horizontalBars)
            foreach (var tick in chart.SecondaryTicks)
                PlaceText(tick.Label, secondaryFont, plotRight + 5, ValueY(secondaryScale, tick.Value), Anchor.Start, true, 0, items);

        // ---- series: the first chart type, then the further types of a combination chart
        var labels = new List<(string Text, double X, double Y, bool Inside, Color Fill, ChartTextStyle? Style, LabelSide Side)>();
        var groups = new List<ChartGroup> { new(chart.Kind, chart.Grouping, chart.Series, false, chart.GapWidth, chart.Overlap) };
        groups.AddRange(chart.ExtraGroups);
        foreach (var group in groups)
        {
            var scale = group.Secondary ? secondaryScale : primary;
            var list = group.Series;
            int seriesCount = list.Count;
            var totals = new double[categories];
            if (group.Grouping == ChartGrouping.PercentStacked)
                foreach (var s in list)
                    for (int i = 0; i < categories; i++) totals[i] += i < s.Values.Count && s.Values[i] is { } v ? Math.Abs(v) : 0;
            double Scaled(ChartSeries s, int i) => i < s.Values.Count && s.Values[i] is { } v ? group.Grouping == ChartGrouping.PercentStacked ? (totals[i] > 0 ? v / totals[i] : 0) : v : 0;

            if (group.Kind is ChartKind.Column or ChartKind.Bar)
            {
                double band = (horizontalBars ? plotHeight : plotWidth) / categories;
                bool stacked = group.Grouping != ChartGrouping.Clustered;
                double overlap = stacked ? 1 : group.Overlap / 100, gap = group.GapWidth / 100;
                int perGroup = stacked ? 1 : Math.Max(seriesCount, 1);
                double barWidth = band / (perGroup - (perGroup - 1) * overlap + gap);
                double groupWidth = barWidth * (perGroup - (perGroup - 1) * overlap);
                double baseline = Baseline(scale);
                var positive = new double[categories];
                var negative = new double[categories];
                for (int j = 0; j < seriesCount; j++)
                {
                    var s = list[j];
                    for (int i = 0; i < categories; i++)
                    {
                        if (i >= s.Values.Count || s.Values[i] is null) continue;
                        double value = Scaled(s, i), from, to;
                        if (stacked)
                        {
                            if (value >= 0) { from = positive[i]; to = from + value; positive[i] = to; }
                            else { from = negative[i]; to = from + value; negative[i] = to; }
                        }
                        else (from, to) = (baseline, value);
                        double offset = stacked ? -barWidth / 2 : -groupWidth / 2 + j * barWidth * (1 - overlap);
                        var color = s.Color;
                        double p0 = ValuePosition(scale, from), p1 = ValuePosition(scale, to);
                        if (horizontalBars)
                        {
                            double center = plotBottom - (Slot(i) + 0.5) * band;
                            double ya = Math.Min(p0, p1), yb = Math.Max(p0, p1);
                            // In horizontal bar charts the first series sits lowest in each group.
                            double slot = stacked || chart.ReverseCategories ? center + offset : center - offset - barWidth; // reversed: the first series on top (measured in Word 2021)
                            AddFaded(items, s.Alpha, new RectItem(ya, slot, Math.Max(yb - ya, 0), barWidth, color));
                            AddBarOutline(items, s, ya, slot, Math.Max(yb - ya, 0), barWidth);
                            errorBars.Add((s, i, slot + barWidth / 2, stacked ? to : value, scale));
                            if (s.Labels is { } l && i < l.Count && l[i].Length > 0)
                            {
                                double cy = slot + barWidth / 2;
                                (double lx, bool inside, LabelSide side) = (LabelPlacementAt(s, i) ?? (stacked ? ChartLabelPlacement.Center : ChartLabelPlacement.OutsideEnd), stacked) switch
                                {
                                    (ChartLabelPlacement.Center, _) => ((ya + yb) / 2, true, LabelSide.Center),
                                    (ChartLabelPlacement.InsideEnd, _) => value >= 0 ? (yb - 3, true, LabelSide.Left) : (ya + 3, true, LabelSide.Right),
                                    (ChartLabelPlacement.InsideBase, _) => value >= 0 ? (ya + 3, true, LabelSide.Right) : (yb - 3, true, LabelSide.Left),
                                    (_, true) => ((ya + yb) / 2, true, LabelSide.Center),
                                    _ => value >= 0 ? (yb + 3, false, LabelSide.Right) : (ya - 3, false, LabelSide.Left),
                                };
                                labels.Add((l[i], lx, cy, inside, color, LabelStyleAt(s, i), side));
                            }
                        }
                        else
                        {
                            double center = plotLeft + (Slot(i) + 0.5) * band;
                            double xLeft = chart.ReverseCategories ? center - offset - barWidth : center + offset, ya = Math.Min(p0, p1), yb = Math.Max(p0, p1);
                            AddFaded(items, s.Alpha, new RectItem(xLeft, ya, barWidth, Math.Max(yb - ya, 0), color));
                            AddBarOutline(items, s, xLeft, ya, barWidth, Math.Max(yb - ya, 0));
                            errorBars.Add((s, i, xLeft + barWidth / 2, stacked ? to : value, scale));
                            if (s.Labels is { } l && i < l.Count && l[i].Length > 0)
                            {
                                double cx = xLeft + barWidth / 2;
                                (double ly, bool inside, LabelSide side) = (LabelPlacementAt(s, i) ?? (stacked ? ChartLabelPlacement.Center : ChartLabelPlacement.OutsideEnd), stacked) switch
                                {
                                    (ChartLabelPlacement.Center, _) => ((ya + yb) / 2, true, LabelSide.Center),
                                    (ChartLabelPlacement.InsideEnd, _) => value >= 0 ? (ya + 2, true, LabelSide.Below) : (yb - 2, true, LabelSide.Above),
                                    (ChartLabelPlacement.InsideBase, _) => value >= 0 ? (yb - 2, true, LabelSide.Above) : (ya + 2, true, LabelSide.Below),
                                    (_, true) => ((ya + yb) / 2, true, LabelSide.Center),
                                    _ => value >= 0 ? (ya - 2, false, LabelSide.Above) : (yb + 2, false, LabelSide.Below),
                                };
                                labels.Add((l[i], cx, ly, inside, color, LabelStyleAt(s, i), side));
                            }
                        }
                    }
                }
            }
            else if (group.Kind == ChartKind.Area)
            {
                var cumulative = new double[categories];
                double baseline = Baseline(scale);
                for (int j = 0; j < seriesCount; j++)
                {
                    var s = list[j];
                    var below = (double[])cumulative.Clone();
                    var tops = new double[categories];
                    for (int i = 0; i < categories; i++)
                    {
                        double value = i < s.Values.Count && s.Values[i] is not null ? Scaled(s, i) : 0;
                        tops[i] = group.Grouping == ChartGrouping.Clustered ? value : below[i] + value;
                        if (group.Grouping != ChartGrouping.Clustered) cumulative[i] = tops[i];
                        if (s.Labels is { } l && i < l.Count && l[i].Length > 0) labels.Add((l[i], CategoryX(i), ValueY(scale, tops[i]) + font.FontSize, false, s.Color, LabelStyleAt(s, i), LabelSide.Auto));
                    }
                    var order = Enumerable.Range(0, categories).OrderBy(CategoryX).ToList();
                    var polygon = order.Select(i => (CategoryX(i), ValueY(scale, tops[i]))).ToList();
                    foreach (int i in Enumerable.Reverse(order))
                        polygon.Add((CategoryX(i), ValueY(scale, group.Grouping == ChartGrouping.Clustered ? baseline : below[i])));
                    if (polygon.Count >= 3) AddFaded(items, s.Alpha, new PolygonItem(polygon, s.Color));
                    for (int i = 0; i < categories; i++) if (i < s.Values.Count && s.Values[i] is not null) errorBars.Add((s, i, CategoryX(i), tops[i], scale));
                }
            }
            else if (group.Kind == ChartKind.Line)
            {
                var cumulative = new double[categories];
                if (chart.HiLowLines && !group.Secondary)
                    for (int i = 0; i < categories; i++)
                    {
                        var vs = list.Where(q => i < q.Values.Count && q.Values[i] is not null).Select(q => q.Values[i]!.Value).ToList();
                        if (vs.Count >= 2) items.Add(new LineItem(CategoryX(i), ValueY(scale, vs.Max()), CategoryX(i), ValueY(scale, vs.Min()), chart.HiLowWidth ?? 1, chart.HiLowColor ?? new Color(0x40, 0x40, 0x40)));
                    }
                if (chart.UpDownBars && !group.Secondary && list.Count >= 2)
                {
                    double bodyWidth = plotWidth / categories / (1 + chart.UpDownGap / 100);
                    for (int i = 0; i < categories; i++)
                    {
                        if (i >= list[0].Values.Count || i >= list[^1].Values.Count || list[0].Values[i] is not { } open || list[^1].Values[i] is not { } close) continue;
                        double bodyTop = ValueY(scale, Math.Max(open, close)), bodyBottom = ValueY(scale, Math.Min(open, close)), bodyLeft = CategoryX(i) - bodyWidth / 2;
                        items.Add(new RectItem(bodyLeft, bodyTop, bodyWidth, Math.Max(bodyBottom - bodyTop, 0.75), Color.Black));
                        if (close > open && bodyWidth > 1.5 && bodyBottom - bodyTop > 1.5) items.Add(new RectItem(bodyLeft + 0.75, bodyTop + 0.75, bodyWidth - 1.5, bodyBottom - bodyTop - 1.5, Color.White));
                    }
                }
                for (int j = 0; j < seriesCount; j++)
                {
                    var s = list[j];
                    var points = new (double X, double Y)?[categories];
                    for (int i = 0; i < categories; i++)
                    {
                        if (i >= s.Values.Count || s.Values[i] is null) continue;
                        double value = Scaled(s, i);
                        if (group.Grouping != ChartGrouping.Clustered) { cumulative[i] += value; value = cumulative[i]; }
                        points[i] = (CategoryX(i), ValueY(scale, value));
                        errorBars.Add((s, i, CategoryX(i), value, scale));
                        if (s.Labels is { } l && i < l.Count && l[i].Length > 0)
                        {
                            var (px, py) = points[i]!.Value;
                            // Word puts a line's label right of its point unless told otherwise (measured in Word 2021, t59).
                            labels.Add((LabelPlacementAt(s, i) ?? (chart.WordLayout ? ChartLabelPlacement.Right : null)) switch
                            {
                                ChartLabelPlacement.Center => (l[i], px, py, false, s.Color, LabelStyleAt(s, i), LabelSide.Center),
                                ChartLabelPlacement.Below => (l[i], px, py + 6, false, s.Color, LabelStyleAt(s, i), LabelSide.Below),
                                ChartLabelPlacement.Left => (l[i], px - 6, py, false, s.Color, LabelStyleAt(s, i), LabelSide.Left),
                                // Word: 8.5 from the point, 9.6 with markers, whatever the size, and 0.35 lower (measured in Word 2021 at 8 to 14 pt, t59).
                                ChartLabelPlacement.Right => chart.WordLayout ? (l[i], px + (s.Marker ? 9.6 : 8.5), py + 0.35, false, s.Color, LabelStyleAt(s, i), LabelSide.Right)
                                    : (l[i], px + 6, py, false, s.Color, LabelStyleAt(s, i), LabelSide.Right),
                                _ => (l[i], px, py - 6, false, s.Color, LabelStyleAt(s, i), LabelSide.Auto),
                            });
                        }
                    }
                    if (s.Line) DrawPolyline(points, s.Smooth, s.StrokeWidth, s.StrokeColor, items);
                    if (s.Marker || s.PointMarkers is not null)
                        for (int i = 0; i < points.Length; i++)
                            if (points[i] is { } q)
                                DrawMarkerAt(items, q.X, q.Y, s, i, s.Marker);
                }
            }
        }

        // ---- error bars and trendlines, clipped to the plot
        var overlays = new List<LayoutItem>();
        foreach (var (s, i, across, value, scale) in errorBars)
            foreach (var bars in s.ErrorBars ?? [])
            {
                if (bars.Horizontal != horizontalBars || i >= bars.Plus.Count) continue;
                double a = ValuePosition(scale, value - bars.Minus[i]), b = ValuePosition(scale, value + bars.Plus[i]);
                DrawErrorBar(overlays, horizontalBars, across, a, b, bars);
            }
        // A trendline follows what is plotted: the stacked totals of stacked groups, the values themselves otherwise. Horizontal bars
        // run it along the value axis with the categories up the side.
        double BarCategoryAt(double t) => plotBottom - (SlotAt(t) + 0.5) * plotHeight / categories;
        var trendLabels = new List<LayoutItem>();
        foreach (var group in groups)
            foreach (var s in group.Series)
                if (s.Trendline is { } trend)
                {
                    var scale = group.Secondary ? secondaryScale : primary;
                    var known = errorBars.Where(e => ReferenceEquals(e.Series, s)).OrderBy(e => e.Index).Select(e => ((double)e.Index + 1, e.Value)).ToList();
                    if (known.Count == 0) continue;
                    var curve = ChartTrendlines.Fit(trend, known, known.Min(k => k.Item1), known.Max(k => k.Item1));
                    var drawn = curve.Select(q => horizontalBars ? (ValueX(scale, q.Y), BarCategoryAt(q.X - 1)) : (CategoryAt(q.X - 1), ValueY(scale, q.Y))).ToList();
                    DrawTrendline(overlays, drawn, trend);
                    if (drawn.Count > 0) AddTrendlineLabel(trendLabels, trend, known, drawn[^1], font, plotLeft, plotTop, plotRight, plotBottom);
                }
        if (overlays.Count > 0)
        {
            items.Add(new PushItem((plotLeft, plotTop, plotWidth, plotHeight)));
            items.AddRange(overlays);
            items.Add(new PopItem());
        }
        items.AddRange(trendLabels);

        // ---- category axis line and labels
        // Word's tick marks: 3.02 pt major, 2.31 pt minor on the value axis (a fifth of the major step) and 2.23 pt on the category axis (at 10 pt text, 2.41 major at 8 pt: 0.302 em; the scaling of the minor ones is INFERRED) (the slot centers and the
        // last boundary), in their axis line's color and width. Measured (out, in, cross; minor out only); the place on a mid-plot axis is INFERRED.
        double tickScale = chart.FontSize;
        double valueWidth = chart.ValueAxisWidth ?? chart.AxisLineWidth, categoryWidth2 = chart.CategoryAxisWidth ?? chart.AxisLineWidth;
        void ValueTick(double at, double length, ChartTickMark mark)
        {
            var (inward, outward) = TickSpan(mark, length);
            if (horizontalBars) items.Add(new LineItem(at, plotBottom - inward, at, plotBottom + outward, valueWidth, chart.ValueAxisColor));
            else items.Add(new LineItem(plotLeft - outward, at, plotLeft + inward, at, valueWidth, chart.ValueAxisColor));
        }
        if (chart.ShowValueAxis && (chart.ValueAxisTicks != ChartTickMark.None || chart.ValueAxisMinorTicks == ChartTickMark.Out))
        {
            if (chart.ValueAxisMinorTicks == ChartTickMark.Out && chart.Ticks.Count > 1 && chart.LogBase == 0)
                for (int t = 0; t < chart.Ticks.Count - 1; t++)
                    for (int m = 0; m < 5; m++)
                    {
                        double v = chart.Ticks[t].Value + (chart.Ticks[t + 1].Value - chart.Ticks[t].Value) * m / 5;
                        ValueTick(horizontalBars ? ValueX(primary, v) : ValueY(primary, v), 0.231 * tickScale, ChartTickMark.Out);
                    }
            if (chart.ValueAxisMinorTicks == ChartTickMark.Out && chart.Ticks.Count > 1 && chart.LogBase == 0) ValueTick(horizontalBars ? ValueX(primary, chart.Ticks[^1].Value) : ValueY(primary, chart.Ticks[^1].Value), 0.231 * tickScale, ChartTickMark.Out);
            foreach (var tick in hideLastTick ? chart.Ticks.Take(1) : chart.Ticks) ValueTick(horizontalBars ? ValueX(primary, tick.Value) : ValueY(primary, tick.Value), 0.302 * tickScale, chart.ValueAxisTicks);
        }
        if (chart.ShowCategoryAxis && (chart.CategoryAxisTicks != ChartTickMark.None || chart.CategoryAxisMinorTicks == ChartTickMark.Out))
        {
            // One mark at every slot boundary, on the axis line (where the axis crosses is INFERRED from the line's position).
            double crossAt = Baseline(primary);
            void CategoryTick(double k, double length, ChartTickMark mark)
            {
                var (inward, outward) = TickSpan(mark, length);
                if (horizontalBars) { double ty = plotTop + k * plotHeight / categories, ax = ValueX(primary, crossAt); items.Add(new LineItem(ax - outward, ty, ax + inward, ty, categoryWidth2, chart.CategoryAxisColor)); }
                else { double tx = plotLeft + k * plotWidth / categories, ay = ValueY(primary, crossAt); items.Add(new LineItem(tx, ay - inward, tx, ay + outward, categoryWidth2, chart.CategoryAxisColor)); }
            }
            if (chart.CategoryAxisMinorTicks == ChartTickMark.Out)
            {
                for (int k = 0; k < categories; k++) CategoryTick(k + 0.5, 0.223 * tickScale, ChartTickMark.Out);
                CategoryTick(categories, 0.223 * tickScale, ChartTickMark.Out);
            }
            for (int k = 0; k <= categories; k++) CategoryTick(k, 0.302 * tickScale, chart.CategoryAxisTicks);
        }
        if (chart.ShowValueAxis)
        {
            if (horizontalBars)
            {
                double vy = _wordPlot is not null && chart.ReverseCategories ? plotTop : plotBottom; // Word moves the value axis to the reversed categories' start
                items.Add(new LineItem(plotLeft, vy, plotRight, vy, valueWidth, chart.ValueAxisColor));
            }
            else
            {
                double vx = _wordPlot is not null && chart.ReverseCategories ? plotRight : plotLeft; // Word moves the value axis to the reversed categories' start
                items.Add(new LineItem(vx, plotTop, vx, plotBottom, valueWidth, chart.ValueAxisColor));
            }
        }
        if (chart.ShowCategoryAxis)
        {
            double crossing = Baseline(primary);
            if (horizontalBars)
            {
                double ax = ValueX(primary, crossing);
                items.Add(new LineItem(ax, plotTop, ax, plotBottom, categoryWidth2, chart.CategoryAxisColor));
                double band = plotHeight / categories;
                for (int i = 0; i < categories && i < chart.Categories.Count; i++)
                {
                    double y = plotBottom - (Slot(i) + 0.5) * band;
                    double across = Across(MeasureChartText(chart.Categories[i], categoryFont), categoryFont.FontSize * 1.25, barCategoryAngle);
                    if (_wordPlot is not null && _wordBarTurned)
                    {
                        if (i % _wordBarTurnStride != 0) continue;
                        // Word: the baseline's end stands 0.2 + 1.0 em left of the plot, 0.25 em below the category's centre (fitted to the ink at 8, 10 and 14 pt).
                        var (pitch, ascent, descent) = LineMetrics(categoryFont);
                        double toBaseline = (pitch - (ascent + descent)) / 2 + ascent, fs = categoryFont.FontSize;
                        PlaceText(chart.Categories[i], categoryFont, plotLeft - 0.2 - 1.0 * fs - toBaseline * 0.7071, y + WordBarTurnDrop * fs - toBaseline * 0.7071, Anchor.End, false, 45, items);
                    }
                    else if (barCategoryAngle != 0)
                        PlaceText(chart.Categories[i], categoryFont, labelsAtFar ? plotRight + 5 + across / 2 : plotLeft - 5 - across / 2, y, Anchor.Middle, true, barCategoryAngle, items);
                    else if (labelsAtFar) PlaceText(chart.Categories[i], categoryFont, plotRight + 5, y, Anchor.Start, true, 0, items);
                    else if (_wordBarLabels is { } wrapped && i < wrapped.Lines.Count && wrapped.Lines[i].Count > 1)
                    {
                        // Word (measured, 2021): the lines stand 1.15 em apart as a block centred on the category, right-aligned at the gap, each line centred in the block.
                        // Only the lines that fit the category's band are kept, the last one cut with a "…" (FitWordBarLines) that hangs past the line: the cut line is centred,
                        // and counts towards the block, by its kept text alone (measured in Word 2021 at 8 to 14 pt, t31 and t32).
                        var lines = FitWordBarLines(wrapped.Lines[i], band, wrapped.Cap, categoryFont);
                        double own = lines.Max(l => WordBarLineWidth(l, categoryFont)), step = 1.15 * categoryFont.FontSize, mid = plotLeft - AxisLabelGap(categoryFont) - own / 2;
                        for (int k = 0; k < lines.Count; k++)
                            PlaceText(lines[k], categoryFont, mid - WordBarLineWidth(lines[k], categoryFont) / 2, y + CenterShift(categoryFont) + (k - (lines.Count - 1) / 2.0) * step, Anchor.Start, true, 0, items);
                    }
                    else PlaceText(chart.Categories[i], categoryFont, plotLeft - AxisLabelGap(categoryFont), y + CenterShift(categoryFont), Anchor.End, true, 0, items);
                }
            }
            else
            {
                double ay = ValueY(primary, crossing);
                items.Add(new LineItem(plotLeft, ay, plotRight, ay, categoryWidth2, chart.CategoryAxisColor));
                for (int i = 0; i < categories && i < chart.Categories.Count; i += (int)stride)
                {
                    double cx = CategoryX(i);
                    if (labelsAtFar && rotateLabels)
                    {
                        // Above the axis a counter-clockwise label starts at its tick and a clockwise one ends there.
                        double slant = 3 * Math.Abs(Math.Cos(labelAngle * Math.PI / 180));
                        if (labelAngle > 0) PlaceText(chart.Categories[i], categoryFont, cx - slant, plotTop - 6, Anchor.Start, true, labelAngle, items);
                        else PlaceText(chart.Categories[i], categoryFont, cx + slant, plotTop - 6, Anchor.End, true, labelAngle, items);
                    }
                    else if (labelsAtFar) PlaceText(chart.Categories[i], categoryFont, cx, plotTop - 4 - labelHeight, Anchor.Middle, false, 0, items);
                    else if (_wordCategories is { } wordLabels) PlaceWordCategory(wordLabels, i, categoryFont, cx, plotBottom, items);
                    else if (rotateLabels)
                    {
                        // Turned counter-clockwise (positive) the text ends at its tick; clockwise it starts there. A upright column of text is centered on the tick.
                        double turn = Math.Pow(Math.Sin(labelAngle * Math.PI / 180), 2) * (3 + labelHeight / 2);
                        if (labelAngle > 0) PlaceText(chart.Categories[i], categoryFont, cx + 3 - turn, plotBottom + 5, Anchor.End, false, labelAngle, items);
                        else PlaceText(chart.Categories[i], categoryFont, cx - 3 + turn, plotBottom + 5, Anchor.Start, false, labelAngle, items);
                    }
                    else PlaceText(chart.Categories[i], categoryFont, cx, plotBottom + LabelDrop(categoryFont), Anchor.Middle, false, 0, items);
                }
            }
        }

        // ---- data labels last, on top of the series
        foreach (var (text, lx, ly, inside, fill, pointStyle, side) in labels)
        {
            var labelFont = Styled(Styled(font with { Color = chart.TextColor ?? ChartText }, styles.DataLabels), pointStyle);
            if (side != LabelSide.Auto)
            {
                switch (side)
                {
                    case LabelSide.Center: PlaceText(text, labelFont, lx, ly, Anchor.Middle, true, 0, items); break;
                    case LabelSide.Above: PlaceText(text, labelFont, lx, ly - labelFont.FontSize * 1.25 * (1 + text.Count(c => c == '\n')), Anchor.Middle, false, 0, items); break;
                    case LabelSide.Below: PlaceText(text, labelFont, lx, ly, Anchor.Middle, false, 0, items); break;
                    case LabelSide.Left: PlaceText(text, labelFont, lx, ly, Anchor.End, true, 0, items); break;
                    default: PlaceText(text, labelFont, lx, ly, Anchor.Start, true, 0, items); break;
                }
                continue;
            }
            if (horizontalBars && !inside) PlaceText(text, labelFont, lx, ly, Anchor.Start, true, 0, items);
            else PlaceText(text, labelFont, lx, inside ? ly : ly - labelFont.FontSize * 1.25, Anchor.Middle, inside, 0, items);
        }
    }

    /// <summary>Adds a filled item, painted with the series' opacity when it is translucent.</summary>
    private static void AddFaded(List<LayoutItem> items, double alpha, LayoutItem item)
    {
        if (alpha >= 1) { items.Add(item); return; }
        items.Add(new PushItem(null, Opacity: alpha));
        items.Add(item);
        items.Add(new PopItem());
    }

    /// <summary>
    /// An error bar with end caps: along the value axis from <paramref name="from"/> to <paramref name="to"/> (positions on that axis) at
    /// <paramref name="across"/> on the other one; <paramref name="alongX"/> when the bar runs horizontally.
    /// </summary>
    private static void DrawErrorBar(List<LayoutItem> items, bool alongX, double across, double from, double to, ChartErrorBars bars)
    {
        var color = bars.Color ?? Color.Black;
        const double cap = 3;
        if (alongX)
        {
            items.Add(new LineItem(from, across, to, across, bars.Width, color));
            if (bars.EndCap) { items.Add(new LineItem(from, across - cap, from, across + cap, bars.Width, color)); items.Add(new LineItem(to, across - cap, to, across + cap, bars.Width, color)); }
        }
        else
        {
            items.Add(new LineItem(across, from, across, to, bars.Width, color));
            if (bars.EndCap) { items.Add(new LineItem(across - cap, from, across + cap, from, bars.Width, color)); items.Add(new LineItem(across - cap, to, across + cap, to, bars.Width, color)); }
        }
    }

    /// <summary>
    /// Prints the equation and R² of a trendline (when it asks for them) just above its far end, kept inside the plot, right-aligned to the end.
    /// </summary>
    private void AddTrendlineLabel(List<LayoutItem> items, ChartTrendline trend, IReadOnlyList<(double X, double Y)> data, (double X, double Y) end,
        RunProperties font, double plotLeft, double plotTop, double plotRight, double plotBottom)
    {
        if (!trend.ShowEquation && !trend.ShowRSquared) return;
        if (ChartTrendlines.Describe(trend, data) is not var (equation, r2)) return;
        var lines = new List<string>();
        if (trend.ShowEquation) lines.Add(equation);
        if (trend.ShowRSquared) lines.Add("R² = " + (trend.NumberFormatter is { } format ? format(r2) : ChartTrendlines.Number(Math.Round(r2, 4))));
        var labelFont = Styled(font, trend.LabelStyle);
        double pitch = labelFont.FontSize * 1.25;
        double width = lines.Max(l => MeasureChartText(l, labelFont));
        double x1 = Math.Clamp(end.X, plotLeft + width, Math.Max(plotRight, plotLeft + width));
        double y0 = Math.Clamp(end.Y - 4 - lines.Count * pitch, plotTop, Math.Max(plotBottom - lines.Count * pitch, plotTop));
        if (trend.LabelPosition is { } by)
        {
            // Placed by hand: from the chart's corner, or moved from the automatic spot by a fraction of the chart's size.
            var (cx, cy, cw, ch) = _chartRect;
            double left = by.FromEdge ? cx + by.X * cw : x1 - width + by.X * cw, top = by.FromEdge ? cy + by.Y * ch : y0 + by.Y * ch;
            for (int i = 0; i < lines.Count; i++) PlaceText(lines[i], labelFont, left, top + i * pitch, Anchor.Start, false, 0, items);
            return;
        }
        for (int i = 0; i < lines.Count; i++) PlaceText(lines[i], labelFont, x1, y0 + i * pitch, Anchor.End, false, 0, items);
    }

    private static void DrawTrendline(List<LayoutItem> items, List<(double X, double Y)> points, ChartTrendline trend)
    {
        for (int k = 0; k + 1 < points.Count; k++)
            items.Add(new LineItem(points[k].X, points[k].Y, points[k + 1].X, points[k + 1].Y, trend.Width, trend.Color, trend.Dashed ? LineStyle.Dashed : LineStyle.Solid));
    }

    /// <summary>
    /// Joins points with straight segments, or with a smooth curve through them (a Catmull-Rom spline, which Excel's smoothing
    /// resembles). Missing points break the line.
    /// </summary>
    private static void DrawPolyline((double X, double Y)?[] points, bool smooth, double width, Color color, List<LayoutItem> items)
    {
        int i = 0;
        while (i < points.Length)
        {
            if (points[i] is null) { i++; continue; }
            int j = i;
            while (j + 1 < points.Length && points[j + 1] is not null) j++;
            var run = points[i..(j + 1)].Select(p => p!.Value).ToList();
            var path = smooth && run.Count > 1 ? new List<PathPoint> { new(run[0].X, run[0].Y, PathPointKind.Move) } : null;
            for (int k = 0; k + 1 < run.Count; k++)
            {
                if (path is null)
                {
                    items.Add(new LineItem(run[k].X, run[k].Y, run[k + 1].X, run[k + 1].Y, width, color));
                    continue;
                }
                // Catmull-Rom tangents, at either end of the run a third of the span; both of a span's control vectors then shrink by one factor until neither
                // is longer than half the span (measured in Word 2021 on 534 points of 34 charts, t58; Excel and PowerPoint share its chart engine, INFERRED).
                var p0 = k > 0 ? run[k - 1] : (X: 2 * run[k].X - run[k + 1].X, Y: 2 * run[k].Y - run[k + 1].Y); var p1 = run[k]; var p2 = run[k + 1];
                var p3 = k + 2 < run.Count ? run[k + 2] : (X: 2 * p2.X - p1.X, Y: 2 * p2.Y - p1.Y);
                var (t1, t2) = ((X: (p2.X - p0.X) / 6, Y: (p2.Y - p0.Y) / 6), (X: (p3.X - p1.X) / 6, Y: (p3.Y - p1.Y) / 6));
                double longest = Math.Max(Math.Sqrt(t1.X * t1.X + t1.Y * t1.Y), Math.Sqrt(t2.X * t2.X + t2.Y * t2.Y));
                double half = Math.Sqrt((p2.X - p1.X) * (p2.X - p1.X) + (p2.Y - p1.Y) * (p2.Y - p1.Y)) / 2, f = longest > half ? half / longest : 1;
                path.Add(new(p1.X + f * t1.X, p1.Y + f * t1.Y, PathPointKind.Curve));
                path.Add(new(p2.X - f * t2.X, p2.Y - f * t2.Y, PathPointKind.Curve));
                path.Add(new(p2.X, p2.Y, PathPointKind.Curve));
            }
            if (path is not null) items.Add(new PathItem(path, null, color, width));
            i = j + 1;
        }
    }

    /// <summary>The color of a data label drawn over a fill: the chart's own text color when it has one, otherwise one that stands out.</summary>
    private static Color LabelColor(SheetChart chart, Color fill) => chart.TextColor ?? ContrastColor(fill);

    private static Color ContrastColor(Color fill) =>
        0.299 * fill.R + 0.587 * fill.G + 0.114 * fill.B > 160 ? new Color(0x40, 0x40, 0x40) : Color.White;

    // ------------------------------------------------------------------ pie

    private static void StrokeRect(double x, double y, double w, double h, Color color, double width, List<LayoutItem> items) =>
        items.Add(new PathItem([new(x, y, PathPointKind.Move), new(x + w, y, PathPointKind.Line), new(x + w, y + h, PathPointKind.Line), new(x, y + h, PathPointKind.Line), new(0, 0, PathPointKind.Close)], null, color, width));

    private void EmitPie(SheetChart chart, double left, double top, double right, double bottom, RunProperties font, List<LayoutItem> items)
    {
        if (chart.Series.Count == 0) return;
        // Labels outside the pie (and best-fit ones, which may end up there) need room around it.
        bool outside = chart.Kind == ChartKind.Pie && chart.Series[0].LabelPlacements is { } places && places.Any(p => p is ChartLabelPlacement.OutsideEnd or ChartLabelPlacement.BestFit);
        double radius = Math.Min(right - left, bottom - top) / 2 - (_wordPlot is not null && !outside ? 0 : 4) - (outside ? font.FontSize * 2 : 0);
        // Word shrinks a labelled pie to 0.875 r - 1.37 whatever the text size, the centre kept (measured in Word 2021: 8 pies, r 59 to 129, 8 to 14 pt,
        // default best-fit labels, within 0.03; other placements UNMEASURED).
        if (_wordPlot is not null && chart.Series[0].Labels is { } pieLabels && pieLabels.Any(t => t.Length > 0)) radius = 0.875 * radius - 1.37;
        if (radius < 5) return;
        double cx = (left + right) / 2, cy = (top + bottom) / 2;
        // Word fills and strokes a pie's plot area as the square around the pie (measured in Word 2021: 2r a side, centred on the pie).
        if (_wordPlot is not null)
        {
            if (chart.PlotBackground is { } pieFill) items.Add(new RectItem(cx - radius, cy - radius, 2 * radius, 2 * radius, pieFill));
            if (chart.PlotBorder is { } pieLine) StrokeRect(cx - radius, cy - radius, 2 * radius, 2 * radius, pieLine, chart.PlotBorderWidth, items);
        }
        var labels = new List<PieLabel>();
        if (chart.Kind == ChartKind.Pie)
            DrawSlices(chart, chart.Series[0], cx, cy, 0, radius, labels, items);
        else
        {
            // Doughnut: the first series is the innermost ring.
            double hole = radius * chart.HoleSize, ring = (radius - hole) / chart.Series.Count;
            for (int k = 0; k < chart.Series.Count; k++)
                DrawSlices(chart, chart.Series[k], cx, cy, hole + k * ring, hole + (k + 1) * ring, labels, items);
        }
        foreach (var label in labels)
        {
            RunProperties StyleFor(Color? color) => Styled(Styled(font with { Color = color }, chart.TextStyles.DataLabels), label.Style);
            var style = StyleFor(font.Color);
            double mid = label.MidAngle * Math.PI / 180, cos = Math.Cos(mid), sin = Math.Sin(mid);
            var placement = label.Placement;
            if (placement == ChartLabelPlacement.BestFit)
            {
                // Inside when the text fits across the slice at that radius, else outside.
                double textWidth = BuildBlock(ChartCell(label.Text, style), label.Text, 1e7).Width, chord = 2 * label.Radius * 0.65 * Math.Sin(Math.Min(label.Sweep, 180) / 2 * Math.PI / 180);
                placement = textWidth + 4 <= chord && textWidth + 4 <= label.Radius * 0.9 ? null : ChartLabelPlacement.OutsideEnd;
            }
            if (placement == ChartLabelPlacement.OutsideEnd && label.Inner <= 0)
            {
                // Beside the rim, in the plain text color; the side follows where the slice's middle points.
                double gap = 5;
                var anchor = cos > 0.3 ? Anchor.Start : cos < -0.3 ? Anchor.End : Anchor.Middle;
                double ox = cx + (label.Radius + gap) * cos, oy = cy + (label.Radius + gap) * sin;
                // Straight above or below the pie the text is pushed clear of the rim by half its own height.
                if (anchor == Anchor.Middle) oy += sin * style.FontSize * 0.7 * (1 + label.Text.Count(c => c == '\n'));
                PlaceText(label.Text, style, ox, oy, anchor, true, 0, items);
                continue;
            }
            if (_wordPlot is not null && label.Placement is null && label.Inner <= 0)
            {
                // Word's default (best fit) inside a pie: the text box stands its half extent along the radius plus 3.8 in from the rim (fitted to 6 Word 2021 pies,
                // 8 to 14 pt, within about 1 pt; the turn off the bisector Word sometimes makes is not modelled).
                var block = BuildBlock(ChartCell(label.Text, style), label.Text, 1e7);
                double half = Math.Abs(cos) * block.Width / 2 + Math.Abs(sin) * WordLineHeight(style) / 2, rho = label.Radius - half - 3.8;
                PlaceText(label.Text, StyleFor(LabelColor(chart, label.Fill)), cx + rho * cos, cy + rho * sin, Anchor.Middle, true, 0, items);
                continue;
            }
            double r = label.Inner > 0 ? (label.Inner + label.Radius) / 2
                : placement switch { ChartLabelPlacement.Center => label.Radius * 0.5, ChartLabelPlacement.InsideEnd => label.Radius * 0.82, _ => label.Radius * 0.65 };
            PlaceText(label.Text, StyleFor(LabelColor(chart, label.Fill)), cx + r * cos, cy + r * sin, Anchor.Middle, true, 0, items);
        }
    }

    /// <summary>A pie or doughnut label to place once all slices are drawn: where its slice's middle points, how wide the slice is, and where the label was asked to go.</summary>
    private readonly record struct PieLabel(string Text, Color Fill, ChartTextStyle? Style, ChartLabelPlacement? Placement, double MidAngle, double Sweep, double Inner, double Radius);

    /// <summary>Draws the slices of one series between two radii (the inner one is 0 for a pie).</summary>
    private static void DrawSlices(SheetChart chart, ChartSeries series, double cx, double cy, double inner, double outer, List<PieLabel> labels, List<LayoutItem> items)
    {
        var values = series.Values.Select(v => v is { } x && x > 0 ? x : 0).ToList();
        double total = values.Sum();
        if (total <= 0) return;
        double start = -90 + chart.FirstSliceAngle; // the first slice begins at 12 o'clock and runs clockwise
        for (int i = 0; i < values.Count; i++)
        {
            if (values[i] <= 0) continue;
            double sweep = values[i] / total * 360;
            var color = series.PointColors is { } pc && i < pc.Count ? pc[i] : ChartColor(i);
            int steps = Math.Max(2, (int)Math.Ceiling(sweep / 3));
            var points = new List<(double X, double Y)>();
            if (inner <= 0) points.Add((cx, cy));
            for (int k = 0; k <= steps; k++)
            {
                double angle = (start + sweep * k / steps) * Math.PI / 180;
                points.Add((cx + outer * Math.Cos(angle), cy + outer * Math.Sin(angle)));
            }
            if (inner > 0)
                for (int k = steps; k >= 0; k--)
                {
                    double angle = (start + sweep * k / steps) * Math.PI / 180;
                    points.Add((cx + inner * Math.Cos(angle), cy + inner * Math.Sin(angle)));
                }
            items.Add(new PolygonItem(points, color));
            if (values.Count > 1 && !chart.WordLayout) // Word 2016 draws no outline between the slices of a default pie
            {
                double a0 = start * Math.PI / 180, a1 = (start + sweep) * Math.PI / 180;
                items.Add(new LineItem(cx + inner * Math.Cos(a0), cy + inner * Math.Sin(a0), cx + outer * Math.Cos(a0), cy + outer * Math.Sin(a0), 0.75, Color.White));
                items.Add(new LineItem(cx + inner * Math.Cos(a1), cy + inner * Math.Sin(a1), cx + outer * Math.Cos(a1), cy + outer * Math.Sin(a1), 0.75, Color.White));
            }
            if (series.Labels is { } l && i < l.Count && l[i].Length > 0)
                labels.Add(new PieLabel(l[i], color, LabelStyleAt(series, i), LabelPlacementAt(series, i), start + sweep / 2, sweep, inner, outer));
            start += sweep;
        }
    }
}

/// <summary>Draws the charts of a text document: each <see cref="ChartItem"/> is replaced by the items of the chart drawn into its box.</summary>
internal static class ChartItems
{
    public static void Expand(LayoutDocument document, LayoutOptions options)
    {
        SheetLayoutEngine? engine = null;
        foreach (var page in document.Pages)
        {
            var items = page.Items;
            for (int i = 0; i < items.Count; i++)
            {
                if (items[i] is not ChartItem item) continue;
                var drawn = new List<LayoutItem>();
                if (item.Chart is { } chart && item.Width > 0 && item.Height > 0)
                    (engine ??= new SheetLayoutEngine(options)).DrawChart(chart, item.X, item.Y, item.Width, item.Height, drawn);
                items.RemoveAt(i);
                items.InsertRange(i, drawn);
                i += drawn.Count - 1;
            }
        }
    }
}
