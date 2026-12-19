using System.Globalization;
using System.Xml.Linq;
using DotOffice.Core;
using DotOffice.Xlsx;
using static DotOffice.Dml.DrawingMl;

namespace DotOffice.Dml;

/// <summary>What a chart reads besides its own part: the theme, the date system, and the cells its series refer to.</summary>
internal interface IChartData
{
    DmlTheme Theme { get; }

    bool Date1904 { get; }

    /// <summary>
    /// Whether a chart area that does not say otherwise is white with a light gray outline, as Excel draws it; PowerPoint (and LibreOffice for
    /// presentations) leave it transparent and unframed.
    /// </summary>
    bool FramedChartArea { get; }

    /// <summary>Whether the chart has Word's own default frame on a white chart area: 898989, 0.5 pt (measured in Word 2016).</summary>
    bool WordChartFrame => false;

    /// <summary>
    /// The color of chart text that states none (the theme's text color in a presentation); null keeps black, with data labels in
    /// bars and slices picked for contrast.
    /// </summary>
    Color? TextColor { get; }

    /// <summary>
    /// Whether a title without its own size is 1.2 times the chart's text size and bold, as PowerPoint and LibreOffice draw presentation charts;
    /// otherwise it is 14 points (Excel).
    /// </summary>
    bool PresentationTitle { get; }

    /// <summary>
    /// Whether a short chart gets fewer value-axis intervals so that the tick labels do not overlap (PowerPoint); Excel's worksheet charts keep up
    /// to ten whatever their height.
    /// </summary>
    bool FitAxisToHeight => false;

    /// <summary>The width in points of an automatic marker outline: 0.75 as Excel 2016 draws it, 0.5 as PowerPoint 2016 does.</summary>
    double AutomaticMarkerOutlineWidth => 0.5;

    /// <summary>Whether an automatic marker outline is a little darker than the fill (Excel 2016: 97.5 % of its HSL lightness); PowerPoint 2016 draws it in the fill's color.</summary>
    bool DarkerMarkerOutline => false;

    /// <summary>
    /// How much wider than PowerPoint a series line that states no width is drawn: 1.5 in Excel (2.25 pt against 1.5 pt for styles 1 to 8, and
    /// likewise 3.75 against 2.5 and 5.25 against 3.5), 1 in PowerPoint (Word 1.5 too, but Word charts are not read here).
    /// </summary>
    double LineWidthScale => 1;

    /// <summary>The width in points of a gridline that states none: 0.75 in Excel 2016, 0.5 in PowerPoint 2016, whatever the chart style.</summary>
    double GridlineWidth => 0.5;

    /// <summary>The cells of a reference such as <c>Sheet1!$B$2:$B$5</c>, row by row, null for each missing one; empty when the data cannot be reached.</summary>
    IEnumerable<Cell?> Cells(string formula);
}

/// <summary>
/// Reads a chart part (<c>c:chartSpace</c>) into a <see cref="SheetChart"/>: column, bar, line, area, pie, doughnut, scatter, bubble and radar charts. The data comes from the
/// chart's cached values when it has them and from the cells it refers to otherwise; the axis scale and the labels are computed here, so
/// that the layout only has to draw.
/// </summary>
internal static class DmlCharts
{
    private static readonly HashSet<string> Supported = ["barChart", "lineChart", "pieChart", "doughnutChart", "areaChart", "scatterChart", "bubbleChart", "radarChart", "stockChart"];

    /// <summary>
    /// The width in points of a series line that states none, by <c>c:style</c> (null, or outside 1 to 48, counts as style 2): PowerPoint 1.5 for
    /// styles 1 to 8, 2.5 for 9 to 24 and 33 to 48, 3.5 for 25 to 32, times <paramref name="scale"/> for the application (1.5 for Excel).
    /// </summary>
    internal static double DefaultLineWidth(int? style, double scale) => scale * (style is >= 1 and <= 48 ? style switch { <= 8 => 1.5, >= 25 and <= 32 => 3.5, _ => 2.5 } : 1.5);

    /// <summary>The gridline formatting <c>c:majorGridlines</c> states: a width, a color, or that no line is drawn.</summary>
    private static (double? Width, Color? Color, bool Hidden) GridlineStyle(XElement? axis, DmlTheme theme)
    {
        var ln = Path(axis, "majorGridlines", "spPr", "ln");
        if (ln is null) return (null, null, false);
        double? width = ln.Attribute("w") is { } w && double.TryParse(w.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var emu) && emu > 0 && emu < 2e9 ? emu / 12700 : null;
        return (width, SolidFill(ln, theme), Child(ln, "noFill") is not null);
    }

    /// <summary>What a chart type is called in warnings.</summary>
    private static string Describe(string element) => element switch
    {
        "area3DChart" => "3-D area", "areaChart" => "area", "bar3DChart" => "3-D bar", "line3DChart" => "3-D line", "pie3DChart" => "3-D pie",
        "doughnutChart" => "doughnut", "scatterChart" => "scatter", "bubbleChart" => "bubble", "radarChart" => "radar", "stockChart" => "stock",
        "surfaceChart" or "surface3DChart" => "surface", "ofPieChart" => "pie-of-pie", _ => element.EndsWith("Chart", StringComparison.Ordinal) ? element[..^5] : element,
    };

    /// <summary>
    /// Prepares a chart: the unsupported chart type's name when it cannot be drawn, otherwise a function that builds the chart once all
    /// data is known (the chart may refer to cells of any sheet). <paramref name="notes"/> receives approximations.
    /// </summary>
    public static (string? Unsupported, Func<IChartData, SheetChart>? Build) Prepare(XDocument doc, SheetChart template, List<string> notes)
    {
        var space = doc.Root;
        var plot = Path(space, "chart", "plotArea");
        if (space is null || plot is null) return ("empty", null);
        // 3-D pie, bar, line and area charts are drawn flat, as their 2-D kind: the data, the labels and the colors are the same.
        foreach (var flat in plot.Elements().Where(e => e.Name.LocalName is "pie3DChart" or "bar3DChart" or "line3DChart" or "area3DChart").ToList())
        {
            notes.Add($"a {Describe(flat.Name.LocalName)} chart is drawn flat");
            flat.Name = flat.Name.Namespace + flat.Name.LocalName.Replace("3D", "", StringComparison.Ordinal);
        }
        var groups = plot.Elements().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)).ToList();
        if (groups.Count == 0) return ("empty", null);
        var first = groups[0];
        if (!Supported.Contains(first.Name.LocalName)) return (Describe(first.Name.LocalName), null);
        // A combination of bar, line and area groups on one category axis is drawn whole (on the primary and the secondary value axis);
        // anything else after the first group is named and left out.
        var categoryTypes = new[] { "barChart", "lineChart", "areaChart" };
        // A scatter or bubble chart may add groups of its own kind (on the same axes or on a secondary pair of value axes).
        var extras = categoryTypes.Contains(first.Name.LocalName) ? groups.Skip(1).Where(g => categoryTypes.Contains(g.Name.LocalName)).ToList()
            : first.Name.LocalName is "scatterChart" or "bubbleChart" ? groups.Skip(1).Where(g => g.Name == first.Name).ToList() : [];
        var dropped = groups.Skip(1).Where(g => !extras.Contains(g)).ToList();
        if (dropped.Count > 0)
            notes.Add($"a combination chart draws only its {Describe(first.Name.LocalName)} part and not the {string.Join(" and ", dropped.Select(g => Describe(g.Name.LocalName)))} part");
        if (first.Name.LocalName is not ("scatterChart" or "bubbleChart") && extras.Count == 0 && plot.Elements().Count(e => e.Name.LocalName == "valAx") > 1) notes.Add("secondary axes are ignored");
        return (null, data => Build(data, space, plot, first, extras, template));
    }

    private static SheetChart Build(IChartData context, XElement space, XElement plot, XElement group, IReadOnlyList<XElement> extras, SheetChart template)
    {
        var theme = context.Theme;
        var chart = Child(space, "chart");
        double fontSize0 = Descendant(Child(space, "txPr"), "defRPr")?.Attribute("sz") is { } sz0 && double.TryParse(sz0.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var z0) && z0 > 0 ? z0 / 100 : 10;
        // ---- data
        IEnumerable<Cell?> CellsOf(string formula) => context.Cells(formula);

        string Format(double value, string? code) =>
            string.IsNullOrEmpty(code) || code == "General" ? NumberFormat.Parse("General").FormatNumber(value, context.Date1904).Text : NumberFormat.Parse(code, null).FormatNumber(value, context.Date1904).Text;

        // The cached points of a reference or literal: index → (text, number), plus the format code.
        (List<(string? Text, double? Number)> Points, string? Format)? Cached(XElement? data)
        {
            var holder = data?.Elements().FirstOrDefault(e => e.Name.LocalName is "strCache" or "numCache" or "multiLvlStrCache")
                         ?? (data?.Name.LocalName is "strLit" or "numLit" ? data : null);
            if (holder is null) return null;
            int count = (int)Number(Child(holder, "ptCount"), "val");
            var points = new List<(string?, double?)>();
            foreach (var pt in holder.Elements().Where(e => e.Name.LocalName == "pt"))
            {
                int index = (int)Number(pt, "idx", -1);
                if (index < 0 || index > 100_000) continue;
                while (points.Count <= index) points.Add((null, null));
                var text = Child(pt, "v")?.Value;
                points[index] = (text, double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && double.IsFinite(v) ? v : null);
            }
            while (points.Count < count) points.Add((null, null));
            return points.Count == 0 && data!.Name.LocalName is not ("strLit" or "numLit") ? null : (points, Child(holder, "formatCode")?.Value);
        }

        List<string> Strings(XElement? data)
        {
            if (data is null) return [];
            var reference = Child(data, "strRef") ?? Child(data, "numRef") ?? Child(data, "multiLvlStrRef") ?? Child(data, "strLit") ?? Child(data, "numLit") ?? data;
            if (Cached(reference) is { } cache)
                return cache.Points.Select(p => p.Number is { } n && reference.Name.LocalName == "numRef" ? Format(n, cache.Format) : p.Text ?? "").ToList();
            return Child(reference, "f")?.Value is { } formula ? CellsOf(formula).Select(c => c?.Text ?? "").ToList() : [];
        }

        (List<double?> Values, string? Format) Numbers(XElement? data)
        {
            var reference = Child(data, "numRef") ?? Child(data, "numLit") ?? data;
            if (reference is not null && Cached(reference) is { } cache) return (cache.Points.Select(p => p.Number).ToList(), cache.Format);
            if (Child(reference, "f")?.Value is { } formula)
                return (CellsOf(formula).Select(c => c is { Kind: CellValueKind.Number } ? c.Value ?? (double.TryParse(c.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null) : (double?)null).ToList(), null);
            return ([], null);
        }

        var categories = new List<string>();
        foreach (var ser in new[] { group }.Concat(extras).SelectMany(g => g.Elements().Where(e => e.Name.LocalName == "ser")))
        {
            categories = Strings(Child(ser, "cat"));
            if (categories.Count > 0) break;
        }

        string? sourceFormat = null;
        ChartGrouping GroupingOf(XElement g, ChartKind k) =>
            k is ChartKind.Pie or ChartKind.Doughnut or ChartKind.Radar or ChartKind.Scatter or ChartKind.Bubble ? ChartGrouping.Clustered
            : (string?)Child(g, "grouping")?.Attribute("val") switch { "stacked" => ChartGrouping.Stacked, "percentStacked" => ChartGrouping.PercentStacked, _ => ChartGrouping.Clustered };
        ChartKind KindOf(XElement g) => g.Name.LocalName switch
        {
            "pieChart" => ChartKind.Pie, "doughnutChart" => ChartKind.Doughnut, "lineChart" or "stockChart" => ChartKind.Line, "areaChart" => ChartKind.Area,
            "scatterChart" => ChartKind.Scatter, "bubbleChart" => ChartKind.Bubble, "radarChart" => ChartKind.Radar,
            _ => ((string?)Child(g, "barDir")?.Attribute("val") ?? "col") == "bar" ? ChartKind.Bar : ChartKind.Column,
        };

        // c:style on the chart space (the plain element only: Excel and PowerPoint 2016 write it so; an mc:AlternateContent c14:style is not read).
        int? chartStyle = Child(space, "style")?.Attribute("val") is { } styleValue && int.TryParse(styleValue.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var styleNumber) ? styleNumber : null;

        List<ChartSeries> ReadSeries(XElement group, ChartKind kind, int firstIndex)
        {
        bool slices = kind is ChartKind.Pie or ChartKind.Doughnut, xy = kind is ChartKind.Scatter or ChartKind.Bubble;
        var sers = group.Elements().Where(e => e.Name.LocalName == "ser").ToList();
        string? radarStyle = (string?)Child(group, "radarStyle")?.Attribute("val");
        bool filled = kind == ChartKind.Radar && radarStyle == "filled";
        var groupLabels = Child(group, "dLbls");
        var series = new List<ChartSeries>();
        // Counted over the whole plot area: Office shades a combined chart's series by all of them, not by their group.
        var allSers = (plot ?? group).Elements().SelectMany(g => g.Elements()).Where(e => e.Name.LocalName == "ser").ToList();
        int seriesCount = Math.Max(Math.Max(sers.Count, allSers.Count), allSers.Concat(sers).Select(e => (int)Math.Clamp(Number(Child(e, "idx"), "val", -1), -1, 1_000_000) + 1).DefaultIfEmpty(0).Max());
        int cycles = 1 + seriesCount / 6;
        for (int i = 0; i < sers.Count; i++)
        {
            var ser = sers[i];
            var (values, format) = Numbers(Child(ser, "val") ?? Child(ser, "yVal"));
            List<double?>? xValues = null, sizes = null;
            if (xy)
            {
                var xv = Numbers(Child(ser, "xVal")).Values;
                xValues = xv.Count > 0 ? xv : Enumerable.Range(1, values.Count).Select(k => (double?)k).ToList();
                if (kind == ChartKind.Bubble) sizes = Numbers(Child(ser, "bubbleSize")).Values;
            }
            sourceFormat ??= format;
            // Word smooths a line series that has no c:smooth at all (measured in Word 2021, t58); Word itself always writes the element.
            bool smooth = kind is ChartKind.Line or ChartKind.Scatter && (Child(ser, "smooth") is { } sm ? (string?)sm.Attribute("val") is null || Flag(sm, "val") : kind == ChartKind.Line && context.WordChartFrame);
            string name = Child(Child(ser, "tx"), "v")?.Value is { } literal ? literal : Strings(Child(ser, "tx")).FirstOrDefault() is { Length: > 0 } cached ? cached : $"Series{firstIndex + i + 1}";
            var spPr = Child(ser, "spPr");
            bool lineLike = kind is ChartKind.Line or ChartKind.Scatter || (kind == ChartKind.Radar && !filled);
            var lineProperties = Child(spPr, "ln");
            bool line = !(lineLike && lineProperties is not null && Child(lineProperties, "noFill") is not null);
            // A series with no line of its own color takes the automatic one; only a markers-only series is named by its marker's fill.
            // Column, bar and area series with no stated fill take the automatic color (measured in Office 2016); other kinds keep the palette.
            double idxOfSeries = Number(Child(ser, "idx"), "val", -1);
            int autoIndex = idxOfSeries >= 0 && idxOfSeries < 1_000_000 ? (int)idxOfSeries : firstIndex + i;
            Color defaultColor = kind is ChartKind.Column or ChartKind.Bar or ChartKind.Area ? AutomaticSeriesColor(theme, chartStyle, autoIndex, seriesCount) : PaletteColor(theme, firstIndex + i);
            Color color = (lineLike ? SolidFill(lineProperties, theme) ?? (line ? null : SolidFill(Child(Child(ser, "marker"), "spPr"), theme)) : null) ?? SolidFill(spPr, theme) ?? defaultColor;

            var (ownVisible, ownSymbol, ownSize, ownStyle) = ReadMarker(Child(ser, "marker"));
            // The automatic marker: symbol and theme color follow the series' c:idx (which is not always its position), the size the line's width.
            double idxValue = Number(Child(ser, "idx"), "val", -1);
            int seriesIndex = idxValue >= 0 && idxValue < 1_000_000 ? (int)idxValue : firstIndex + i;
            double? statedWidth = lineProperties?.Attribute("w") is { } lw && double.TryParse(lw.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var lineEmu) && lineEmu > 0 && lineEmu < 2e9 ? lineEmu / 12700 : null;
            double lineWidth = statedWidth ?? DefaultLineWidth(chartStyle, context.LineWidthScale);
            var autoColor = AutomaticSeriesColor(theme, chartStyle, seriesIndex, seriesCount);
            var auto = new ChartAutoMarker(seriesIndex, autoColor, context.DarkerMarkerOutline ? LumMod(autoColor, 0.975) : autoColor, context.AutomaticMarkerOutlineWidth, AutomaticMarkerSize(lineWidth));
            bool marker = true;
            if (kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Radar)
                marker = ownVisible
                    ?? (kind == ChartKind.Radar ? radarStyle is "marker" or "standard"
                    : group.Name.LocalName == "stockChart" ? false : (string?)Child(group, "marker")?.Attribute("val") is not ("0" or "false"));
            var markerSymbol = ownSymbol ?? ChartMarkerSymbol.Auto; // none draws nothing (Marker is false); picture and unknown values are Auto
            var markerSize = ownSize;

            // Per-point markers (c:dPt/c:marker) of line, scatter and radar series: only what a point states is kept.
            Dictionary<int, ChartPointMarker>? pointMarkers = null;
            if (kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Radar)
                foreach (var point in ser.Elements().Where(e => e.Name.LocalName == "dPt"))
                {
                    double at = Number(Child(point, "idx"), "val", -1);
                    if (!(at >= 0 && at < values.Count) || Child(point, "marker") is not { } own) continue;
                    var (visible, symbol, size, style) = ReadMarker(own);
                    if (visible is null && symbol is null && size is null && style is null) continue;
                    (pointMarkers ??= [])[(int)at] = new ChartPointMarker(visible, symbol, size, style);
                }

            List<Color>? pointColors = null;
            if (slices)
            {
                int count = Math.Max(values.Count, categories.Count);
                pointColors = Enumerable.Range(0, count).Select(k => AutomaticSeriesColor(theme, chartStyle, k, count)).ToList();
                foreach (var point in ser.Elements().Where(e => e.Name.LocalName == "dPt"))
                    if ((int)Number(Child(point, "idx"), "val", -1) is var k && k >= 0 && k < count && SolidFill(Child(point, "spPr"), theme) is { } c) pointColors[k] = c;
            }

            // Data labels: values and/or percentages, formatted like the label's number format or the source cells. A point's own label
            // (dLbl) can switch it on or off, format it differently and style it.
            var dLbls = Child(ser, "dLbls") ?? groupLabels;
            IReadOnlyList<string>? labels = null;
            List<ChartTextStyle?>? labelStyles = null;
            List<ChartLabelPlacement?>? labelPlacements = null;
            var pointLabels = dLbls?.Elements().Where(e => e.Name.LocalName == "dLbl").ToList() ?? [];
            // A point's own label may carry its own text (tx/rich): runs are kept, fields are replaced by what they stand for.
            XElement? RichText(XElement? holder) => Path(holder, "tx", "rich");
            bool Shows(XElement? holder) => holder is not null && (Flag(Child(holder, "showVal"), "val") || Flag(Child(holder, "showPercent"), "val") || RichText(holder) is not null);
            var rangeCache = ser.Descendants().FirstOrDefault(e => e.Name.LocalName == "dlblRangeCache");
            string? CellRangeText(int k) => rangeCache?.Elements().Where(e => e.Name.LocalName == "pt" && (int)Number(e, "idx", -1) == k).Select(e => (string?)Child(e, "v")).FirstOrDefault();
            if (Shows(dLbls) || pointLabels.Any(Shows))
            {
                double total = values.Sum(v => v is { } x && x > 0 ? x : 0);
                string LabelOf(int k, double x, XElement holder, XElement? fallback)
                {
                    bool showValue = Flag(Child(holder, "showVal"), "val"), showPercent = Flag(Child(holder, "showPercent"), "val") && slices;
                    var numFmt = Child(holder, "numFmt") ?? Child(fallback, "numFmt");
                    string? code = numFmt is not null && !Flag(numFmt, "sourceLinked") ? (string?)numFmt.Attribute("formatCode") : format;
                    var parts = new List<string>();
                    if (RichText(holder) is { } rich && k >= 0)
                        return string.Join("\n", rich.Elements().Where(para => para.Name.LocalName == "p").Select(para => string.Concat(para.Elements().Select(run => run.Name.LocalName switch
                        {
                            "r" => (string?)Child(run, "t") ?? "",
                            "br" => "\n",
                            "fld" => ((string?)run.Attribute("type")) switch
                            {
                                "VALUE" or "YVALUE" => Format(x, code),
                                "CATEGORYNAME" or "XVALUE" => k < categories.Count ? categories[k] : "",
                                "SERIESNAME" => name,
                                "PERCENTAGE" => total > 0 ? (x / total).ToString("0%", CultureInfo.InvariantCulture) : "0%",
                                "CELLRANGE" => CellRangeText(k) ?? "",
                                _ => (string?)Child(run, "t") ?? "",
                            },
                            _ => "",
                        }))).Where(t => t.Length > 0));
                    if (showValue) parts.Add(Format(x, code));
                    if (showPercent) parts.Add(total > 0 ? (x / total).ToString("0%", CultureInfo.InvariantCulture) : "0%");
                    return string.Join("; ", parts);
                }
                var own = pointLabels.Where(e => (int)Number(Child(e, "idx"), "val", -1) is >= 0).ToDictionary(e => (int)Number(Child(e, "idx"), "val", -1));
                var texts = new List<string>();
                var styles = new List<ChartTextStyle?>();
                var places = new List<ChartLabelPlacement?>();
                for (int k = 0; k < values.Count; k++)
                {
                    var holder = own.GetValueOrDefault(k);
                    if (values[k] is not { } x || holder is not null && (Flag(Child(holder, "delete"), "val") || !Shows(holder))) { texts.Add(""); styles.Add(null); places.Add(null); continue; }
                    texts.Add(holder is null ? Shows(dLbls) ? LabelOf(k, x, dLbls!, null) : "" : LabelOf(k, x, holder, dLbls));
                    styles.Add(holder is null ? null : TextStyleOf(Child(holder, "txPr") ?? RichText(holder), theme));
                    places.Add(LabelPlacement((string?)Child(holder, "dLblPos")?.Attribute("val") ?? (string?)Child(dLbls, "dLblPos")?.Attribute("val")));
                }
                if (places.Any(pl => pl is not null)) labelPlacements = places;
                labels = texts;
                if (styles.Any(st => st is not null)) labelStyles = styles;
            }
            double alpha = Opacity(spPr);
            if (alpha >= 1 && lineLike) alpha = 1;
            series.Add(new ChartSeries(name, values, color, marker, pointColors, labels, xValues, sizes, line, smooth, alpha,
                ReadTrendline(ser, color), ReadErrorBars(ser, values, xValues, kind), labelStyles, labelPlacements, markerSize, markerSymbol, ownStyle, pointMarkers, auto,
                // Measured on line, scatter and non-filled radar series: a line with no color of its own takes the automatic outline and one with no width
                // the application's default. Color itself is unchanged for labels, trendlines and the like. A filled radar has no line.
                lineLike && line && SolidFill(lineProperties, theme) is null && SolidFill(spPr, theme) is null ? auto.Outline : null,
                lineLike ? lineWidth : null, ownVisible == false,
                kind is ChartKind.Column or ChartKind.Bar && lineProperties is null ? BarOutlineColor(theme, chartStyle, context.DarkerMarkerOutline, seriesIndex, seriesCount) : null,
                context.DarkerMarkerOutline ? 0.75 : 0.5));
        }
        return series;
        }

        // Automatic marker size = 2 * floor(line width in points) + 3. This is a fit to fourteen measured widths from 0.25 to 6 pt;
        // wider lines are untested. The epsilon keeps e.g. 25400 EMU / 12700 from landing below 2.
        static double AutomaticMarkerSize(double lineWidth) => 2 * Math.Floor(lineWidth + 1e-9) + 3;

        static ChartLabelPlacement? LabelPlacement(string? value) => value switch
        {
            "ctr" => ChartLabelPlacement.Center, "inEnd" => ChartLabelPlacement.InsideEnd, "inBase" => ChartLabelPlacement.InsideBase,
            "outEnd" => ChartLabelPlacement.OutsideEnd, "t" => ChartLabelPlacement.Above, "b" => ChartLabelPlacement.Below,
            "l" => ChartLabelPlacement.Left, "r" => ChartLabelPlacement.Right, "bestFit" => ChartLabelPlacement.BestFit, _ => null,
        };

        // c:marker/c:spPr: a fill (solid or none) and an outline (a:ln: color, width in EMU, or none). A part that is absent, or a color that
        // cannot be resolved, is left unstated; a series with nothing stated has no style at all.
        // One c:marker (series or data point): whether it shows (false for symbol none, true for another symbol, null when no symbol is
        // stated), its shape, its size (2-72 only) and its spPr style. Anything missing or malformed is null.
        (bool? Visible, ChartMarkerSymbol? Symbol, double? Size, ChartMarkerStyle? Style) ReadMarker(XElement? marker)
        {
            if (marker is null) return (null, null, null, null);
            string? name = ((string?)Child(marker, "symbol")?.Attribute("val"))?.Trim();
            ChartMarkerSymbol? symbol = name is null or "none" ? null : name switch
            {
                "circle" => ChartMarkerSymbol.Circle, "dash" => ChartMarkerSymbol.Dash, "diamond" => ChartMarkerSymbol.Diamond,
                "dot" => ChartMarkerSymbol.Dot, "plus" => ChartMarkerSymbol.Plus, "square" => ChartMarkerSymbol.Square,
                "star" => ChartMarkerSymbol.Star, "triangle" => ChartMarkerSymbol.Triangle, "x" => ChartMarkerSymbol.X,
                _ => ChartMarkerSymbol.Auto, // auto, picture (no image support) and unknown values
            };
            double? size = double.TryParse(Child(marker, "size")?.Attribute("val")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var sz) && sz >= 2 && sz <= 72 ? sz : null;
            return (name is null ? null : name != "none", symbol, size, ReadMarkerStyle(Child(marker, "spPr")));
        }

        ChartMarkerStyle? ReadMarkerStyle(XElement? spPr)
        {
            if (spPr is null) return null;
            bool Declined(XElement? holder) => holder?.Elements().FirstOrDefault(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill" or "blipFill" or "grpFill")?.Name.LocalName == "noFill";
            var ln = Child(spPr, "ln");
            bool noFill = Declined(spPr), noLine = Declined(ln);
            var fill = noFill ? null : SolidFill(spPr, theme);
            var stroke = noLine ? null : SolidFill(ln, theme);
            double? width = ln?.Attribute("w") is { } w && double.TryParse(w.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var emu) && emu > 0 && emu < 2e9 ? emu / 12700 : null;
            if (fill is null && stroke is null && !noFill && !noLine) return null;
            return new ChartMarkerStyle(fill, noFill, fill is null ? 1 : Opacity(spPr), stroke, noLine, width, stroke is null ? 1 : Opacity(ln));
        }

        ChartTrendline? ReadTrendline(XElement ser, Color seriesColor)
        {
            if (Child(ser, "trendline") is not { } t) return null;
            var type = (string?)Child(t, "trendlineType")?.Attribute("val") switch
            {
                "exp" => TrendlineKind.Exponential, "log" => TrendlineKind.Logarithmic, "power" => TrendlineKind.Power, "poly" => TrendlineKind.Polynomial,
                "movingAvg" => TrendlineKind.MovingAverage, _ => TrendlineKind.Linear,
            };
            var ln = Path(t, "spPr", "ln");
            string? dash = (string?)Child(ln, "prstDash")?.Attribute("val");
            double width = ln?.Attribute("w") is { } w && double.TryParse(w.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var emu) && emu > 0 ? emu / 12700 : 2.25;
            return new ChartTrendline(type, SolidFill(ln, theme) ?? seriesColor, width, dash is not null and not "solid",
                (int)Math.Clamp(Number(Child(t, "order"), "val", 2), 2, 6), (int)Math.Clamp(Number(Child(t, "period"), "val", 2), 2, 100),
                Number(Child(t, "forward"), "val"), Number(Child(t, "backward"), "val"),
                Flag(Child(t, "dispEq"), "val"), Flag(Child(t, "dispRSqr"), "val"), TextStyleOf(Path(t, "trendlineLbl", "txPr"), theme),
                Path(t, "trendlineLbl", "numFmt") is { } nf && (string?)nf.Attribute("formatCode") is { Length: > 0 } code && code != "General" && !Flag(nf, "sourceLinked") ? v => Format(v, code) : null,
                TrendlineLabelPosition(Path(t, "trendlineLbl")));
        }

        // A trendline label placed by hand: x and y measured from the chart's corner (edge mode) or as a shift from the automatic spot (factor mode).
        static ChartLabelOffset? TrendlineLabelPosition(XElement? label)
        {
            var m = Path(label, "layout", "manualLayout");
            if (m is null || Child(m, "x") is null || Child(m, "y") is null) return null;
            bool edge = (string?)Child(m, "xMode")?.Attribute("val") == "edge" && (string?)Child(m, "yMode")?.Attribute("val") == "edge";
            double x = Number(Child(m, "x"), "val"), y = Number(Child(m, "y"), "val");
            return edge && (x is < 0 or > 1 || y is < 0 or > 1) ? null : new ChartLabelOffset(x, y, edge);
        }

        IReadOnlyList<ChartErrorBars>? ReadErrorBars(XElement ser, List<double?> values, List<double?>? xValues, ChartKind seriesKind)
        {
            var result = new List<ChartErrorBars>();
            foreach (var bars in ser.Elements().Where(e => e.Name.LocalName == "errBars"))
            {
                bool horizontal = (string?)Child(bars, "errDir")?.Attribute("val") == "x" && xValues is not null;
                var data = horizontal ? xValues! : values;
                var type = (string?)Child(bars, "errBarType")?.Attribute("val") ?? "both";
                var valueType = (string?)Child(bars, "errValType")?.Attribute("val") ?? "fixedVal";
                double amount = Number(Child(bars, "val"), "val", 1);
                var present = data.Where(v => v.HasValue).Select(v => v!.Value).ToList();
                double mean = present.Count > 0 ? present.Average() : 0;
                double deviation = present.Count > 1 ? Math.Sqrt(present.Sum(v => (v - mean) * (v - mean)) / (present.Count - 1)) : 0;
                var plus = new double[data.Count];
                var minus = new double[data.Count];
                var customPlus = valueType == "cust" ? Numbers(Child(bars, "plus")).Values : null;
                var customMinus = valueType == "cust" ? Numbers(Child(bars, "minus")).Values : null;
                for (int i = 0; i < data.Count; i++)
                {
                    if (data[i] is not { } v) continue;
                    double up = valueType switch
                    {
                        "percentage" => Math.Abs(v) * amount / 100,
                        "stdDev" => amount * deviation,
                        "stdErr" => present.Count > 0 ? deviation / Math.Sqrt(present.Count) : 0,
                        "cust" => customPlus is not null && customPlus.Count > 0 ? customPlus[Math.Min(i, customPlus.Count - 1)] ?? 0 : 0,
                        _ => amount,
                    };
                    double down = valueType == "cust" ? (customMinus is not null && customMinus.Count > 0 ? customMinus[Math.Min(i, customMinus.Count - 1)] ?? 0 : 0) : up;
                    plus[i] = type == "minus" ? 0 : Math.Abs(up);
                    minus[i] = type == "plus" ? 0 : Math.Abs(down);
                }
                var line = Path(bars, "spPr", "ln");
                double lineWidth = line?.Attribute("w") is { } w && double.TryParse(w.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var emu) && emu > 0 ? emu / 12700 : context.GridlineWidth;
                result.Add(new ChartErrorBars(horizontal, plus, minus, !Flag(Child(bars, "noEndCap"), "val"), SolidFill(line, theme), lineWidth));
            }
            return result.Count > 0 ? result : null;
        }

        var kind = KindOf(group);
        bool slices = kind is ChartKind.Pie or ChartKind.Doughnut, xy = kind is ChartKind.Scatter or ChartKind.Bubble;
        bool filled = kind == ChartKind.Radar && (string?)Child(group, "radarStyle")?.Attribute("val") == "filled";
        var grouping = GroupingOf(group, kind);
        var series = ReadSeries(group, kind, 0);
        var extraSeries = new List<(XElement Group, ChartKind Kind, List<ChartSeries> Series)>();
        int nextIndex = series.Count;
        foreach (var extra in extras)
        {
            var extraKind = KindOf(extra);
            var read = ReadSeries(extra, extraKind, nextIndex);
            nextIndex += read.Count;
            extraSeries.Add((extra, extraKind, read));
        }
        int points = Math.Max(categories.Count, series.Concat(extraSeries.SelectMany(e => e.Series)).Select(s => s.Values.Count).DefaultIfEmpty(0).Max());
        while (categories.Count < points) categories.Add((categories.Count + 1).ToString(CultureInfo.InvariantCulture));

        // ---- axes and scale
        var valueAxes = plot.Elements().Where(e => e.Name.LocalName == "valAx").ToList();
        var groupAxisIds = group.Elements().Where(e => e.Name.LocalName == "axId").Select(e => (string?)e.Attribute("val")).ToList();
        var valueAxis = valueAxes.FirstOrDefault(a => groupAxisIds.Contains((string?)Child(a, "axId")?.Attribute("val"))) ?? valueAxes.FirstOrDefault();
        var categoryAxis = plot.Elements().FirstOrDefault(e => e.Name.LocalName is "catAx" or "dateAx" && groupAxisIds.Contains((string?)Child(e, "axId")?.Attribute("val")))
                           ?? plot.Elements().FirstOrDefault(e => e.Name.LocalName is "catAx" or "dateAx");
        if (xy)
        {
            // A scatter or bubble chart has two value axes: the horizontal one (axPos b/t, else the first) and the vertical one.
            categoryAxis = valueAxes.FirstOrDefault(a => (string?)Child(a, "axPos")?.Attribute("val") is "b" or "t") ?? valueAxes.FirstOrDefault();
            valueAxis = valueAxes.FirstOrDefault(a => a != categoryAxis);
        }
        string? TextOf(XElement? holder) => holder is null ? null : string.Join(" ", holder.Descendants().Where(e => e.Name.LocalName == "p").Select(p => string.Concat(p.Descendants().Where(e => e.Name.LocalName == "t").Select(t => t.Value))).Where(s => s.Length > 0)) is { Length: > 0 } text ? text : null;
        // The length in points of the plot area along a value axis as Word 2016 lays it out (see SheetChart.WordLayout), estimated from the chart's
        // text because the scale is read before the labels are measured: the frame's margins, title band, axis labels and legend.
        // The length Word 2016 weighs a value axis' step against (measured, see ValueScale): the plot's height for a vertical axis; for a horizontal one the
        // distance from the 11 pt left margin to the plot's right edge, which gives way to a side legend and to half of the axis' last label.
        // The legend's width is estimated (0.53 em a character), since text is not measured here.
        double WordAxisLength(bool horizontal, string lastLabel)
        {
            double lineHeight = 1.15 * fontSize0;
            var titleElement0 = Child(chart, "title");
            double band = 0;
            if (titleElement0 is not null && (string?)Child(chart, "autoTitleDeleted")?.Attribute("val") != "1")
            {
                double titleFont = Descendant(Path(titleElement0, "tx", "rich"), "rPr", "defRPr")?.Attribute("sz") is { } tsz && double.TryParse(tsz.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var tz) && tz > 0 ? tz / 100 : context.WordChartFrame ? 18 : Child(space, "txPr") is null ? fontSize0 : Math.Round(fontSize0 * 1.2, 1); // Word 2021: a plain title is 18 pt
                band = titleFont * 1.15 + 9;
            }
            var legendElement0 = Child(chart, "legend");
            string? legendPos = legendElement0 is null ? null : (string?)Child(legendElement0, "legendPos")?.Attribute("val") ?? "r";
            // The top-right legend stacks above the plot only while the plot top stays within 0.43 H (measured, see SheetChartsWord); beside the plot it takes 6 pt off the top only.
            double TopRightLength(double length)
            {
                double pitch = lineHeight + 6 - 0.043 * fontSize0;
                bool stacked = Math.Max(11, 0.555 * fontSize0 + 5.05) + band + series.Count * pitch <= 0.43 * template.Height;
                return stacked ? length - series.Count * pitch - 6 : length - 6;
            }
            // A top or bottom legend of several rows takes (rows - 1) x pitch - 1.5 more (measured in Word 2021 at 10 pt; the same at 8 and 14 pt, rows estimated here from names in Arial's advances (EstimatedWidth)).
            double ExtraLegendRows(double pitch)
            {
                int n = series.Count;
                if (n == 0) return 0;
                double lmax = 0.9 * template.Width + 2.85, advance = kind is ChartKind.Line ? 21.25 : 0.753 * fontSize0 - 0.3, rowCap = lmax - 0.566 * fontSize0;
                // A line chart's key and gap are 21.25 (see SheetChartsWord). A name too long for the row wraps at rowCap less the key (see SheetChartsWord); each extra line adds 1.106 em to every row.
                double NameWidth(ChartSeries sr) => Math.Min(EstimatedWidth(sr.Name, fontSize0), rowCap - advance);
                int maxLines = series.Max(sr => advance + EstimatedWidth(sr.Name, fontSize0) > rowCap ? (int)Math.Ceiling(EstimatedWidth(sr.Name, fontSize0) / Math.Max(1, rowCap - advance)) : 1);
                double extra = (maxLines - 1) * 1.106 * fontSize0;
                double total = series.Sum(sr => advance + NameWidth(sr));
                if (total + 0.283 * fontSize0 * (n + 1) <= lmax) return extra;
                double gridPitch = advance + series.Max(NameWidth) + 0.283 * fontSize0;
                int maxCols = Math.Max(1, (int)Math.Floor((lmax - 2.83) / gridPitch)), rows = (n + maxCols - 1) / maxCols;
                return rows > 1 ? (rows - 1) * (pitch + extra) - 1.5 : extra;
            }
            // An overlaid legend takes nothing off the plot, wherever it stands (measured in Word 2021: column, bar and line charts, r, l, t, b and tr at 8, 10 and 14 pt, t51).
            if (legendElement0 is not null && Flag(Child(legendElement0, "overlay"), "val")) legendPos = null;
            if (!horizontal)
            {
                double length = template.Height - Math.Max(11, 0.555 * fontSize0 + 5.05) - band - (6.5 + lineHeight + 0.571 * fontSize0);
                // "tr": one entry pitch per entry off the top and 6 pt off the bottom (measured with 3 entries, n x pitch INFERRED)
                return legendPos is "t" or "b" ? length - (lineHeight + 12 - 0.043 * fontSize0) - ExtraLegendRows(lineHeight + 6 - 0.043 * fontSize0) : legendPos == "tr" ? TopRightLength(length) : length;
            }
            double entryWidth = series.Count == 0 ? 0 : series.Max(sr => sr.Name.Length) * 0.53 * fontSize0;
            double width = template.Width - 22;
            if (legendPos is "l" or "r" or "tr") width -= entryWidth + 12.04 + fontSize0;
            width -= lastLabel.Length * 0.556 * fontSize0 / 2; // the plot gives way by half the last label, bars and scatter alike (measured, t50)
            return width;
        }

        // A value axis' scale: the data range's automatic scale, or the fixed limits, units, logarithmic base and direction of the axis.
        string? AxisId(XElement? e) => (string?)Child(e, "axId")?.Attribute("val");
        (double Min, double Max, List<ChartTick> Ticks, double LogBase, bool Reversed) ValueScale(XElement? axis, double lo, double hi, double loPositive, ChartGrouping grouping, string? fallbackCode, bool horizontal = false)
        {
            var scaling = Child(axis, "scaling");
            double? fixedMin = Child(scaling, "min") is { } mn ? Number(mn, "val") : null, fixedMax = Child(scaling, "max") is { } mx ? Number(mx, "val") : null;
            double? fixedMajor = Child(axis, "majorUnit") is { } mu && Number(mu, "val") > 0 ? Number(mu, "val") : null;
            bool reversed = (string?)Child(scaling, "orientation")?.Attribute("val") == "maxMin";
            double logBase = Child(scaling, "logBase") is { } lb ? Number(lb, "val") : 0;
            if (logBase < 2 || logBase > 1000) logBase = 0;
            string? code = Child(axis, "numFmt") is { } nf && !Flag(nf, "sourceLinked") ? (string?)nf.Attribute("formatCode") : null;
            code ??= fallbackCode;
            if (lo > hi) (lo, hi) = (0, 1);
            if (logBase > 0 && grouping == ChartGrouping.Clustered)
            {
                // Logarithmic axes run from a power of the base below the smallest value to one above the largest.
                if (loPositive == double.MaxValue || hi <= 0) (loPositive, hi) = (1, logBase);
                double lMin = fixedMin is > 0 ? fixedMin.Value : Math.Pow(logBase, Math.Floor(Math.Log(loPositive, logBase) + 1e-9));
                double lMax = fixedMax is { } fm && fm > lMin ? fm : Math.Pow(logBase, Math.Ceiling(Math.Log(hi, logBase) - 1e-9));
                if (lMax <= lMin) lMax = lMin * logBase;
                var logTicks = new List<ChartTick>();
                for (double v = Math.Pow(logBase, Math.Ceiling(Math.Log(lMin, logBase) - 1e-9)); v <= lMax * (1 + 1e-9) && logTicks.Count < 40; v *= logBase)
                    logTicks.Add(new ChartTick(v, Format(v, code)));
                return (lMin, lMax, logTicks, logBase, reversed);
            }
            if (grouping == ChartGrouping.PercentStacked)
            {
                double pMin = fixedMin ?? 0, pMax = fixedMax ?? 1;
                code ??= "0%";
                if (fallbackCode is not null && code == fallbackCode) code = "0%";
                return (pMin, pMax, Ticks(pMin, pMax, fixedMajor ?? 0.1, v => Format(v, code)), 0, reversed);
            }
            int maxIntervals = 10;
            if (context.WordChartFrame && template.Height > 0 && template.Width > 0)
            {
                // Word 2016 (measured at 4, 5, 6, 8 and 10 intervals with Arial 10 pt, and at 8 and 14 pt): a vertical axis takes the finest step whose n intervals
                // leave the plot at least n label lines (1.15 em) + 10.25 pt high (the 10.25 does not scale; bracketed 10.0..10.5); a horizontal axis the finest
                // with at least 4.1175 em (bracketed 4.118..4.126 earlier; cx/cw-s8-w156 in t32 need at most 4.1175) an interval over the length from the left margin to the plot's right edge. Never more than ten
                // intervals (INFERRED: a 181 pt plot keeps 6 intervals where 11 would fit). A left legend counting against the length is INFERRED.
                int Intervals(string lastLabel) => Math.Clamp((int)Math.Floor(horizontal
                    ? WordAxisLength(true, lastLabel) / (4.1175 * fontSize0) + 1e-9
                    : (WordAxisLength(false, lastLabel) - 10.25) / (1.15 * fontSize0) + 1e-9), 1, 10);
                maxIntervals = Intervals("");
                if (horizontal)
                {
                    // The last label's width depends on the step: one more pass with the first result's label.
                    var first = AutoScale(lo, hi, fixedMin, fixedMax, fixedMajor, maxIntervals);
                    maxIntervals = Intervals(Format(first.Max, code));
                }
            }
            else if (context.FitAxisToHeight && template.Height > 0)
            {
                // The plot is about three quarters of the chart's height (less with a title); a label needs about two lines of room.
                double room = template.Height * (Child(chart, "title") is not null && (string?)Child(chart, "autoTitleDeleted")?.Attribute("val") != "1" ? 0.55 : 0.75);
                maxIntervals = Math.Clamp((int)Math.Floor(room / (fontSize0 * 2.2)), 1, 10);
            }
            var scale = AutoScale(lo, hi, fixedMin, fixedMax, fixedMajor, maxIntervals);
            return (scale.Min, scale.Max, Ticks(scale.Min, scale.Max, scale.Step, v => Format(v, code)), 0, reversed);
        }

        // The range of the data of some groups on one axis: plain values, or per-category sums when stacked.
        (double Lo, double Hi, double LoPositive) Range(IEnumerable<(ChartGrouping Grouping, IReadOnlyList<ChartSeries> Series)> groups)
        {
            double lo = double.MaxValue, hi = double.MinValue, loPositive = double.MaxValue;
            foreach (var (g, list) in groups)
            {
                foreach (var v in list.SelectMany(s => s.Values))
                    if (v is { } x) { (lo, hi) = (Math.Min(lo, x), Math.Max(hi, x)); if (x > 0) loPositive = Math.Min(loPositive, x); }
                // Error bars extend the automatic scale.
                foreach (var sr in list)
                    foreach (var bars in sr.ErrorBars?.Where(b => !b.Horizontal) ?? [])
                        for (int p = 0; p < sr.Values.Count && p < bars.Plus.Count; p++)
                            if (sr.Values[p] is { } x) (lo, hi) = (Math.Min(lo, x - bars.Minus[p]), Math.Max(hi, x + bars.Plus[p]));
                // Word scales a smoothed line to its points and the midpoint of each curved span (measured in Word 2021, t58: 117, 931, 930 reaches 981 halfway
                // between the last two, so 0 to 1200 by 200 where the points alone give 0 to 1000; 20, 85, 70 keeps 0 to 90 though its curve peaks at 87.1;
                // the midpoints fit all 33 charts, the whole curve or its thirds miss one; INFERRED: Word halves each span once).
                if (context.WordChartFrame && g == ChartGrouping.Clustered)
                    foreach (var sr in list.Where(sr => sr.Smooth))
                        foreach (var y in SmoothedValues(sr.Values)) (lo, hi) = (Math.Min(lo, y), Math.Max(hi, y));
                if (g == ChartGrouping.Stacked)
                    for (int p = 0; p < points; p++)
                    {
                        double positive = 0, negative = 0;
                        foreach (var s in list)
                            if (p < s.Values.Count && s.Values[p] is { } x) { if (x >= 0) positive += x; else negative += x; }
                        (lo, hi) = (Math.Min(lo, negative), Math.Max(hi, positive));
                    }
                // Stacked smoothed lines: each series' curve runs through the running totals and its whole curve counts, peak included (t59: 42, 42, 30 peaks at 42.89,
                // so 0 to 50 where the midpoints give 45; 11 stacked charts fit), unlike a clustered line's midpoints.
                if (context.WordChartFrame && g == ChartGrouping.Stacked && list.Any(sr => sr.Smooth))
                {
                    var total = new double?[points];
                    foreach (var sr in list)
                    {
                        for (int p = 0; p < points; p++) total[p] = p < sr.Values.Count && sr.Values[p] is { } x ? (total[p] ?? 0) + x : total[p];
                        if (sr.Smooth) foreach (var y in SmoothedValues(total, whole: true)) (lo, hi) = (Math.Min(lo, y), Math.Max(hi, y));
                    }
                }
            }
            return (lo, hi, loPositive);
        }

        // The midpoints of the spans of the curve through a series' values as SheetCharts draws it smoothed: Catmull-Rom, the end control points a third of the way along.
        static IEnumerable<double> SmoothedValues(IReadOnlyList<double?> values, bool whole = false)
        {
            for (int k = 0; k + 1 < values.Count; k++)
            {
                if (values[k] is not { } y1 || values[k + 1] is not { } y2) continue;
                double y0 = k > 0 && values[k - 1] is { } a ? a : 2 * y1 - y2, y3 = k + 2 < values.Count && values[k + 2] is { } b ? b : 2 * y2 - y1;
                double c1 = y1 + (y2 - y0) / 6, c2 = y2 - (y3 - y1) / 6;
                if (!whole) { yield return (y1 + 3 * c1 + 3 * c2 + y2) / 8; continue; }
                for (int i = 1; i < 64; i++)
                {
                    double t = i / 64.0, u = 1 - t;
                    yield return u * u * u * y1 + 3 * t * u * u * c1 + 3 * t * t * u * c2 + t * t * t * y2;
                }
            }
        }

        var ticks = new List<ChartTick>();
        double min = 0, max = 1, logBase = 0, secondaryMin = 0, secondaryMax = 1, secondaryLog = 0, xMin = 0, xMax = 1, xLog = 0;
        bool reverseValues = false, reverseX = false, reverseSecondary = false, secondaryShown = false;
        var xTicks = new List<ChartTick>();
        var secondaryTicks = new List<ChartTick>();
        string? secondaryTitle = null;
        XElement? secondaryStyleAxis = null;
        var extraGroups = new List<ChartGroup>();
        XElement? secondaryXAxis = null, secondaryYAxis = null;
        double secondaryXMin = 0, secondaryXMax = 1, secondaryXLog = 0;
        bool reverseSecondaryX = false, secondaryXShown = false;
        string? secondaryXTitle = null;
        var secondaryXTicks = new List<ChartTick>();
        if (xy)
        {
            double xlo = double.MaxValue, xhi = double.MinValue, xPositive = double.MaxValue;
            foreach (var v in series.SelectMany(sr => sr.XValues ?? []))
                if (v is { } x) { (xlo, xhi) = (Math.Min(xlo, x), Math.Max(xhi, x)); if (x > 0) xPositive = Math.Min(xPositive, x); }
            foreach (var sr in series)
                foreach (var bars in sr.ErrorBars?.Where(b => b.Horizontal) ?? [])
                    for (int p = 0; p < (sr.XValues?.Count ?? 0) && p < bars.Plus.Count; p++)
                        if (sr.XValues![p] is { } x) (xlo, xhi) = (Math.Min(xlo, x - bars.Minus[p]), Math.Max(xhi, x + bars.Plus[p]));
            string? xFallback = null;
            // Groups on the primary pair of axes share its horizontal range; those on another pair have their own.
            bool OnSecondaryPair(XElement extra) => !extra.Elements().Any(i => i.Name.LocalName == "axId" && AxisId(categoryAxis) == (string?)i.Attribute("val"));
            (double Lo, double Hi, double Positive) XRange(IEnumerable<ChartSeries> list)
            {
                double lo = double.MaxValue, hi = double.MinValue, positive = double.MaxValue;
                foreach (var v in list.SelectMany(sr => sr.XValues ?? []))
                    if (v is { } x) { (lo, hi) = (Math.Min(lo, x), Math.Max(hi, x)); if (x > 0) positive = Math.Min(positive, x); }
                foreach (var sr in list)
                    foreach (var bars in sr.ErrorBars?.Where(b => b.Horizontal) ?? [])
                        for (int p = 0; p < (sr.XValues?.Count ?? 0) && p < bars.Plus.Count; p++)
                            if (sr.XValues![p] is { } x) (lo, hi) = (Math.Min(lo, x - bars.Minus[p]), Math.Max(hi, x + bars.Plus[p]));
                return (lo, hi, positive);
            }
            var primaryX = series.Concat(extraSeries.Where(e => !OnSecondaryPair(e.Group)).SelectMany(e => e.Series));
            (xlo, xhi, xPositive) = XRange(primaryX);
            (xMin, xMax, xTicks, xLog, reverseX) = ValueScale(categoryAxis, xlo, xhi, xPositive, ChartGrouping.Clustered, xFallback, horizontal: true);
            var secondaryXSeries = extraSeries.Where(e => OnSecondaryPair(e.Group)).SelectMany(e => e.Series).ToList();
            if (secondaryXSeries.Count > 0)
            {
                var pair = extraSeries.First(e => OnSecondaryPair(e.Group)).Group.Elements().Where(i => i.Name.LocalName == "axId").Select(i => (string?)i.Attribute("val")).ToList();
                var axes = valueAxes.Where(a => pair.Contains(AxisId(a))).ToList();
                secondaryXAxis = axes.FirstOrDefault(a => (string?)Child(a, "axPos")?.Attribute("val") is "b" or "t") ?? axes.FirstOrDefault();
                secondaryYAxis = axes.FirstOrDefault(a => a != secondaryXAxis);
                if (secondaryXAxis is not null && secondaryYAxis is not null)
                {
                    var (slo, shi, sp) = XRange(secondaryXSeries);
                    (secondaryXMin, secondaryXMax, secondaryXTicks, secondaryXLog, reverseSecondaryX) = ValueScale(secondaryXAxis, slo, shi, sp, ChartGrouping.Clustered, null, horizontal: true);
                    secondaryXShown = !Flag(Child(secondaryXAxis, "delete"), "val");
                    secondaryXTitle = TextOf(Path(secondaryXAxis, "title", "tx", "rich"));
                }
            }
        }
        if (!slices)
        {
            var primaryId = AxisId(valueAxis);
            var primary = new List<(ChartGrouping, IReadOnlyList<ChartSeries>)> { (grouping, series) };
            var secondary = new List<(ChartGrouping, IReadOnlyList<ChartSeries>)>();
            XElement? secondaryAxis = null;
            foreach (var (extra, extraKind, read) in extraSeries)
            {
                var extraAxis = xy ? secondaryYAxis is not null && extra.Elements().Any(i => i.Name.LocalName == "axId" && (string?)i.Attribute("val") == AxisId(secondaryYAxis)) ? secondaryYAxis : null
                    : valueAxes.FirstOrDefault(a => extra.Elements().Any(i => i.Name.LocalName == "axId" && (string?)i.Attribute("val") == AxisId(a)));
                bool onSecondary = extraAxis is not null && extraAxis != valueAxis;
                var extraGrouping = GroupingOf(extra, extraKind);
                (onSecondary ? secondary : primary).Add((extraGrouping, read));
                if (onSecondary) secondaryAxis = extraAxis;
                extraGroups.Add(new ChartGroup(extraKind, extraGrouping, read, onSecondary,
                    Child(extra, "gapWidth") is { } eg ? Number(eg, "val", 150) : 150,
                    Child(extra, "overlap") is { } eo ? Number(eo, "val") : extraGrouping == ChartGrouping.Clustered ? 0 : 100));
            }
            var (lo, hi, loPositive) = Range(primary);
            var primaryGrouping = primary.Any(g => g.Item1 == ChartGrouping.PercentStacked) ? ChartGrouping.PercentStacked : ChartGrouping.Clustered;
            (min, max, ticks, logBase, reverseValues) = ValueScale(valueAxis, lo, hi, loPositive, primaryGrouping, sourceFormat, kind == ChartKind.Bar);
            if (secondaryAxis is not null)
            {
                var (slo, shi, sPositive) = Range(secondary);
                var secondaryGrouping = secondary.Any(g => g.Item1 == ChartGrouping.PercentStacked) ? ChartGrouping.PercentStacked : ChartGrouping.Clustered;
                (secondaryMin, secondaryMax, secondaryTicks, secondaryLog, reverseSecondary) = ValueScale(secondaryAxis, slo, shi, sPositive, secondaryGrouping, sourceFormat, kind == ChartKind.Bar);
                secondaryShown = !Flag(Child(secondaryAxis, "delete"), "val");
                secondaryStyleAxis = secondaryAxis;
                secondaryTitle = TextOf(Path(secondaryAxis, "title", "tx", "rich"));
            }
        }

        // ---- text and chrome
        var titleElement = Child(chart, "title");
        string? title = null;
        double? titleSize = null;
        if (titleElement is not null)
        {
            var rich = Path(titleElement, "tx", "rich");
            title = TextOf(rich);
            if (title is null && rich is null && series.Count == 1) title = series[0].Name; // an automatic title is the name of the only series
            if (Descendant(rich, "rPr", "defRPr")?.Attribute("sz") is { } sz && double.TryParse(sz.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var size) && size > 0) titleSize = size / 100;
        }
        // Excel titles a pie of one series with the series' name, if it has one (an unnamed series is "Series1" only in the legend).
        else if (!Flag(Child(chart, "autoTitleDeleted"), "val") && series.Count == 1 && slices && Child(Child(group, "ser"), "tx") is not null) title = series[0].Name;

        // Manual layouts count only when they are positions measured from the chart's edge, as Excel writes them.
        static (double X, double Y, double W, double H, bool Inner, bool HasSize)? ManualLayout(XElement? holder)
        {
            var m = Path(holder, "layout", "manualLayout");
            if (m is null || (string?)Child(m, "xMode")?.Attribute("val") != "edge" || (string?)Child(m, "yMode")?.Attribute("val") != "edge") return null;
            if (Child(m, "x") is null || Child(m, "y") is null) return null;
            double x = Number(Child(m, "x"), "val"), y = Number(Child(m, "y"), "val");
            double w = Number(Child(m, "w"), "val"), h = Number(Child(m, "h"), "val");
            if ((string?)Child(m, "wMode")?.Attribute("val") == "edge") w -= x;
            if ((string?)Child(m, "hMode")?.Attribute("val") == "edge") h -= y;
            return (x, y, w, h, (string?)Child(m, "layoutTarget")?.Attribute("val") == "inner", Child(m, "w") is not null && Child(m, "h") is not null);
        }
        ChartBox? plotBox = null;
        if (ManualLayout(plot) is { HasSize: true } pl && pl.X >= 0 && pl.Y >= 0 && pl.W > 0.05 && pl.H > 0.05 && pl.X + pl.W <= 1.001 && pl.Y + pl.H <= 1.001)
            plotBox = new ChartBox(pl.X, pl.Y, pl.W, pl.H, pl.Inner);
        (double X, double Y)? titlePosition = ManualLayout(titleElement) is { } tl && tl.X is >= 0 and < 1 && tl.Y is >= 0 and < 1 ? (tl.X, tl.Y) : null;

        var legendElement = Child(chart, "legend");
        var legend = legendElement is null ? LegendPosition.None : (string?)Child(legendElement, "legendPos")?.Attribute("val") switch
        {
            "l" => LegendPosition.Left, "t" => LegendPosition.Top, "b" => LegendPosition.Bottom, _ => LegendPosition.Right,
        };

        ChartBox? legendBox = ManualLayout(legendElement) is { } ll && ll.X is >= 0 and < 1 && ll.Y is >= 0 and < 1 ? new ChartBox(ll.X, ll.Y, ll.W, ll.H, false) : null;

        // Text formatting: the chart's base style (color, font, weight; its size is the base size) under each part's own.
        var baseStyle = TextStyleOf(Child(space, "txPr"), theme);
        // Word, a chart with no chart-level txPr: its text uses the document theme's minor latin font (what DrawingML specifies; INFERRED from one sample where the
        // theme font and the document default were both Arial). Without a theme font the shared default stays.
        bool wordNoBase = context.WordChartFrame && Child(space, "txPr") is null;
        var statedBase = baseStyle;
        if (wordNoBase && theme.MinorLatin is { } minorFont) baseStyle = new ChartTextStyle(Family: minorFont);
        var baseWithoutSize = baseStyle is null ? null : baseStyle with { Size = null };
        ChartTextStyle? Part(XElement? holder) => MergeStyles(baseWithoutSize, TextStyleOf(holder, theme));
        var labelProperties = group.Descendants().Where(e => e.Name.LocalName == "dLbls").Select(d => Child(d, "txPr")).FirstOrDefault(x => x is not null);
        var titleStyle = Part(Path(titleElement, "tx", "rich"));
        // A title whose rich text states no size, bold or typeface (in its runs or defaults, nor the chart's own text properties) is 18 pt regular Arial (measured in Office 2016, Excel and PowerPoint).
        bool plainRichTitle = titleElement is not null && Path(titleElement, "tx", "rich") is { } richTitle && title is not null
            && !richTitle.Descendants().Where(e => e.Name.LocalName is "rPr" or "defRPr").Any(e => e.Attribute("sz") is not null || e.Attribute("b") is not null || Child(e, "latin") is not null)
            && statedBase is not { Bold: not null } && (context.WordChartFrame || statedBase is not { Family: not null });
        // Word follows this too, and a typeface in the chart's text properties does not stop it (measured in Word 2021: ArialMT with and without a chart-level txPr). Word 2016 drew it bold at the chart's text size in the chart font
        // (one sample); dotoffice follows 2021.
        if (plainRichTitle) titleStyle = MergeStyles(new ChartTextStyle(Bold: false, Family: "Arial"), titleStyle);
        else if (context.PresentationTitle) titleStyle = MergeStyles(new ChartTextStyle(Bold: true), titleStyle);
        var textStyles = new ChartTextStyles
        {
            Title = titleStyle,
            ValueAxis = Part(Child(valueAxis, "txPr")), CategoryAxis = Part(Child(categoryAxis, "txPr")),
            ValueAxisTitle = Part(Path(valueAxis, "title", "tx", "rich")), CategoryAxisTitle = Part(Path(categoryAxis, "title", "tx", "rich")),
            SecondaryAxis = Part(Child(secondaryStyleAxis, "txPr")), SecondaryAxisTitle = Part(Path(secondaryStyleAxis, "title", "tx", "rich")),
            SecondaryXAxisTitle = Part(Path(secondaryXAxis, "title", "tx", "rich")),
            Legend = Part(Child(legendElement, "txPr")), DataLabels = Part(labelProperties),
        };

        var gridStyle = Child(valueAxis, "majorGridlines") is not null ? GridlineStyle(valueAxis, theme) : GridlineStyle(categoryAxis, theme);
        Color? background = context.FramedChartArea ? Color.White : null, border = context.FramedChartArea ? new Color(0x86, 0x86, 0x86) : null;
        double borderWidth = 0.75;
        if (context.WordChartFrame) (background, border, borderWidth) = (Color.White, new Color(0x89, 0x89, 0x89), 0.5);
        // Word fills the plot area of a column, bar, line or scatter chart white when no fill is stated (measured, Word 2021).
        Color? plotBackground = context.WordChartFrame && kind is ChartKind.Column or ChartKind.Bar or ChartKind.Line or ChartKind.Scatter ? Color.White : null, defaultText = null;
        var (styleP, styleBlock) = StyleParts(chartStyle);
        if (styleBlock == 4)
        {
            background = Color.White;
            (border, borderWidth) = context.FramedChartArea ? (new Color(0x86, 0x86, 0x86), 0.75) : (new Color(0x89, 0x89, 0x89), 0.5);
            plotBackground = styleP <= 2 ? new Color(0xE7, 0xE7, 0xE7) : theme[4 + styleP - 3] ?? new Color(0x44, 0x72, 0xC4);
        }
        else if (styleBlock == 5)
        {
            (background, border, plotBackground, defaultText) = (Color.Black, null, new Color(0x3F, 0x3F, 0x3F), Color.White);
        }
        Color? plotBorder = null;
        double plotBorderWidth = 0.75;
        if (Child(plot, "spPr") is { } plotProperties)
        {
            plotBackground = Child(plotProperties, "noFill") is not null ? null : SolidFill(plotProperties, theme, plotBackground);
            if (Child(plotProperties, "ln") is { } plotLine && Child(plotLine, "solidFill") is not null)
            {
                plotBorder = SolidFill(plotLine, theme);
                if (plotLine.Attribute("w") is { } pw && double.TryParse(pw.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var pemu) && pemu > 0 && pemu < 2e9) plotBorderWidth = pemu / 12700;
            }
        }
        if (Child(space, "spPr") is { } chartProperties)
        {
            background = SolidFill(chartProperties, theme, background);
            var ln = Child(chartProperties, "ln");
            if (ln is not null && ln.Elements().Any(e => e.Name.LocalName is "noFill" or "solidFill")) border = SolidFill(ln, theme);
        }
        // Word draws tick marks only on the measured charts: no secondary axis, no reversed axis, and (column, bar, line) no crossBetween midCat.
        bool wordTicks = context.WordChartFrame && kind is ChartKind.Column or ChartKind.Bar or ChartKind.Line or ChartKind.Scatter;
        wordTicks = wordTicks && context.WordChartFrame && secondaryStyleAxis is null && !reverseValues && !reverseX
            && (string?)Child(Child(categoryAxis, "scaling"), "orientation")?.Attribute("val") != "maxMin"
            && (kind == ChartKind.Scatter || (string?)Child(valueAxis, "crossBetween")?.Attribute("val") != "midCat");
        // Word 2016 (measured): gridlines, axis lines and ticks are black without a style or with a plain c:style, 898989 when the chart has a c14:style
        // (inside mc:AlternateContent); a stated axis line (spPr/ln) colors that axis and its ticks, and sets their width.
        bool word = context.WordChartFrame;
        bool c14Style = word && space.Elements().Where(e => e.Name.LocalName == "AlternateContent").Descendants().Any(e => e.Name.LocalName == "style" && e.Name.NamespaceName != space.Name.NamespaceName);
        Color lineDefault = c14Style ? new Color(0x89, 0x89, 0x89) : Color.Black;
        (double? Width, Color Color) AxisLine(XElement? axis)
        {
            var ln = word ? Path(axis, "spPr", "ln") : null;
            double? width = ln?.Attribute("w") is { } lw && double.TryParse(lw.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var lemu) && lemu > 0 && lemu < 2e9 ? lemu / 12700 : null;
            return (width, ln is not null && Child(ln, "noFill") is null && SolidFill(ln, theme) is { } lc ? lc : lineDefault);
        }
        var valueLine = AxisLine(valueAxis);
        var categoryLine = AxisLine(categoryAxis);
        // A missing majorTickMark is "cross" (measured in Word); a missing minorTickMark is none.
        ChartTickMark Tick(XElement? axis, string name, ChartTickMark whenAbsent) => !wordTicks ? ChartTickMark.None : (string?)Child(axis, name)?.Attribute("val") switch
        {
            "out" => ChartTickMark.Out, "in" => ChartTickMark.In, "cross" => ChartTickMark.Cross, "none" => ChartTickMark.None, _ => whenAbsent,
        };
        double fontSize = Descendant(Child(space, "txPr"), "defRPr")?.Attribute("sz") is { } baseSize && double.TryParse(baseSize.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var s0) && s0 > 0 ? s0 / 100 : 10;

        double gap = Child(group, "gapWidth") is { } g ? Number(g, "val", 150) : 150;
        double overlap = Child(group, "overlap") is { } o ? Number(o, "val") : grouping == ChartGrouping.Clustered ? 0 : 100;

        return template with
        {
            Kind = kind, HiLowLines = group.Name.LocalName == "stockChart" || Child(group, "hiLowLines") is not null, HiLowColor = SolidFill(Path(group, "hiLowLines", "spPr", "ln"), theme), HiLowWidth = Path(group, "hiLowLines", "spPr", "ln")?.Attribute("w") is { } hw && double.TryParse(hw.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var hwEmu) && hwEmu > 0 && hwEmu < 2e9 ? hwEmu / 12700 : null, UpDownBars = Child(group, "upDownBars") is not null, UpDownGap = (double?)Path(group, "upDownBars", "gapWidth")?.Attribute("val") ?? 150, Grouping = grouping, Title = title, TitleSize = titleSize ?? (plainRichTitle ? 18 : context.PresentationTitle ? Math.Round(fontSize * 1.2, 1) : 14), Categories = categories, Series = series, Legend = legend,
            Ticks = ticks, ValueMin = min, ValueMax = max,
            ShowValueAxis = valueAxis is not null && !Flag(Child(valueAxis, "delete"), "val"),
            ShowCategoryAxis = categoryAxis is not null && !Flag(Child(categoryAxis, "delete"), "val"),
            MajorGridlines = Child(valueAxis, "majorGridlines") is not null && !gridStyle.Hidden,
            AxisLineWidth = context.GridlineWidth, GridlineWidth = gridStyle.Width ?? context.GridlineWidth, GridlineColor = gridStyle.Color ?? lineDefault,
            ValueAxisTitle = TextOf(Path(valueAxis, "title", "tx", "rich")), CategoryAxisTitle = TextOf(Path(categoryAxis, "title", "tx", "rich")),
            GapWidth = gap, Overlap = Math.Clamp(overlap, -100, 100),
            ShowPercent = series.Any(s => s.Labels is not null) && slices,
            ValueAxisTicks = Tick(valueAxis, "majorTickMark", ChartTickMark.Cross), CategoryAxisTicks = Tick(categoryAxis, "majorTickMark", ChartTickMark.Cross),
            ValueAxisMinorTicks = Tick(valueAxis, "minorTickMark", ChartTickMark.None), CategoryAxisMinorTicks = Tick(categoryAxis, "minorTickMark", ChartTickMark.None),
            ValueAxisColor = valueLine.Color, CategoryAxisColor = categoryLine.Color, ValueAxisWidth = valueLine.Width, CategoryAxisWidth = categoryLine.Width,
            WordLayout = context.WordChartFrame, WordLegendTopRight = context.WordChartFrame && (string?)Child(legendElement, "legendPos")?.Attribute("val") == "tr", Background = background, Border = border, BorderWidth = borderWidth, PlotBackground = plotBackground, PlotBorder = plotBorder, PlotBorderWidth = plotBorderWidth, DefaultTextColor = defaultText, FontSize = fontSize, TextColor = context.TextColor,
            XTicks = xTicks, XMin = xMin, XMax = xMax, XGridlines = xy && Child(categoryAxis, "majorGridlines") is not null && !(GridlineStyle(categoryAxis, theme).Hidden),
            CategoriesBetween = (string?)Child(valueAxis, "crossBetween")?.Attribute("val") is { } crossing ? crossing != "midCat" : kind != ChartKind.Area,
            HoleSize = Child(group, "holeSize") is { } hole ? Math.Clamp(Number(hole, "val", 50), 10, 90) / 100 : 0.5,
            FirstSliceAngle = Child(group, "firstSliceAng") is { } angle ? Number(angle, "val") : 0,
            BubbleScale = Child(group, "bubbleScale") is { } bubble ? Math.Clamp(Number(bubble, "val", 100), 0, 300) : 100,
            Filled = filled,
            LogBase = logBase, XLogBase = xLog, SecondaryLogBase = secondaryLog, ReverseValues = reverseValues, ReverseX = reverseX, ReverseSecondary = reverseSecondary,
            ReverseCategories = (string?)Child(Child(categoryAxis, "scaling"), "orientation")?.Attribute("val") == "maxMin" && !xy,
            SecondaryXTicks = secondaryXTicks, SecondaryXMin = secondaryXMin, SecondaryXMax = secondaryXMax, SecondaryXLogBase = secondaryXLog,
            ReverseSecondaryX = reverseSecondaryX, ShowSecondaryXAxis = secondaryXShown, SecondaryXAxisTitle = secondaryXTitle,
            ExtraGroups = extraGroups, SecondaryTicks = secondaryTicks, SecondaryMin = secondaryMin, SecondaryMax = secondaryMax,
            SecondaryAxisTitle = secondaryTitle, ShowSecondaryAxis = secondaryShown,
            PlotArea = plotBox, TitlePosition = titlePosition, LegendBox = legendBox, LegendOverlay = Flag(Child(legendElement, "overlay"), "val"), TextStyles = textStyles,
        };
    }

    /// <summary>
    /// The text formatting a <c>txPr</c> or rich text body asks for: the paragraph's default run properties, overridden by the first
    /// run's. Null when it sets nothing.
    /// </summary>
    internal static ChartTextStyle? TextStyleOf(XElement? holder, DmlTheme theme)
    {
        if (holder is null) return null;
        ChartTextStyle? style = null;
        // The angle the text is turned by: bodyPr's rot in 60000ths of a degree clockwise (-60000000 means automatic), or its vertical text mode.
        if (Descendant(holder, "bodyPr") is { } body)
        {
            double? turn = body.Attribute("rot") is { } rot && double.TryParse(rot.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var r) && Math.Abs(r) <= 21_600_000 ? -r / 60000
                : (string?)body.Attribute("vert") switch { "vert270" => 90, "vert" => -90, _ => null };
            if (turn is { } t) style = new ChartTextStyle(Rotation: t);
        }
        foreach (var name in new[] { "defRPr", "rPr" })
        {
            if (Descendant(holder, name) is not { } e) continue;
            double? size = e.Attribute("sz") is { } sz && double.TryParse(sz.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && v > 0 ? v / 100 : null;
            bool? bold = e.Attribute("b") is { } b ? b.Value is "1" or "true" : null;
            bool? italic = e.Attribute("i") is { } i ? i.Value is "1" or "true" : null;
            string? family = (string?)Child(e, "latin")?.Attribute("typeface");
            if (family is { Length: 0 } or ['+', ..]) family = null; // theme font tokens such as +mn-lt keep the default
            Color? color = Child(e, "solidFill") is not null ? SolidFill(e, theme) : null;
            style = MergeStyles(style, new ChartTextStyle(size, color, bold, italic, family, style?.Rotation));
        }
        return style;
    }

    /// <summary>The style <paramref name="over"/> on top of <paramref name="under"/>: what the first sets wins; null when both set nothing.</summary>
    internal static ChartTextStyle? MergeStyles(ChartTextStyle? under, ChartTextStyle? over)
    {
        if (under is null) return IsEmpty(over) ? null : over;
        if (over is null) return under;
        var merged = new ChartTextStyle(over.Size ?? under.Size, over.Color ?? under.Color, over.Bold ?? under.Bold, over.Italic ?? under.Italic, over.Family ?? under.Family, over.Rotation ?? under.Rotation);
        return IsEmpty(merged) ? null : merged;
    }

    private static bool IsEmpty(ChartTextStyle? s) => s is null || (s.Size is null && s.Color is null && s.Bold is null && s.Italic is null && s.Family is null && s.Rotation is null);

    private static XElement? Descendant(XElement? root, params string[] names) =>
        root?.Descendants().FirstOrDefault(e => names.Contains(e.Name.LocalName));

    /// <summary>
    /// The color Excel and PowerPoint 2016 give an automatic marker: the theme's accent for the series' <c>c:idx</c>, varied
    /// by level: a chart of n series has floor(n / 6) + 1 levels c, and level k is shaded or tinted (in linear RGB) by 0.7 (2k - (c - 1)) / (c + 1).
    /// A fit, not a documented rule: within 2 per channel of all 223 series of 13 Word and PowerPoint 2016 charts of 5 to 36 series. More series and gaps in c:idx are untested.
    /// </summary>
    /// <summary>The shade (negative) or tint (positive) of level k of n: 0.7 (2k - (n - 1)) / (n + 1), but -0.24 and +0.23 for the two levels of 6 to 11 series, where Word measures 5089BC, D26E2A (shade) and 97B9E0, F1A78A (tint).</summary>
    internal static double LevelAmount(int k, int n) => n == 2 ? (k == 0 ? -0.24 : 0.23) : 0.7 * (2 * k - (n - 1)) / (n + 1);

    internal static Color AutomaticMarkerColor(DmlTheme theme, int index, int cycles)
    {
        var accent = theme[4 + index % 6] ?? new Color(0x44, 0x72, 0xC4);
        if (cycles < 2) return accent;
        int cycle = index / 6 % cycles;
        double amount = LevelAmount(cycle, cycles);
        return amount < -1e-9 ? Shade(accent, 1 + amount) : amount > 1e-9 ? Tint(accent, 1 - amount) : accent;
    }


    // Arial's (Helvetica-metric) advances, in thousandths of an em, for ' ' to '~'.
    private static readonly short[] ArialAdvances = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584];

    /// <summary>A string's width in Arial at the size, as text is not measured here: ASCII by Arial's advances, anything else 0.556 em.</summary>
    internal static double EstimatedWidth(string text, double size) => text.Sum(ch => ch is >= ' ' and <= '~' ? ArialAdvances[ch - ' '] : 556) / 1000.0 * size;

    /// <summary>The palette number p (1 to 8) and the block (0 to 5) of a <c>c:style</c>; an absent or out-of-range style counts as style 2.</summary>
    internal static (int P, int Block) StyleParts(int? style)
    {
        int s = style is >= 1 and <= 48 ? style.Value : 2;
        return ((s - 1) % 8 + 1, (s - 1) / 8);
    }

    // Fitted from Office 2016 PDFs of one default theme (not a documented rule): the six grays of styles 1, 9, 17, 25, 33; block 5 (41-48) lightens
    // two of them. F0F0F0 is an estimate and the sixth gray comes from a shaded-level sample.
    private static readonly Color[] StyleGrays = [new(0x61, 0x61, 0x61), new(0xB3, 0xB3, 0xB3), new(0x81, 0x81, 0x81), new(0x50, 0x50, 0x50), new(0x95, 0x95, 0x95), new(0xDA, 0xDA, 0xDA)];

    /// <summary>
    /// The color Office 2016 gives a series with no fill or line of its own, by <c>c:style</c> (p = palette 1 to 8): p 2 the theme's accents (<see cref="AutomaticMarkerColor"/>),
    /// p 3 to 8 the accent p - 2 alone, shaded and tinted by 0.7 (2i - (n - 1)) / (n + 1) over n series, p 1 six grays with the same levels as p 2.
    /// A fit to measured charts of 3 to 25 series, not a documented rule.
    /// </summary>
    internal static Color AutomaticSeriesColor(DmlTheme theme, int? style, int index, int count)
    {
        var (p, block) = StyleParts(style);
        if (p == 2) return AutomaticMarkerColor(theme, index, 1 + count / 6);
        if (index < 0) index = 0;
        Color Vary(Color baseColor, int position, int levels)
        {
            double amount = levels < 2 ? 0 : LevelAmount(position, levels);
            return amount < -1e-9 ? Shade(baseColor, 1 + amount) : amount > 1e-9 ? Tint(baseColor, 1 - amount) : baseColor;
        }
        if (p == 1)
        {
            var gray = StyleGrays[index % 6];
            if (block == 5 && index % 6 == 0) gray = new Color(0xF9, 0xF9, 0xF9);
            else if (block == 5 && index % 6 == 3) gray = new Color(0xF0, 0xF0, 0xF0);
            int levels = 1 + count / 6;
            return Vary(gray, index / 6 % levels, levels);
        }
        var accent = theme[4 + p - 3] ?? new Color(0x44, 0x72, 0xC4);
        int n = Math.Max(count, 1);
        return Vary(accent, index % n, n);
    }

    /// <summary>
    /// The outline of a column or bar that states none: styles 9 to 16 white (PowerPoint) or F9F9F9 (Excel); styles 33 to 40 a 0.5 linear shade of the plain accent (35 to 40) or of
    /// the series' fill (34), black for 33 (not measured in Excel). A fit: within 5 per channel of six measured values per application.
    /// </summary>
    internal static Color? BarOutlineColor(DmlTheme theme, int? style, bool excel, int index, int count)
    {
        var (p, block) = StyleParts(style);
        if (block == 1) return excel ? new Color(0xF9, 0xF9, 0xF9) : Color.White;
        if (block != 4) return null;
        if (p == 1) return Color.Black;
        if (p == 2) return Shade(AutomaticSeriesColor(theme, style, index, count), 0.5);
        return Shade(theme[4 + p - 3] ?? new Color(0x44, 0x72, 0xC4), 0.5);
    }

    /// <summary>The default color of the i-th series: the theme's accents, then darker and lighter variants of them.</summary>
    internal static Color PaletteColor(DmlTheme theme, int index)
    {
        var accent = theme[4 + index % 6] ?? new Color(0x44, 0x72, 0xC4);
        return (index / 6) switch
        {
            0 => accent,
            1 => accent.Blend(Color.Black, 0.4),
            2 => accent.Blend(Color.White, 0.4),
            _ => accent.Blend(Color.Black, 0.2),
        };
    }

    private static List<ChartTick> Ticks(double min, double max, double step, Func<double, string> label)
    {
        var ticks = new List<ChartTick>();
        if (step <= 0 || !double.IsFinite(step)) step = 1;
        for (int i = 0; i <= 60; i++)
        {
            double value = Math.Round(min + i * step, 10);
            if (value > max + step * 1e-6) break;
            ticks.Add(new ChartTick(value, label(value)));
        }
        return ticks;
    }

    /// <summary>
    /// Excel's automatic value axis: the minimum is zero unless the data lies in a narrow band far from it, the maximum leaves 5 % of
    /// headroom (all-equal values start at zero: measured in Word 2021), and the major unit is the smallest 1, 2 or 5 times a power of ten that gives at most ten intervals.
    /// </summary>
    internal static (double Min, double Max, double Step) AutoScale(double dataMin, double dataMax, double? fixedMin, double? fixedMax, double? fixedMajor, int maxIntervals = 10)
    {
        double lo = dataMin, hi = dataMax;
        if (lo >= 0)
        {
            if (hi > lo && hi > 0 && (hi - lo) / hi <= 1.0 / 6) lo -= (hi - lo) / 2; else lo = 0;
            if (lo < 0 && dataMin >= 0) lo = Math.Max(lo, 0);
        }
        else if (hi <= 0)
        {
            if (hi > lo && lo < 0 && (hi - lo) / -lo <= 1.0 / 6) hi += (hi - lo) / 2; else hi = 0;
            if (hi > 0 && dataMax <= 0) hi = Math.Min(hi, 0);
        }
        if (hi > lo && hi > 0) hi += 0.05 * (hi - lo);
        if (lo < 0 && dataMin < 0) lo -= 0.05 * (hi - lo);
        if (fixedMin is { } fm) lo = fm;
        if (fixedMax is { } fx) hi = fx;
        if (hi <= lo) hi = lo + 1;

        double step;
        if (fixedMajor is { } fixedStep) step = fixedStep;
        else
        {
            double magnitude = Math.Pow(10, Math.Floor(Math.Log10((hi - lo) / maxIntervals)));
            step = magnitude;
            foreach (var factor in new[] { 1.0, 2, 5, 10 })
            {
                step = factor * magnitude;
                if ((hi - lo) / step <= maxIntervals + 1e-9) break;
            }
        }
        if (fixedMin is null) lo = Math.Floor(lo / step + 1e-9) * step;
        if (fixedMax is null) hi = Math.Ceiling(hi / step - 1e-9) * step;
        if (hi <= lo) hi = lo + step;
        return (Math.Round(lo, 10), Math.Round(hi, 10), step);
    }
}
