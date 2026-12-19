using DotOffice.Core;

namespace DotOffice.Layout;

internal sealed partial class SheetLayoutEngine
{
    /// <summary>
    /// Draws a shape into its frame: the filled outline, the stroke, then the text. Rotation applies to everything, mirroring only to the
    /// outline (text is never mirrored).
    /// </summary>
    private void EmitShape(SheetShape shape, double x, double y, double width, double height,
        (double X, double Y, double Width, double Height) visible, List<LayoutItem> items)
    {
        int pushed = 1;
        items.Add(new PushItem(visible));
        double cx = x + width / 2, cy = y + height / 2;
        if (shape.Rotation != 0)
        {
            items.Add(new PushItem(null, shape.Rotation, cx, cy));
            pushed++;
        }
        bool flipped = shape.FlipH || shape.FlipV;
        if (shape.Glow is { } glow) EmitGlow(shape, glow, x, y, width, height, flipped, items);
        if (shape.Reflection is { } reflection && shape.Geometry != ShapeGeometry.Line) EmitReflection(shape, reflection, x, y, width, height, items);
        if (shape.Shadow is { } shadow)
        {
            // The shadow is the shape's outline in the shadow color, moved and translucent. A blur is a 7 x 7 grid of such copies, each so
            // faint that the middle, where they all overlap, ends up with the shadow's opacity. The copies sit at the quantiles of a Gaussian
            // whose deviation is the blur radius / 2.8, so that the edge falls off as PowerPoint 2021's does (fitted on 8 and 15 pt blurs).
            bool filled = shape.Fill is not null || shape.FillGradient is not null || shape.FillPattern is not null || shape.FillImage is not null;
            // A filled shape's outline is cast with its fill as one area (the frame grown by half the line), so that the translucent copies
            // do not darken where the line overlaps the fill.
            bool merged = filled && shape.LineColor is not null && shape.LineWidth > 0 && shape.Geometry != ShapeGeometry.Line;
            double grow = merged ? (shape.LineOutside ? shape.LineWidth : shape.LineWidth / 2) : 0;
            var dark = shape with
            {
                Fill = filled ? shadow.Color : null, FillGradient = null, FillPattern = null, FillImage = null, Shadow = null,
                LineColor = shape.LineColor is null || merged ? null : shadow.Color, Paragraphs = [],
            };
            var (offsets, copyOpacity) = ShadowCopies(shadow);
            // The text is shadowed too (seen where it is not over the fill), its glyphs drawn as outlines in the shadow color.
            var text = new List<LayoutItem>();
            if (shape.Paragraphs.Count > 0 && shape.Geometry != ShapeGeometry.Line)
            {
                EmitShapeText(shape, x, y, width, height, text);
                text = text.Select(item => item switch
                {
                    TextItem t => t with { Color = shadow.Color, AsPaths = true },
                    LineItem l => l with { Color = shadow.Color },
                    PushItem or PopItem => item,
                    _ => null,
                }).OfType<LayoutItem>().ToList();
            }
            foreach (double ox in offsets)
                foreach (double oy in offsets)
                {
                    double dx = shadow.Dx + ox, dy = shadow.Dy + oy;
                    items.Add(new PushItem(null, 0, cx + dx, cy + dy, shape.FlipH, shape.FlipV, copyOpacity));
                    EmitOutline(dark, x + dx - grow, y + dy - grow, width + 2 * grow, height + 2 * grow, items);
                    items.Add(new PopItem());
                    if (text.Count == 0) continue;
                    // The text is not mirrored with a flipped shape, so its copies are moved without the flip.
                    items.Add(new PushItem(null, 0, cx, cy, false, false, copyOpacity));
                    items.AddRange(text.Select(item => item.Offset(dx, dy)));
                    items.Add(new PopItem());
                }
        }
        if (flipped) items.Add(new PushItem(null, 0, cx, cy, shape.FlipH, shape.FlipV));
        if (shape.SoftEdge >= 0.5 && shape.Geometry != ShapeGeometry.Line && shape.Paths?.Any(p => p.Rings is not null) != true) EmitSoftEdged(shape, x, y, width, height, items);
        else if (shape.LineOutside && shape.LineColor is not null && shape.LineWidth > 0)
        {
            // The outline runs around the frame grown by half its width, so that it lies wholly outside, with round corners.
            double half = shape.LineWidth / 2;
            EmitOutline(shape with { LineColor = null }, x, y, width, height, items);
            EmitOutline(shape with { Fill = null, FillGradient = null, FillPattern = null, FillImage = null }, x - half, y - half, width + 2 * half, height + 2 * half, items, round: true);
        }
        else EmitOutline(shape, x, y, width, height, items);
        if (flipped) items.Add(new PopItem());
        if (shape.Paragraphs.Count > 0 && shape.Geometry != ShapeGeometry.Line)
        {
            var text = new List<LayoutItem>();
            EmitShapeText(shape, x, y, width, height, text);
            EmitTextShadows(text, items);
            items.AddRange(text);
        }
        for (int i = 0; i < pushed; i++) items.Add(new PopItem());
    }

    /// <summary>Where a shadow's copies sit around its place (on each axis) and how opaque each is, so that together they make its blur.</summary>
    private static (double[] Offsets, double CopyOpacity) ShadowCopies(ShapeShadow shadow)
    {
        if (shadow.Blur < 0.5) return ([0], shadow.Opacity);
        double[] offsets = [.. BlurQuantiles.Select(z => z * shadow.Blur / BlurSigmas)];
        return (offsets, 1 - Math.Pow(1 - Math.Min(shadow.Opacity, 0.999), 1.0 / (offsets.Length * offsets.Length)));
    }

    /// <summary>
    /// The shadows the text casts itself (a run's own shadow, as in WordArt): copies of its glyphs as outlines in the shadow color, laid
    /// under the text, inside the same turns and clips.
    /// </summary>
    private static void EmitTextShadows(List<LayoutItem> text, List<LayoutItem> items)
    {
        if (!text.Any(i => i is TextItem { Shadow: not null, AsPaths: false })) return;
        foreach (var item in text)
        {
            if (item is PushItem or PopItem) { items.Add(item); continue; }
            if (item is not TextItem { Shadow: { } shadow, AsPaths: false } run) continue;
            var (offsets, copyOpacity) = ShadowCopies(shadow);
            foreach (double ox in offsets)
                foreach (double oy in offsets)
                {
                    items.Add(new PushItem(null, Opacity: copyOpacity));
                    items.Add(run.Offset(shadow.Dx + ox, shadow.Dy + oy) is TextItem copy ? copy with { Color = shadow.Color, AsPaths = true, Shadow = null } : run);
                    items.Add(new PopItem());
                }
        }
    }

    /// <summary>The standard normal quantiles at (i + 0.5) / 7: where a blurred shadow's copies sit, in deviations.</summary>
    private static readonly double[] BlurQuantiles = [-1.4652, -0.7916, -0.3661, 0, 0.3661, 0.7916, 1.4652];

    /// <summary>How many deviations of the shadow's Gaussian fit in its blur radius.</summary>
    private const double BlurSigmas = 2.8;

    /// <summary>
    /// A reflection: the shape (without its text and effects) mirrored about a line half the reflection's distance under its bottom edge,
    /// faded by layers. Layer k covers the reflected area from its top down to the end of the k-th band, so the opacity at a band is that of
    /// the layers reaching it (those with a band index at or after its own); each layer's opacity is picked so that they add up to the
    /// opacity the fade has there (from the start to the end opacity, down to where the reflection has faded out). Nested layers leave no seams.
    /// </summary>
    private static void EmitReflection(SheetShape shape, ShapeReflection reflection, double x, double y, double w, double h, List<LayoutItem> items)
    {
        const int Bands = 16;
        double cx = x + w / 2, bottom = y + h, top = bottom + reflection.Distance, axis = bottom + reflection.Distance / 2;
        var mirrored = shape with { Paragraphs = [], Glow = null, Shadow = null, SoftEdge = 0, Reflection = null };
        bool flipped = shape.FlipH || shape.FlipV;
        double span = h * reflection.EndPosition;
        double Target(int band) => band >= Bands ? 0 : Math.Clamp(reflection.StartOpacity + (reflection.EndOpacity - reflection.StartOpacity) * (band + 0.5) / Bands, 0, 0.999);
        for (int k = 0; k < Bands; k++)
        {
            double opacity = 1 - (1 - Target(k)) / (1 - Target(k + 1));
            if (opacity <= 0.002) continue;
            items.Add(new PushItem((x - w, top, w * 3, span * (k + 1) / Bands)));
            items.Add(new PushItem(null, 0, cx, axis, false, true, opacity));
            if (flipped) items.Add(new PushItem(null, 0, cx, y + h / 2, shape.FlipH, shape.FlipV));
            EmitOutline(mirrored, x, y, w, h, items);
            if (flipped) items.Add(new PopItem());
            items.Add(new PopItem());
            items.Add(new PopItem());
        }
    }

    /// <summary>
    /// A closed outline stroked with each segment run on past its ends to the miter of the corner, so that no wedge is left open on the
    /// outer side of a turn (the overlap falls on the inner side). Corners sharper than 120° keep a shorter reach.
    /// </summary>
    private static void EmitMiteredStroke(List<(double X, double Y)> points, double width, Color color, List<LayoutItem> items)
    {
        int n = points.Count;
        if (n < 3) { EmitStroke(points, true, width, color, LineStyle.Solid, default, default, items); return; }
        double Direction(int i) { var (a, b) = (points[i], points[(i + 1) % n]); return Math.Atan2(b.Y - a.Y, b.X - a.X); }
        double Reach(int i, int j)
        {
            double turn = Math.Abs(Direction(j) - Direction(i));
            if (turn > Math.PI) turn = 2 * Math.PI - turn;
            return width / 2 * Math.Tan(Math.Min(turn, 2 * Math.PI / 3) / 2);
        }
        for (int i = 0; i < n; i++)
        {
            var (a, b) = (points[i], points[(i + 1) % n]);
            double length = Math.Sqrt((b.X - a.X) * (b.X - a.X) + (b.Y - a.Y) * (b.Y - a.Y));
            if (length < 1e-9) continue;
            double ux = (b.X - a.X) / length, uy = (b.Y - a.Y) / length, back = Reach((i + n - 1) % n, i), front = Reach(i, (i + 1) % n);
            items.Add(new LineItem(a.X - ux * back, a.Y - uy * back, b.X + ux * front, b.Y + uy * front, width, color));
        }
    }

    /// <summary>The first outline of a path and its further rings.</summary>
    private static IEnumerable<IReadOnlyList<(double X, double Y)>> AllRings(ShapePath path) => path.Rings is { } more ? more.Prepend(path.Points) : [path.Points];

    /// <summary>
    /// A glow: the outline stroked four times, from thin to as wide as the glow's radius reaches, each translucent, under the shape. Near the
    /// outline all four overlap and the glow is at its strongest; it fades out to the radius.
    /// </summary>
    private static void EmitGlow(SheetShape shape, ShapeGlow glow, double x, double y, double w, double h, bool flipped, List<LayoutItem> items)
    {
        const int Layers = 4;
        double cx = x + w / 2, cy = y + h / 2;
        double layerOpacity = 1 - Math.Pow(1 - Math.Min(glow.Opacity, 0.999), 1.0 / Layers);
        var outlines = new List<(List<(double X, double Y)> Points, bool Closed)>();
        if (shape.Paths is { } paths)
            outlines.AddRange(paths.Where(p => p.Points.Count >= 2).SelectMany(p => AllRings(p).Select(r => (r.Select(q => (X: x + q.X * w, Y: y + q.Y * h)).ToList(), p.Closed))));
        else if (shape.Geometry == ShapeGeometry.Line) outlines.Add(([(x, y), (x + w, y + h)], false));
        else outlines.Add((Outline(shape, w, h).Select(p => (X: x + p.X, Y: y + p.Y)).ToList(), true));
        // Over a filled shape the glow is clipped to the outside of its outline: the strokes' inner halves would show through a translucent
        // fill. The clip is a frame well beyond the reach of the glow with the outlines of the filled parts cut out of it.
        List<(double X, double Y)>? outside = null;
        if (shape.Fill is not null || shape.FillGradient is not null || shape.FillPattern is not null || shape.FillImage is not null)
        {
            var cuts = new List<List<(double X, double Y)>>();
            if (shape.Paths is { } filledPaths)
                foreach (var path in filledPaths.Where(p => p.Fill && p.Points.Count >= 3 && (p.Closed || shape.Geometry == ShapeGeometry.Custom)))
                    cuts.AddRange(AllRings(path).Select(r => r.Select(q => (X: x + q.X * w, Y: y + q.Y * h)).ToList()));
            else if (shape.Geometry != ShapeGeometry.Line) cuts.Add(Outline(shape, w, h).Select(p => (X: x + p.X, Y: y + p.Y)).ToList());
            if (cuts.Count > 0)
            {
                double m = 2 * glow.Radius + 20;
                outside = [(x - m, y - m), (x + w + m, y - m), (x + w + m, y + h + m), (x - m, y + h + m)];
                foreach (var cut in cuts) { outside.Add((double.NaN, double.NaN)); outside.AddRange(cut); }
            }
        }
        if (flipped) items.Add(new PushItem(null, 0, cx, cy, shape.FlipH, shape.FlipV));
        for (int k = Layers; k >= 1; k--)
        {
            items.Add(new PushItem(null, Opacity: layerOpacity) { ClipOutline = outside });
            foreach (var (points, closed) in outlines)
            {
                if (closed && outside is not null) EmitMiteredStroke(points, 2 * glow.Radius * k / Layers, glow.Color, items);
                else EmitStroke(points, closed, 2 * glow.Radius * k / Layers, glow.Color, LineStyle.Solid, default, default, items);
            }
            items.Add(new PopItem());
        }
        if (flipped) items.Add(new PopItem());
    }

    /// <summary>
    /// A shape with soft edges: its fill drawn as copies of the outline moved inwards step by step (a real inset of the polygon, which
    /// follows notches and corners; not a scaled copy), each translucent enough that the opacity rises evenly from nothing at the outline to
    /// full one radius inside it. The outline stroke fades with it, so it is left out. The fill keeps its place in the frame and is cut at each
    /// inset outline.
    /// </summary>
    private static void EmitSoftEdged(SheetShape shape, double x, double y, double w, double h, List<LayoutItem> items)
    {
        const int Steps = 6;
        var plain = shape with { LineColor = null, SoftEdge = 0, Glow = null, Shadow = null };
        var outlines = new List<List<(double X, double Y)>>();
        if (shape.Paths is { } paths)
            outlines.AddRange(paths.Where(p => p.Fill && p.Points.Count >= 3 && (p.Closed || shape.Geometry == ShapeGeometry.Custom))
                .Select(p => p.Points.Select(q => (X: x + q.X * w, Y: y + q.Y * h)).ToList()));
        else outlines.Add(Outline(shape, w, h).Select(p => (X: x + p.X, Y: y + p.Y)).ToList());
        double radius = Math.Min(shape.SoftEdge, Math.Min(w, h) / 2 - 0.5);
        for (int j = 1; j <= Steps; j++)
        {
            double inset = radius * (j - 1) / Steps;
            var insets = outlines.Select(o => inset == 0 ? o : InsetPolygon(o, inset)).ToList();
            if (insets.Any(o => o is null)) break; // a notch or a thin part has closed up: nothing further inside
            items.Add(new PushItem(null, Opacity: 1.0 / (Steps - j + 1)));
            foreach (var polygon in insets) EmitFill(plain, polygon!, x, y, w, h, false, items, clip: true);
            items.Add(new PopItem());
        }
    }

    /// <summary>
    /// The polygon moved <paramref name="distance"/> inwards: every edge is moved along its inward normal and neighbouring edges are joined
    /// at their intersection (a mitre, limited at very sharp corners), so a reflex corner moves out of the way and a convex one in. Null when
    /// an edge would turn round (a feature narrower than twice the distance) or the polygon vanishes.
    /// </summary>
    internal static List<(double X, double Y)>? InsetPolygon(IReadOnlyList<(double X, double Y)> polygon, double distance)
    {
        var p = new List<(double X, double Y)>();
        foreach (var q in polygon)
            if (p.Count == 0 || Math.Abs(q.X - p[^1].X) > 1e-9 || Math.Abs(q.Y - p[^1].Y) > 1e-9) p.Add(q);
        if (p.Count > 1 && Math.Abs(p[0].X - p[^1].X) < 1e-9 && Math.Abs(p[0].Y - p[^1].Y) < 1e-9) p.RemoveAt(p.Count - 1);
        int n = p.Count;
        if (n < 3) return null;
        double area = 0;
        for (int i = 0; i < n; i++) area += p[i].X * p[(i + 1) % n].Y - p[(i + 1) % n].X * p[i].Y;
        if (Math.Abs(area) < 1e-9) return null;
        double side = area > 0 ? 1 : -1; // the interior lies to the left of an edge when the area is positive
        var normals = new (double X, double Y)[n];
        for (int i = 0; i < n; i++)
        {
            var (a, b) = (p[i], p[(i + 1) % n]);
            double dx = b.X - a.X, dy = b.Y - a.Y, length = Math.Sqrt(dx * dx + dy * dy);
            normals[i] = (-dy / length * side, dx / length * side);
        }
        var result = new List<(double X, double Y)>(n);
        for (int i = 0; i < n; i++)
        {
            var (n1, n2) = (normals[(i + n - 1) % n], normals[i]);
            double scale = distance / Math.Max(1 + n1.X * n2.X + n1.Y * n2.Y, 0.2);
            result.Add((p[i].X + (n1.X + n2.X) * scale, p[i].Y + (n1.Y + n2.Y) * scale));
        }
        double after = 0;
        for (int i = 0; i < n; i++)
        {
            var (a, b) = (result[i], result[(i + 1) % n]);
            after += a.X * b.Y - b.X * a.Y;
            var (oa, ob) = (p[i], p[(i + 1) % n]);
            if ((b.X - a.X) * (ob.X - oa.X) + (b.Y - a.Y) * (ob.Y - oa.Y) <= 0) return null;
        }
        return after * area > 0 ? result : null;
    }

    private static List<(double X, double Y)> Outline(SheetShape shape, double w, double h)
    {
        double m = Math.Min(w, h);
        switch (shape.Geometry)
        {
            case ShapeGeometry.RoundRectangle:
            {
                double r = Math.Clamp(m * shape.CornerRadius, 0, m / 2);
                var points = new List<(double, double)>();
                (double X, double Y, double Start)[] corners = [(w - r, r, -90), (w - r, h - r, 0), (r, h - r, 90), (r, r, 180)];
                foreach (var (ox, oy, start) in corners)
                    for (int k = 0; k <= 6; k++)
                    {
                        double angle = (start + k * 15) * Math.PI / 180;
                        points.Add((ox + r * Math.Cos(angle), oy + r * Math.Sin(angle)));
                    }
                return points;
            }
            case ShapeGeometry.Ellipse:
            {
                var points = new List<(double, double)>();
                for (int k = 0; k < 72; k++)
                {
                    double angle = k * 5 * Math.PI / 180;
                    points.Add((w / 2 + w / 2 * Math.Cos(angle), h / 2 + h / 2 * Math.Sin(angle)));
                }
                return points;
            }
            case ShapeGeometry.Triangle: return [(w / 2, 0), (w, h), (0, h)];
            case ShapeGeometry.RightTriangle: return [(0, 0), (0, h), (w, h)];
            case ShapeGeometry.Diamond: return [(w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2)];
            case ShapeGeometry.Parallelogram:
            {
                double o = Math.Clamp(m * (shape.Adjust1 ?? 0.25), 0, w / 2);
                return [(o, 0), (w, 0), (w - o, h), (0, h)];
            }
            case ShapeGeometry.Trapezoid:
            {
                double o = Math.Clamp(m * (shape.Adjust1 ?? 0.25), 0, w / 2);
                return [(o, 0), (w - o, 0), (w, h), (0, h)];
            }
            case ShapeGeometry.Hexagon:
            {
                double o = Math.Clamp(m * (shape.Adjust1 ?? 0.25), 0, w / 2);
                return [(o, 0), (w - o, 0), (w, h / 2), (w - o, h), (o, h), (0, h / 2)];
            }
            case ShapeGeometry.Pentagon:
                return [(w / 2, 0), (w, h * 0.382), (w * 0.809, h), (w * 0.191, h), (0, h * 0.382)];
            case ShapeGeometry.Octagon:
            {
                double a = Math.Clamp(m * (shape.Adjust1 ?? 0.29289), 0, m / 2);
                return [(a, 0), (w - a, 0), (w, a), (w, h - a), (w - a, h), (a, h), (0, h - a), (0, a)];
            }
            case ShapeGeometry.Plus:
            {
                double a = Math.Clamp(m * (shape.Adjust1 ?? 0.25), 0, m / 2);
                return [(a, 0), (w - a, 0), (w - a, a), (w, a), (w, h - a), (w - a, h - a), (w - a, h), (a, h), (a, h - a), (0, h - a), (0, a), (a, a)];
            }
            case ShapeGeometry.Chevron:
            {
                double a = Math.Clamp(m * (shape.Adjust1 ?? 0.5), 0, w);
                return [(0, 0), (w - a, 0), (w, h / 2), (w - a, h), (0, h), (a, h / 2)];
            }
            case ShapeGeometry.HomePlate:
            {
                double a = Math.Clamp(m * (shape.Adjust1 ?? 0.5), 0, w);
                return [(0, 0), (w - a, 0), (w, h / 2), (w - a, h), (0, h)];
            }
            case ShapeGeometry.Star5:
            {
                // Five points on the unit circle with the notches between them at 0.382 of its radius (the regular star), stretched to the frame.
                var points = new List<(double X, double Y)>();
                double halfWidth = Math.Cos(18 * Math.PI / 180), depth = 1 + Math.Cos(36 * Math.PI / 180); // the points' spread across and down
                for (int k = 0; k < 10; k++)
                {
                    double angle = (-90 + 36 * k) * Math.PI / 180, radius = k % 2 == 0 ? 1 : Math.Clamp(shape.Adjust1 ?? 0.19098, 0, 0.5) * 2;
                    points.Add(((radius * Math.Cos(angle) + halfWidth) / (2 * halfWidth) * w, (radius * Math.Sin(angle) + 1) / depth * h));
                }
                return points;
            }
            case ShapeGeometry.RightArrow or ShapeGeometry.LeftArrow:
            {
                double head = Math.Min(m * (shape.Adjust2 ?? 0.5), w), half = Math.Clamp(shape.Adjust1 ?? 0.5, 0, 1) / 2;
                var points = new List<(double X, double Y)>
                {
                    (0, h * (0.5 - half)), (w - head, h * (0.5 - half)), (w - head, 0), (w, h / 2), (w - head, h), (w - head, h * (0.5 + half)), (0, h * (0.5 + half)),
                };
                return shape.Geometry == ShapeGeometry.RightArrow ? points : points.Select(p => (w - p.X, p.Y)).ToList();
            }
            case ShapeGeometry.UpArrow or ShapeGeometry.DownArrow:
            {
                double head = Math.Min(m * (shape.Adjust2 ?? 0.5), h), half = Math.Clamp(shape.Adjust1 ?? 0.5, 0, 1) / 2;
                var points = new List<(double X, double Y)>
                {
                    (w * (0.5 - half), h), (w * (0.5 - half), head), (0, head), (w / 2, 0), (w, head), (w * (0.5 + half), head), (w * (0.5 + half), h),
                };
                return shape.Geometry == ShapeGeometry.UpArrow ? points : points.Select(p => (p.X, h - p.Y)).ToList();
            }
            default: return [(0, 0), (w, 0), (w, h), (0, h)];
        }
    }

    internal static void EmitOutline(SheetShape shape, double x, double y, double w, double h, List<LayoutItem> items, bool round = false)
    {
        var dash = shape.LineStyle switch { StrokeStyle.Dotted => LineStyle.Dotted, StrokeStyle.Dashed => LineStyle.Dashed, _ => LineStyle.Solid };
        double strokeWidth = Math.Max(shape.LineWidth, 0.25);
        if (shape.Paths is { } paths)
        {
            foreach (var path in paths)
            {
                var points = path.Points.Select(p => (X: x + p.X * w, Y: y + p.Y * h)).ToList();
                if (points.Count < 2) continue;
                if (path.Fill && points.Count >= 3 && (path.Closed || shape.Geometry == ShapeGeometry.Custom))
                {
                    // Rings of the same path are one fill with holes: the outlines are joined with a separator (NaN) that the renderer fills even-odd.
                    var filled = points;
                    if (path.Rings is { Count: > 0 } more)
                    {
                        filled = new List<(double X, double Y)>(points);
                        foreach (var ring in more) { filled.Add((double.NaN, double.NaN)); filled.AddRange(ring.Select(p => (X: x + p.X * w, Y: y + p.Y * h))); }
                    }
                    EmitFill(shape, filled, x, y, w, h, false, items);
                }
                if (shape.LineColor is not { } color || shape.LineWidth <= 0 || !path.Stroke) continue;
                EmitStroke(points, path.Closed, strokeWidth, color, dash, path.Closed ? default : shape.HeadEnd, path.Closed ? default : shape.TailEnd, items, round);
                foreach (var ring in path.Rings ?? [])
                    EmitStroke(ring.Select(p => (X: x + p.X * w, Y: y + p.Y * h)).ToList(), true, strokeWidth, color, dash, default, default, items, round);
            }
            return;
        }
        if (shape.Geometry == ShapeGeometry.Line)
        {
            if (shape.LineColor is { } lineColor)
                EmitStroke([(x, y), (x + w, y + h)], false, strokeWidth, lineColor, dash, shape.HeadEnd, shape.TailEnd, items);
            return;
        }
        var outline = Outline(shape, w, h).Select(p => (X: x + p.X, Y: y + p.Y)).ToList();
        EmitFill(shape, outline, x, y, w, h, shape.Geometry == ShapeGeometry.Ellipse, items);
        if (shape.LineColor is { } color2 && shape.LineWidth > 0)
            EmitStroke(outline, true, shape.LineWidth, color2, dash, default, default, items, round);
    }

    /// <summary>Fills an outline: with its gradient, as an ellipse when it is one, else as a polygon.</summary>
    private static void EmitFill(SheetShape shape, List<(double X, double Y)> points, double x, double y, double w, double h, bool ellipse, List<LayoutItem> items, bool clip = false)
    {
        if (shape.FillGradient is { } gradient && gradient.Stops.Count >= 2)
        {
            bool box = shape.Geometry == ShapeGeometry.Rectangle && !clip;
            items.Add(new GradientItem(x, y, w, h, gradient.Degree, gradient.Stops)
            {
                Clip = box ? null : points,
                Radial = gradient.Kind == GradientKind.Path,
                Rectangular = gradient.Kind == GradientKind.Path && gradient.Rectangular,
                FocusX = (gradient.Left + gradient.Right) / 2, FocusY = (gradient.Top + gradient.Bottom) / 2,
            });
        }
        else if (shape.FillPattern is { } pattern)
            EmitPattern(pattern, points, x, y, w, h, ellipse, items);
        else if (shape.FillImage is { } picture)
        {
            if (shape.FillImageAlpha < 1) items.Add(new PushItem(null, Opacity: shape.FillImageAlpha));
            bool cropped = shape.FillCropLeft != 0 || shape.FillCropTop != 0 || shape.FillCropRight != 0 || shape.FillCropBottom != 0;
            if (shape.FillTile is not { } tile || !EmitTiles(picture, tile, points, x, y, w, h, items))
            {
                // A cropped picture is stretched so that its uncut part fills the frame, then cut at the outline.
                double imageW = w / (1 - shape.FillCropLeft - shape.FillCropRight), imageH = h / (1 - shape.FillCropTop - shape.FillCropBottom);
                items.Add(new ImageItem(x - shape.FillCropLeft * imageW, y - shape.FillCropTop * imageH, imageW, imageH, picture)
                    { Clip = shape.Geometry == ShapeGeometry.Rectangle && !clip && !cropped ? null : points });
            }
            if (shape.FillImageAlpha < 1) items.Add(new PopItem());
        }
        else if (shape.Fill is { } fill)
        {
            if (ellipse) items.Add(new EllipseItem(x, y, w, h, fill));
            else items.Add(new PolygonItem(points, fill));
        }
    }

    /// <summary>
    /// A picture fill repeated in tiles from the corner or edge the tile's alignment names, each clipped to the outline. False (nothing drawn)
    /// when the tiles would be too many to be worth drawing, so that the picture is stretched instead.
    /// </summary>
    private static bool EmitTiles(ImageData picture, ShapeTile tile, List<(double X, double Y)> outline, double x, double y, double w, double h, List<LayoutItem> items)
    {
        string align = tile.Alignment;
        double originX = align.EndsWith('r') ? x + w - tile.Width : align is "t" or "ctr" or "b" ? x + (w - tile.Width) / 2 : x;
        double originY = align.StartsWith('b') ? y + h - tile.Height : align is "l" or "ctr" or "r" ? y + (h - tile.Height) / 2 : y;
        originX += tile.OffsetX;
        originY += tile.OffsetY;
        int firstColumn = (int)Math.Floor((x - originX) / tile.Width), lastColumn = (int)Math.Ceiling((x + w - originX) / tile.Width) - 1;
        int firstRow = (int)Math.Floor((y - originY) / tile.Height), lastRow = (int)Math.Ceiling((y + h - originY) / tile.Height) - 1;
        if ((long)(lastColumn - firstColumn + 1) * (lastRow - firstRow + 1) > 2500) return false;
        for (int row = firstRow; row <= lastRow; row++)
            for (int column = firstColumn; column <= lastColumn; column++)
            {
                double tileX = originX + column * tile.Width, tileY = originY + row * tile.Height;
                // A mirrored fill flips every other tile (counted from the one at the origin) across x, y or both.
                bool flipH = tile.Flip is "x" or "xy" && ((column % 2) + 2) % 2 == 1, flipV = tile.Flip is "y" or "xy" && ((row % 2) + 2) % 2 == 1;
                if (!flipH && !flipV) { items.Add(new ImageItem(tileX, tileY, tile.Width, tile.Height, picture) { Clip = outline }); continue; }
                // The picture is mirrored about its tile's center; the clip is given mirrored too, so that it comes back to the outline.
                double cx = tileX + tile.Width / 2, cy = tileY + tile.Height / 2;
                var clip = outline.Select(p => (flipH ? 2 * cx - p.X : p.X, flipV ? 2 * cy - p.Y : p.Y)).ToList();
                items.Add(new PushItem(null, 0, cx, cy, flipH, flipV));
                items.Add(new ImageItem(tileX, tileY, tile.Width, tile.Height, picture) { Clip = clip });
                items.Add(new PopItem());
            }
        return true;
    }

    /// <summary>
    /// A pattern fill: the background, then the hatch lines of the pattern cut at the outline (anchored at the shape's top-left corner), or
    /// for tint patterns the colors blended by their coverage.
    /// </summary>
    private static void EmitPattern(ShapePattern pattern, List<(double X, double Y)> outline, double x, double y, double w, double h, bool ellipse, List<LayoutItem> items)
    {
        var back = pattern.Kind == HatchKind.Tint ? pattern.Background.Blend(pattern.Foreground, pattern.Coverage) : pattern.Background;
        if (ellipse) items.Add(new EllipseItem(x, y, w, h, back));
        else items.Add(new PolygonItem(outline, back));
        double[] angles = pattern.Kind switch
        {
            HatchKind.Horizontal => [0], HatchKind.Vertical => [90], HatchKind.UpDiagonal => [-45], HatchKind.DownDiagonal => [45],
            HatchKind.Cross => [0, 90], HatchKind.DiagonalCross => [-45, 45], _ => [],
        };
        // The point after each one on its own ring (the rings of a shape with holes are separated by NaN points).
        var follows = new int[outline.Count];
        for (int i = 0, ringStart = 0; i < outline.Count; i++)
        {
            if (double.IsNaN(outline[i].X)) { ringStart = i + 1; continue; }
            follows[i] = i + 1 < outline.Count && !double.IsNaN(outline[i + 1].X) ? i + 1 : ringStart;
        }
        foreach (double degrees in angles)
        {
            double radians = degrees * Math.PI / 180, dx = Math.Cos(radians), dy = Math.Sin(radians), nx = -dy, ny = dx; // direction and normal
            var solid = outline.Where(p => !double.IsNaN(p.X)).ToList();
            double lo = solid.Min(p => p.X * nx + p.Y * ny), hi = solid.Max(p => p.X * nx + p.Y * ny);
            double spacing = Math.Max(pattern.Spacing, (hi - lo) / 400), origin = x * nx + y * ny;
            for (double t = origin + Math.Ceiling((lo - origin) / spacing) * spacing; t <= hi; t += spacing)
            {
                var crossings = new List<double>();
                double probe = t + 1e-6; // keeps a line through a vertex from being counted twice
                for (int i = 0; i < outline.Count; i++)
                {
                    if (double.IsNaN(outline[i].X)) continue;
                    var (a, b) = (outline[i], outline[follows[i]]);
                    double ta = a.X * nx + a.Y * ny, tb = b.X * nx + b.Y * ny;
                    if ((ta - probe) * (tb - probe) >= 0) continue;
                    double u = (probe - ta) / (tb - ta);
                    crossings.Add((a.X + (b.X - a.X) * u) * dx + (a.Y + (b.Y - a.Y) * u) * dy);
                }
                crossings.Sort();
                for (int k = 0; k + 1 < crossings.Count; k += 2)
                    items.Add(new LineItem(nx * t + dx * crossings[k], ny * t + dy * crossings[k], nx * t + dx * crossings[k + 1], ny * t + dy * crossings[k + 1], pattern.Weight, pattern.Foreground));
            }
        }
    }

    /// <summary>Strokes a polyline (closed when asked) and puts arrowheads on its open ends.</summary>
    private static void EmitStroke(List<(double X, double Y)> points, bool closed, double width, Color color, LineStyle dash, LineEnd head, LineEnd tail, List<LayoutItem> items, bool round = false)
    {
        points = new List<(double X, double Y)>(points);
        if (!closed && points.Count >= 2)
        {
            // The line stops short of a filled arrowhead so that its square end does not show beside the tip.
            if (head.Kind != LineEndKind.None) points[0] = ArrowHead(points[0], points[1], head, width, color, items);
            if (tail.Kind != LineEndKind.None) points[^1] = ArrowHead(points[^1], points[^2], tail, width, color, items);
        }
        int segments = closed ? points.Count : points.Count - 1;
        for (int i = 0; i < segments; i++)
        {
            var (a, b) = (points[i], points[(i + 1) % points.Count]);
            items.Add(new LineItem(a.X, a.Y, b.X, b.Y, width, color, dash, round));
        }
    }

    /// <summary>
    /// Draws an arrowhead at <paramref name="tip"/> pointing away from <paramref name="next"/> and returns where the line should end.
    /// </summary>
    private static (double X, double Y) ArrowHead((double X, double Y) tip, (double X, double Y) next, LineEnd end, double lineWidth, Color color, List<LayoutItem> items)
    {
        double dx = tip.X - next.X, dy = tip.Y - next.Y, length = Math.Sqrt(dx * dx + dy * dy);
        if (length < 1e-6) return tip;
        (dx, dy) = (dx / length, dy / length);
        double unit = Math.Max(lineWidth, 1), headWidth = end.Width * unit, headLength = Math.Min(end.Length * unit, length);
        double px = -dy, py = dx; // perpendicular
        (double X, double Y) At(double along, double across) => (tip.X - dx * along + px * across, tip.Y - dy * along + py * across);
        switch (end.Kind)
        {
            case LineEndKind.Triangle:
                items.Add(new PolygonItem([At(0, 0), At(headLength, headWidth / 2), At(headLength, -headWidth / 2)], color));
                return At(headLength * 0.9, 0);
            case LineEndKind.Stealth:
                items.Add(new PolygonItem([At(0, 0), At(headLength, headWidth / 2), At(headLength * 0.65, 0), At(headLength, -headWidth / 2)], color));
                return At(headLength * 0.65, 0);
            case LineEndKind.Arrow:
                items.Add(new LineItem(tip.X, tip.Y, At(headLength, headWidth / 2).X, At(headLength, headWidth / 2).Y, Math.Max(lineWidth, 0.5), color));
                items.Add(new LineItem(tip.X, tip.Y, At(headLength, -headWidth / 2).X, At(headLength, -headWidth / 2).Y, Math.Max(lineWidth, 0.5), color));
                return tip;
            case LineEndKind.Oval:
                items.Add(new EllipseItem(tip.X - headWidth / 2, tip.Y - headWidth / 2, headWidth, headWidth, color));
                return tip;
            case LineEndKind.Diamond:
                items.Add(new PolygonItem([At(-headLength / 2, 0), At(0, headWidth / 2), At(headLength / 2, 0), At(0, -headWidth / 2)], color));
                return tip;
            default: return tip;
        }
    }

    /// <summary>The text of a shape inside its insets, wrapped to the shape's width and placed by its vertical anchor.</summary>
    /// <summary>The height a shape of this width needs for its text: the lines, the paragraph spacing and the top and bottom insets.</summary>
    private double ShapeTextHeight(SheetShape shape, double width) =>
        ShapeTextBlocks(shape, width, out double total).Count == 0 ? 0 : total + shape.TextInsets.Top + shape.TextInsets.Bottom;

    /// <summary>The shape's paragraphs broken into lines for a text area as wide as the frame less the insets, and their total height.</summary>
    private List<(TextBlock Block, ShapeParagraph Paragraph)> ShapeTextBlocks(SheetShape shape, double width, out double total)
    {
        double areaWidth = Math.Max(width - shape.TextInsets.Left - shape.TextInsets.Right, 1);
        var blocks = new List<(TextBlock Block, ShapeParagraph Paragraph)>();
        foreach (var paragraph in shape.Paragraphs)
        {
            var text = string.Concat(paragraph.Runs.Select(r => r.Text));
            var font = paragraph.Runs.Count > 0 ? paragraph.Runs[0].Font : RunProperties.Default with { FontFamily = "Calibri", FontSize = paragraph.FontSize };
            var cell = new Cell
            {
                Text = text,
                Runs = paragraph.Runs.Count > 0 ? paragraph.Runs : null,
                Kind = CellValueKind.Text,
                Style = CellStyle.Default with { Wrap = true, HorizontalAlignment = shape.WrapText ? paragraph.Alignment : HorizontalAlignment.Left, Font = font },
            };
            // Wrapped lines start at the margin and the first line at the indent (before it for a hanging indent, where the bullet goes).
            double margin = Math.Clamp(paragraph.Margin ?? paragraph.Indent, 0, areaWidth - 1);
            double first = Math.Clamp(paragraph.Indent, 0, areaWidth - 1) - margin;
            blocks.Add((BuildBlock(cell, text, shape.WrapText ? areaWidth : 1e6, margin, first), paragraph));
        }
        total = 0;
        for (int b = 0; b < blocks.Count; b++)
        {
            var (block, paragraph) = blocks[b];
            total += block.Metrics.Sum(m => Spaced(paragraph, m.Pitch));
            total += paragraph.SpaceBefore;
            if (b < blocks.Count - 1) total += paragraph.SpaceAfter;
        }
        // On slides the text ends at the last baseline plus the single-spaced room below it, not at the bottom of the last line's spacing.
        if (_slideText && blocks.Count > 0 && blocks[^1].Block.Metrics.Count > 0)
        {
            var (block, paragraph) = blocks[^1];
            var (pitch, ascent, descent) = block.Metrics[^1];
            double spaced = Spaced(paragraph, pitch);
            total -= spaced - (Baseline(spaced, pitch, ascent, descent) + pitch - SingleBaseline(pitch, ascent, descent));
        }
        return blocks;
    }

    /// <summary>
    /// Where a line's baseline goes below its top. Sheets put extra line spacing above the text (tighter spacing pulls it up) and center the
    /// font's height in single spacing. Slides follow PowerPoint 2021: single spacing puts 80% of what it leaves beyond the font's height
    /// above the text (Calibri, Arial, Times, Cambria); any other spacing, in percent or points, puts the baseline three quarters down the
    /// line, whatever the font, though below single spacing never higher than its single-spaced distance from the line's bottom.
    /// </summary>
    private double Baseline(double spaced, double pitch, double ascent, double descent)
    {
        if (!_slideText) return spaced - pitch + (pitch - (ascent + descent)) / 2 + ascent;
        double single = SingleBaseline(pitch, ascent, descent);
        if (Math.Abs(spaced - pitch) < 0.01) return single;
        return spaced > pitch ? 0.75 * spaced : Math.Max(0.75 * spaced, spaced - (pitch - single));
    }

    private static double SingleBaseline(double pitch, double ascent, double descent) => (pitch - (ascent + descent)) * 0.8 + ascent;

    private static double Spaced(ShapeParagraph paragraph, double pitch) => paragraph.LinePitch ?? pitch * paragraph.LineSpacing;

    private void EmitShapeText(SheetShape shape, double x, double y, double width, double height, List<LayoutItem> items)
    {
        if (shape.TextRotation != 0)
        {
            // Vertical text: the text area (the frame less the insets) turned on its side, laid out there and turned back about its center.
            var insets = shape.TextInsets;
            double areaW = Math.Max(width - insets.Left - insets.Right, 1), areaH = Math.Max(height - insets.Top - insets.Bottom, 1);
            double cx = x + insets.Left + areaW / 2, cy = y + insets.Top + areaH / 2;
            items.Add(new PushItem(null, shape.TextRotation, cx, cy));
            EmitShapeText(shape with { TextRotation = 0, TextInsets = new Thickness(0, 0, 0, 0) }, cx - areaH / 2, cy - areaW / 2, areaH, areaW, items);
            items.Add(new PopItem());
            return;
        }
        double left = x + shape.TextInsets.Left, right = x + width - shape.TextInsets.Right;
        double top = y + shape.TextInsets.Top, bottom = y + height - shape.TextInsets.Bottom;
        var blocks = ShapeTextBlocks(shape, width, out double total);
        double lineTop = shape.TextAnchor switch
        {
            ShapeTextAnchor.Middle => (top + bottom) / 2 - total / 2,
            ShapeTextAnchor.Bottom => bottom - total,
            _ => top,
        };
        for (int b = 0; b < blocks.Count; b++)
        {
            var (block, paragraph) = blocks[b];
            lineTop += paragraph.SpaceBefore;
            for (int i = 0; i < block.Lines.Count; i++)
            {
                var (pitch, ascent, descent) = block.Metrics[i];
                double spaced = Spaced(paragraph, pitch);
                var line = block.Lines[i];
                if (line.Atoms.Count > 0)
                {
                    double x0 = left;
                    if (!shape.WrapText)
                    {
                        // Line positions include the indent; the unwrapped line is aligned by its text alone.
                        double w = LineWidth(line), start = line.Atoms[0].X;
                        x0 = paragraph.Alignment switch { HorizontalAlignment.Right => right - w, HorizontalAlignment.Center => (left + start + right) / 2 - (w - start) / 2 - start, _ => left };
                    }
                    EmitLine(line, x0, lineTop + Baseline(spaced, pitch, ascent, descent), x - 1e6, x + 1e6, items);
                    ParagraphLayouter.AddLinks(line, x0, lineTop, lineTop + spaced, items);
                }
                lineTop += spaced;
            }
            if (b < blocks.Count - 1) lineTop += paragraph.SpaceAfter;
        }
    }
}
