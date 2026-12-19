using System.Globalization;
using System.Xml.Linq;
using DotOffice.Core;

namespace DotOffice.Docx;

/// <summary>DrawingML colors (srgbClr, schemeClr, sysClr, prstClr and their modifiers) in a Word document's theme.</summary>
internal static class DrawingColors
{
    private static readonly Dictionary<string, Color> OfficeColors = new()
    {
        ["dk1"] = new(0, 0, 0), ["lt1"] = new(255, 255, 255), ["dk2"] = new(0x44, 0x54, 0x6A), ["lt2"] = new(0xE7, 0xE6, 0xE6),
        ["accent1"] = new(0x44, 0x72, 0xC4), ["accent2"] = new(0xED, 0x7D, 0x31), ["accent3"] = new(0xA5, 0xA5, 0xA5),
        ["accent4"] = new(0xFF, 0xC0, 0x00), ["accent5"] = new(0x5B, 0x9B, 0xD5), ["accent6"] = new(0x70, 0xAD, 0x47),
        ["hlink"] = new(0x05, 0x63, 0xC1), ["folHlink"] = new(0x95, 0x4F, 0x72),
    };

    /// <summary>The color of the first color element under <paramref name="holder"/> (or of <paramref name="holder"/> itself), with its modifiers applied.</summary>
    public static Color? Resolve(XElement? holder, Theme? theme)
    {
        if (holder is null) return null;
        var element = holder.Name.LocalName is "srgbClr" or "schemeClr" or "sysClr" or "prstClr"
            ? holder
            : holder.Elements().FirstOrDefault(e => e.Name.LocalName is "srgbClr" or "schemeClr" or "sysClr" or "prstClr");
        if (element is null) return null;
        string? val = Attr(element, "val");
        Color? color = element.Name.LocalName switch
        {
            "srgbClr" => Color.TryParseHex(val),
            "sysClr" => Color.TryParseHex(Attr(element, "lastClr")) ?? (val == "window" ? Color.White : Color.Black),
            "prstClr" => val switch
            {
                "black" => Color.Black, "white" => Color.White, "red" => new Color(255, 0, 0), "green" => new Color(0, 128, 0),
                "blue" => new Color(0, 0, 255), "yellow" => new Color(255, 255, 0), "gray" or "grey" => new Color(128, 128, 128), _ => null,
            },
            _ => SchemeColor(val, theme),
        };
        if (color is not { } c) return null;
        foreach (var modifier in element.Elements())
        {
            double v = double.TryParse(Attr(modifier, "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? n / 100_000.0 : 0;
            switch (modifier.Name.LocalName)
            {
                case "lumMod": c = c.WithHsl((h, s, l) => (h, s, l * v)); break;
                case "lumOff": c = c.WithHsl((h, s, l) => (h, s, l + v)); break;
                case "satMod": c = c.WithHsl((h, s, l) => (h, s * v, l)); break;
                case "tint": c = c.Blend(Color.White, 1 - v); break;
                case "shade": c = c.Blend(Color.Black, 1 - v); break;
            }
        }
        return c;
    }

    private static Color? SchemeColor(string? name, Theme? theme)
    {
        string? key = name switch { "bg1" => "lt1", "tx1" => "dk1", "bg2" => "lt2", "tx2" => "dk2", _ => name };
        if (key is null) return null;
        if (theme?.Colors.TryGetValue(key, out var themed) == true) return themed;
        return OfficeColors.TryGetValue(key, out var office) ? office : null;
    }

    // DrawingML attributes are unqualified; the Word 2010 copies (w14:srgbClr w14:val) are qualified.
    private static string? Attr(XElement element, string name) =>
        (string?)element.Attribute(name) ?? (string?)element.Attributes().FirstOrDefault(a => a.Name.LocalName == name);
}
