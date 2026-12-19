using DotOffice.Fonts;

namespace DotOffice;

/// <summary>A set of fonts supplied by the caller, consulted before installed fonts.</summary>
public sealed class FontCollection : IFontProvider
{
    private readonly Dictionary<string, List<TrueTypeFont>> _families = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> _order = [];

    /// <summary>The number of font faces in the collection.</summary>
    public int Count => _families.Values.Sum(f => f.Count);

    internal FontCollection Add(TrueTypeFont font)
    {
        lock (_families)
        {
            Register(font.FamilyName, font);
            if (!string.Equals(font.TypographicFamilyName, font.FamilyName, StringComparison.OrdinalIgnoreCase))
                Register(font.TypographicFamilyName, font);
        }
        return this;
    }

    /// <summary>Adds a TrueType or OpenType font (or every face of a collection) from its bytes.</summary>
    public FontCollection Add(byte[] fontData) => Add(TrueTypeFont.Load(fontData));

    /// <summary>Adds the font file at <paramref name="path"/>.</summary>
    public FontCollection AddFile(string path) => Add(TrueTypeFont.Load(path));

    /// <summary>Registers every supported .ttf font in a directory tree, skipping unreadable files.</summary>
    public FontCollection AddDirectory(string path)
    {
        foreach (var file in FontDirectories.EnumerateFontFiles([path]))
        {
            try { AddFile(file); }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or IOException
                                          or ArgumentOutOfRangeException or IndexOutOfRangeException) { }
        }
        return this;
    }

    TrueTypeFont? IFontProvider.FindFont(string family, bool bold, bool italic) => FindFont(family, bold, italic);

    IEnumerable<string> IFontProvider.GetFallbackFamilies() => GetFallbackFamilies();

    internal TrueTypeFont? FindFont(string family, bool bold, bool italic)
    {
        lock (_families)
            return _families.TryGetValue(family, out var faces)
                ? FaceMatcher.Best(faces, bold, italic, f => (f.WeightClass, 5, f.IsItalic))
                : null;
    }

    internal IEnumerable<string> GetFallbackFamilies()
    {
        lock (_families) return _order.ToArray();
    }

    private void Register(string family, TrueTypeFont font)
    {
        if (!_families.TryGetValue(family, out var list))
        {
            _families[family] = list = [];
            _order.Add(family);
        }
        if (!list.Contains(font)) list.Add(font);
    }
}
