using DotOffice.Fonts;

namespace DotOffice;

/// <summary>
/// Fonts supplied by the application, for <see cref="ConvertOptions.Fonts"/>: consulted before installed fonts, and the
/// only fonts used when <see cref="ConvertOptions.UseSystemFonts"/> is false. Fill it once and share it; it is thread-safe.
/// TrueType (.ttf, .ttc) and OpenType CFF (.otf) fonts are supported.
/// </summary>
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

    /// <summary>Adds a font from the bytes of a font file; every face of a collection (.ttc).</summary>
    /// <returns>This collection.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="fontData"/> is null.</exception>
    /// <exception cref="InvalidDataException">The data is not a supported font, or it is damaged.</exception>
    public FontCollection Add(byte[] fontData)
    {
        ArgumentNullException.ThrowIfNull(fontData);
        foreach (var face in LoadFaces(fontData)) Add(face);
        return this;
    }

    /// <summary>Adds the font file at <paramref name="path"/>; every face of a collection (.ttc).</summary>
    /// <returns>This collection.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="IOException">The file cannot be read.</exception>
    /// <exception cref="InvalidDataException">The file is not a supported font, or it is damaged.</exception>
    public FontCollection AddFile(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        return Add(File.ReadAllBytes(path));
    }

    /// <summary>Adds every .ttf, .ttc and .otf font in a directory and its subdirectories (.otf files after the others), skipping files that cannot be read.</summary>
    /// <returns>This collection.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    public FontCollection AddDirectory(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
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

    private static List<TrueTypeFont> LoadFaces(byte[] data)
    {
        try
        {
            // A collection starts with 'ttcf' and the number of faces at offset 8.
            int count = data.Length >= 12 && data[0] == 't' && data[1] == 't' && data[2] == 'c' && data[3] == 'f'
                ? (int)Math.Min(System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(8)), 64u)
                : 1;
            var faces = new List<TrueTypeFont>(count);
            for (int i = 0; i < count; i++) faces.Add(TrueTypeFont.Load(data, i));
            return faces;
        }
        catch (Exception e) when (e is ArgumentException or IndexOutOfRangeException or OverflowException or NotSupportedException)
        {
            throw new InvalidDataException("The font is damaged or not supported.", e);
        }
    }
}
