using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using DotOffice.Converter;
using DotOffice.Layout;

namespace DotOffice.Tests.Corpus;

/// <summary>
/// Lays out every file in Corpus/Files and compares the result with Corpus/Snapshots/&lt;file&gt;.txt: page sizes,
/// the position, size, font and text of each text run, and how many items of each other kind a page has.
/// Only the fonts in Assets are used, so the result does not depend on the machine.
/// Set DOTOFFICE_UPDATE_SNAPSHOTS=1 to rewrite the snapshots after an intended change, then review the diff.
/// </summary>
public class CorpusSnapshotTests
{
    private static readonly Lazy<FontCollection> Fonts = new(() => new FontCollection().AddDirectory(System.IO.Path.Combine(AppContext.BaseDirectory, "Assets")));

    public static TheoryData<string> Files()
    {
        var data = new TheoryData<string>();
        foreach (var file in Directory.EnumerateFiles(System.IO.Path.Combine(AppContext.BaseDirectory, "Corpus", "Files")).Order(StringComparer.Ordinal))
            data.Add(System.IO.Path.GetFileName(file));
        return data;
    }

    [Theory]
    [MemberData(nameof(Files))]
    public void Layout_matches_the_snapshot(string name)
    {
        var actual = Snapshot(name);
        var path = SnapshotPath(name);

        if (Environment.GetEnvironmentVariable("DOTOFFICE_UPDATE_SNAPSHOTS") == "1")
        {
            File.WriteAllText(path, actual);
            return;
        }

        Assert.True(File.Exists(path), $"No snapshot for {name}; run the tests with DOTOFFICE_UPDATE_SNAPSHOTS=1.");
        var expected = File.ReadAllText(path).ReplaceLineEndings("\n");
        if (expected == actual) return;

        var e = expected.Split('\n');
        var a = actual.Split('\n');
        int line = 0;
        while (line < e.Length && line < a.Length && e[line] == a[line]) line++;
        Assert.Fail($"{name} differs from its snapshot at line {line + 1}:\n  expected: {(line < e.Length ? e[line] : "<end>")}\n  actual:   {(line < a.Length ? a[line] : "<end>")}\n" +
                    "If the change is intended, rerun with DOTOFFICE_UPDATE_SNAPSHOTS=1 and commit the snapshots.");
    }

    internal static string Snapshot(string name)
    {
        var file = System.IO.Path.Combine(AppContext.BaseDirectory, "Corpus", "Files", name);
        using var input = File.OpenRead(file);
        var layout = DocumentConverter.Layout(input, DocumentConverter.FormatFromPath(file),
            new ConvertOptions { Fonts = Fonts.Value, UseSystemFonts = false });

        var sb = new StringBuilder();
        sb.Append("pages ").Append(layout.Pages.Count).Append('\n');
        for (int p = 0; p < layout.Pages.Count; p++)
        {
            var page = layout.Pages[p];
            sb.Append('\n').Append("page ").Append(p + 1).Append(' ').Append(N(page.Width)).Append('x').Append(N(page.Height)).Append('\n');
            var kinds = page.Items.Where(i => i is not TextItem).GroupBy(i => i.GetType().Name.Replace("Item", ""))
                .OrderBy(g => g.Key, StringComparer.Ordinal).Select(g => $"{g.Key}={g.Count()}");
            sb.Append("items ").AppendJoin(' ', kinds).Append('\n');
            foreach (var t in page.Items.OfType<TextItem>())
            {
                if (t.AsPaths) continue;
                sb.Append(N(t.X)).Append(' ').Append(N(t.Baseline)).Append(' ').Append(N(t.FontSize)).Append(' ')
                  .Append(t.Font.FamilyName).Append(t.SyntheticBold ? " +b" : "").Append(t.SyntheticItalic ? " +i" : "")
                  .Append(" |").Append(Escape(t.Text)).Append('\n');
            }
        }
        return sb.ToString();
    }

    private static string SnapshotPath(string name, [CallerFilePath] string source = "") =>
        System.IO.Path.Combine(System.IO.Path.GetDirectoryName(source)!, "Snapshots", name + ".txt");

    private static string N(double v) => Math.Round(v, 1).ToString("0.0", CultureInfo.InvariantCulture);

    private static string Escape(string s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (var c in s)
            sb.Append(c < ' ' || c == (char)0x2028 || c == (char)0x2029 ? $"\\u{(int)c:x4}" : c.ToString());
        return sb.ToString();
    }
}
