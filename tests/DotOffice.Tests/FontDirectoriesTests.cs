using DotOffice.Fonts;

namespace DotOffice.Tests;

public class FontDirectoriesTests
{
    [Fact]
    public void TrueType_files_of_every_directory_come_before_otf_files_each_sorted_ordinally()
    {
        var root = Directory.CreateTempSubdirectory("dotoffice-fonts-");
        try
        {
            var a = Directory.CreateDirectory(Path.Combine(root.FullName, "a")).FullName;
            var b = Directory.CreateDirectory(Path.Combine(root.FullName, "b")).FullName;
            Directory.CreateDirectory(Path.Combine(a, "sub"));
            foreach (var f in new[] { "a/Z.otf", "a/b.TTF", "a/a.ttc", "a/sub/c.ttf", "a/x.woff", "b/A.otf", "b/m.ttf" })
                File.WriteAllBytes(Path.Combine(root.FullName, f), []);

            var files = FontDirectories.EnumerateFontFiles([a, b, Path.Combine(root.FullName, "missing")])
                .Select(f => Path.GetRelativePath(root.FullName, f).Replace('\\', '/'));

            Assert.Equal(["a/a.ttc", "a/b.TTF", "a/sub/c.ttf", "b/m.ttf", "a/Z.otf", "b/A.otf"], files);
        }
        finally { root.Delete(recursive: true); }
    }

    [Fact]
    public void An_installed_otf_font_is_found_by_family()
    {
        var file = new[] { "/usr/share/fonts/noto-cjk", "/usr/share/fonts/opentype/noto" }
            .Where(Directory.Exists).SelectMany(d => Directory.EnumerateFiles(d, "*.otf")).FirstOrDefault();
        if (file is null || FontFaceInfo.TryRead(file) is not { } info) return; // no CFF font installed

        var font = new FontCollection().AddDirectory(Path.GetDirectoryName(file)!).FindFont(info.FamilyName, false, false);
        Assert.NotNull(font);
        Assert.True(font.IsCff);
    }
}
