using System.Diagnostics;
using System.IO.Compression;
using DotOffice.Converter;

namespace DotOffice.Tests.Corpus;

/// <summary>
/// Damages every corpus file in fixed, seeded ways (bit flips, overwritten bytes, truncation, repeated chunks,
/// inside a package part for zip formats) and checks the contract for bad input: the document converts, or
/// the converter throws <see cref="InvalidDataException"/> or <see cref="NotSupportedException"/>, quickly.
/// DOTOFFICE_FUZZ_ITERATIONS (default 20) sets the mutations per file; DOTOFFICE_FUZZ_SEED varies them.
/// </summary>
public class CorpusMutationTests
{
    private static readonly Lazy<FontCollection> Fonts = new(() => new FontCollection().AddDirectory(Path.Combine(AppContext.BaseDirectory, "Assets")));

    public static TheoryData<string> Files() => CorpusSnapshotTests.Files();

    [Theory]
    [MemberData(nameof(Files))]
    public void Damaged_input_is_converted_or_rejected_cleanly(string name)
    {
        var file = Path.Combine(AppContext.BaseDirectory, "Corpus", "Files", name);
        var data = File.ReadAllBytes(file);
        var format = DocumentConverter.FormatFromPath(file);
        int iterations = int.TryParse(Environment.GetEnvironmentVariable("DOTOFFICE_FUZZ_ITERATIONS"), out var n) ? n : 20;
        int seed = int.TryParse(Environment.GetEnvironmentVariable("DOTOFFICE_FUZZ_SEED"), out var s) ? s : 0;

        for (int i = 0; i < iterations; i++)
        {
            var random = new Random(HashCode.Combine(seed, StableHash(name), i));
            var input = Mutate(data, random);
            var watch = Stopwatch.StartNew();
            try
            {
                DocumentConverter.Layout(new MemoryStream(input), format, new ConvertOptions { Fonts = Fonts.Value, UseSystemFonts = false });
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { }
            catch (Exception e)
            {
                Assert.Fail($"{name}, mutation {i} (seed {seed}): {e.GetType().Name}: {e.Message}\n{e.StackTrace}");
            }
            Assert.True(watch.Elapsed < TimeSpan.FromSeconds(10), $"{name}, mutation {i} (seed {seed}) took {watch.Elapsed.TotalSeconds:0.0} s.");
        }
    }

    private static int StableHash(string s)
    {
        unchecked
        {
            int h = 17;
            foreach (var c in s) h = h * 31 + c;
            return h;
        }
    }

    internal static byte[] Mutate(byte[] data, Random random)
    {
        // Zip packages: usually damage one part, so the readers see broken XML or images rather than a broken zip.
        if (data.Length > 4 && data[0] == 'P' && data[1] == 'K' && random.Next(3) > 0)
        {
            using var source = new ZipArchive(new MemoryStream(data));
            var output = new MemoryStream();
            using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            {
                int damaged = random.Next(source.Entries.Count);
                for (int i = 0; i < source.Entries.Count; i++)
                {
                    var entry = source.Entries[i];
                    using var stream = entry.Open();
                    var buffer = new MemoryStream();
                    stream.CopyTo(buffer);
                    var bytes = i == damaged ? MutateBytes(buffer.ToArray(), random) : buffer.ToArray();
                    using var write = target.CreateEntry(entry.FullName).Open();
                    write.Write(bytes);
                }
            }
            return output.ToArray();
        }
        return MutateBytes(data, random);
    }

    private static byte[] MutateBytes(byte[] data, Random random)
    {
        var b = (byte[])data.Clone();
        if (b.Length == 0) return b;
        switch (random.Next(4))
        {
            case 0:
                for (int k = 0, count = 1 + random.Next(8); k < count; k++) b[random.Next(b.Length)] ^= (byte)(1 << random.Next(8));
                return b;
            case 1:
                for (int k = 0, count = 1 + random.Next(4); k < count; k++) b[random.Next(b.Length)] = random.Next(2) == 0 ? (byte)0xFF : (byte)random.Next(256);
                return b;
            case 2:
                return b[..random.Next(b.Length)];
            default:
                int start = random.Next(b.Length), length = Math.Min(4 + random.Next(64), b.Length - start), at = random.Next(b.Length);
                return [.. b[..at], .. b.AsSpan(start, length).ToArray(), .. b[at..]];
        }
    }
}
