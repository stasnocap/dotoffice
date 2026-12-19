namespace DotOffice;

/// <summary>A problem that did not stop the conversion: content that is not supported or approximated, a substituted font.</summary>
/// <param name="Code">
/// A stable identifier of the kind of problem, such as <c>font.substituted</c>; the part before the first dot names the
/// area. Codes are kept across versions, so they can be used to filter or count warnings.
/// </param>
/// <param name="Message">A description for people, naming the content concerned. Its wording may change between versions.</param>
public sealed record ConversionWarning(string Code, string Message)
{
    /// <summary>Returns "<see cref="Code"/>: <see cref="Message"/>".</summary>
    public override string ToString() => $"{Code}: {Message}";
}

/// <summary>Receives warnings during a conversion (see <see cref="ConvertOptions.Warnings"/>).</summary>
public interface IConversionWarningSink
{
    /// <summary>
    /// Called for each warning, on the thread that runs the conversion; the same sink may get calls from parallel
    /// conversions. It should return quickly: a document can produce many warnings.
    /// </summary>
    void Warn(ConversionWarning warning);
}

/// <summary>Collects warnings in memory, each distinct warning once, in the order they came. Thread-safe.</summary>
public sealed class ConversionWarningList : IConversionWarningSink
{
    private readonly List<ConversionWarning> _warnings = [];
    private readonly HashSet<ConversionWarning> _seen = [];

    /// <summary>A snapshot of the warnings collected so far.</summary>
    public IReadOnlyList<ConversionWarning> Warnings
    {
        get
        {
            lock (_warnings) return _warnings.ToArray();
        }
    }

    /// <summary>Adds <paramref name="warning"/> unless an equal warning was added before.</summary>
    public void Warn(ConversionWarning warning)
    {
        lock (_warnings)
            if (_seen.Add(warning)) _warnings.Add(warning);
    }
}

internal static class ConversionWarningExtensions
{
    public static void Warn(this IConversionWarningSink? sink, string code, string message) =>
        sink?.Warn(new ConversionWarning(code, message));
}