using System.Globalization;
using System.Text;

namespace DotOffice.Docx;

/// <summary>Formats list and note numbers in Word's number formats (w:numFmt names).</summary>
internal static class ListNumbers
{
    public static string Format(int value, string format) => format switch
    {
        "decimalZero" => value < 10 && value >= 0 ? "0" + value : value.ToString(CultureInfo.InvariantCulture),
        "upperRoman" => Roman(value),
        "lowerRoman" => Roman(value).ToLowerInvariant(),
        "upperLetter" => Letters(value),
        "lowerLetter" => Letters(value).ToLowerInvariant(),
        "ordinal" => value + OrdinalSuffix(value),
        "cardinalText" => Capitalize(Words(value)),
        "ordinalText" => Capitalize(OrdinalWords(value)),
        "hex" => value >= 0 ? value.ToString("X", CultureInfo.InvariantCulture) : value.ToString(CultureInfo.InvariantCulture),
        "none" => "",
        _ => value.ToString(CultureInfo.InvariantCulture),
    };

    private static string Roman(int value)
    {
        if (value <= 0 || value >= 4000) return value.ToString(CultureInfo.InvariantCulture);
        ReadOnlySpan<int> numbers = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
        string[] symbols = ["M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I"];
        var sb = new StringBuilder();
        for (int i = 0; i < numbers.Length; i++)
            while (value >= numbers[i]) { sb.Append(symbols[i]); value -= numbers[i]; }
        return sb.ToString();
    }

    /// <summary>Word letter numbering: A..Z, then AA..ZZ, AAA… (the letter repeats).</summary>
    private static string Letters(int value)
    {
        if (value <= 0) return value.ToString(CultureInfo.InvariantCulture);
        int repeat = (value - 1) / 26 + 1;
        return new string((char)('A' + (value - 1) % 26), Math.Min(repeat, 50));
    }

    private static readonly string[] Ones = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten",
        "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"];
    private static readonly string[] Tens = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];

    /// <summary>English number words as Word writes them for cardinalText: "twenty-one", "one hundred five".</summary>
    private static string Words(int value)
    {
        if (value < 0 || value > 999_999) return value.ToString(CultureInfo.InvariantCulture);
        if (value < 20) return Ones[value];
        if (value < 100) return Tens[value / 10] + (value % 10 == 0 ? "" : "-" + Ones[value % 10]);
        if (value < 1000) return Ones[value / 100] + " hundred" + (value % 100 == 0 ? "" : " " + Words(value % 100));
        return Words(value / 1000) + " thousand" + (value % 1000 == 0 ? "" : " " + Words(value % 1000));
    }

    /// <summary>English ordinal words for ordinalText: "first", "twenty-second", "one hundredth".</summary>
    private static string OrdinalWords(int value)
    {
        if (value <= 0 || value > 999_999) return value.ToString(CultureInfo.InvariantCulture);
        var words = Words(value);
        int cut = Math.Max(words.LastIndexOf(' '), words.LastIndexOf('-')) + 1;
        string last = words[cut..];
        string ordinal = last switch
        {
            "one" => "first", "two" => "second", "three" => "third", "five" => "fifth", "eight" => "eighth", "nine" => "ninth",
            "twelve" => "twelfth",
            _ when last.EndsWith('y') => last[..^1] + "ieth",
            _ => last + "th",
        };
        return words[..cut] + ordinal;
    }

    private static string Capitalize(string text) => text.Length > 0 && char.IsLower(text[0]) ? char.ToUpperInvariant(text[0]) + text[1..] : text;

    private static string OrdinalSuffix(int value) => (value % 100) switch
    {
        11 or 12 or 13 => "th",
        _ => (value % 10) switch { 1 => "st", 2 => "nd", 3 => "rd", _ => "th" },
    };
}
