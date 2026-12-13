using System.Globalization;

namespace LawMaticOOXML.Templates;

/// <summary>Supplies named values and row sets. A null set is missing; an empty set is intentional.</summary>
public interface ITemplateData
{
    bool TryGetValue(string key, out object? value);
    IReadOnlyList<IReadOnlyDictionary<string, object?>>? GetRows(string key);
}

/// <summary>A dictionary-backed data source for simple integration and testing.</summary>
public sealed class TemplateData(
    IReadOnlyDictionary<string, object?>? values = null,
    IReadOnlyDictionary<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>>? sets = null)
    : ITemplateData
{
    private readonly Dictionary<string, object?> values = values is null ? new(StringComparer.Ordinal) : new(values, StringComparer.Ordinal);
    private readonly Dictionary<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>> sets =
        sets is null ? new(StringComparer.Ordinal) : new(sets, StringComparer.Ordinal);

    public bool TryGetValue(string key, out object? value) => values.TryGetValue(key, out value);
    public IReadOnlyList<IReadOnlyDictionary<string, object?>>? GetRows(string key) => sets.GetValueOrDefault(key);
}

public sealed record RenderResult(byte[] Document, RenderReport Report);

public sealed class RenderReport
{
    private readonly SortedSet<string> missingValues = new(StringComparer.Ordinal);
    private readonly SortedSet<string> missingSets = new(StringComparer.Ordinal);
    private readonly SortedSet<string> emptySets = new(StringComparer.Ordinal);
    private readonly SortedSet<string> unsupportedFilters = new(StringComparer.Ordinal);
    private readonly List<string> problems = [];
    public IReadOnlyCollection<string> MissingValues => missingValues.ToArray();
    public IReadOnlyCollection<string> MissingRowSets => missingSets.ToArray();
    public IReadOnlyCollection<string> EmptyRowSets => emptySets.ToArray();
    public IReadOnlyCollection<string> UnsupportedFilters => unsupportedFilters.ToArray();
    public IReadOnlyList<string> Problems => problems.AsReadOnly();
    public bool IsClean => missingValues.Count + missingSets.Count + unsupportedFilters.Count + problems.Count == 0;
    internal void MissingValue(string k) => missingValues.Add(k);
    internal void MissingSet(string k) => missingSets.Add(k);
    internal void EmptySet(string k) => emptySets.Add(k);
    internal void UnsupportedFilter(string k) => unsupportedFilters.Add(k);
    internal void Problem(string message) { if (problems.Count < 1000) problems.Add(message); }
}

internal static class ValueText
{
    private static readonly CultureInfo Russian = CultureInfo.GetCultureInfo("ru-RU");

    internal static decimal? Number(object? value)
    {
        if (value is bool b) return b ? 1 : 0;
        var s = (value as IFormattable)?.ToString(null, CultureInfo.InvariantCulture) ?? value as string;
        return s is not null && decimal.TryParse(s.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? n : null;
    }

    private static DateOnly? Date(object? value) => value switch
    {
        DateOnly date => date,
        DateTime date => DateOnly.FromDateTime(date),
        DateTimeOffset date => DateOnly.FromDateTime(date.DateTime),
        _ => null
    };

    internal static string Plain(object? value, CultureInfo culture) => value switch
    {
        null => "",
        string s => s,
        bool b => b ? (culture.TwoLetterISOLanguageName == "ru" ? "да" : "true") : (culture.TwoLetterISOLanguageName == "ru" ? "нет" : "false"),
        DateOnly or DateTime or DateTimeOffset => Date(value)!.Value.ToString("dd.MM.yyyy", culture),
        decimal or double or float or int or uint or long or ulong or short or ushort or byte or sbyte =>
            Number(value)?.ToString("0.##", culture) ?? Convert.ToString(value, culture) ?? "",
        IFormattable f => f.ToString(null, culture) ?? "",
        _ => value.ToString() ?? ""
    };

    internal static bool Truth(object? value, CultureInfo culture)
        => Number(value) is { } n ? n != 0 : Plain(value, culture).Length != 0;

    internal static int Compare(object? a, object? b, CultureInfo culture)
        => Number(a) is { } left && Number(b) is { } right ? left.CompareTo(right)
            : StringComparer.Ordinal.Compare(Plain(a, culture).Trim(), Plain(b, culture).Trim());

    internal static object? Filter(object? value, string filter, CultureInfo culture, RenderReport report)
    {
        var i = filter.IndexOf('(');
        string name = (i >= 0 && filter.EndsWith(')') ? filter[..i] : filter).Trim().ToLowerInvariant();
        string? argument = i >= 0 && filter.EndsWith(')') ? filter[(i + 1)..^1].Trim() : null;
        int? digits = int.TryParse(argument, NumberStyles.Integer, CultureInfo.InvariantCulture, out var precision)
            && precision is >= 0 and <= 28 ? precision : null;
        switch (name)
        {
            case "число": case "number": case "деньги": case "money":
                if (Number(value) is not { } number) return value;
                bool money = name is "деньги" or "money";
                var nfi = (NumberFormatInfo)culture.NumberFormat.Clone();
                if (culture.TwoLetterISOLanguageName == "ru") nfi.NumberGroupSeparator = "\u00a0";
                return number.ToString(money ? $"N{digits ?? 2}" : digits is null ? "0.##" : $"F{digits}", nfi);
            case "дата": case "date": return Date(value)?.ToString("dd.MM.yyyy", culture) ?? value;
            case "датарус": case "longdate": return Date(value)?.ToString("«dd» MMMM yyyy 'г.'", Russian) ?? value;
            case "верх": case "upper": return Plain(value, culture).ToUpper(culture);
            case "низ": case "lower": return Plain(value, culture).ToLower(culture);
            default: report.UnsupportedFilter(name); return value;
        }
    }
}
