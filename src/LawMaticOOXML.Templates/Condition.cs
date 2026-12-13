using System.Globalization;
using System.Text.RegularExpressions;

namespace LawMaticOOXML.Templates;

internal sealed record Scope(ITemplateData Source, CultureInfo Culture, Dictionary<string, IReadOnlyDictionary<string, object?>> Rows, int? RowNumber = null)
{
    internal Scope Push(string set, IReadOnlyDictionary<string, object?> row, int n) => this with
    {
        Rows = new(Rows, StringComparer.Ordinal) { [set] = row },
        RowNumber = n
    };

    internal object? Resolve(string key, RenderReport report)
    {
        if (key.Equals("номерСтроки", StringComparison.OrdinalIgnoreCase) || key.Equals("rowCnt", StringComparison.OrdinalIgnoreCase)) return RowNumber;
        int dot = key.IndexOf('.');
        if (dot >= 0)
        {
            if (!Rows.TryGetValue(key[..dot], out var row)) { report.MissingSet(key[..dot]); return null; }
            if (row.TryGetValue(key[(dot + 1)..], out var cell)) return cell;
        }
        else if (Source.TryGetValue(key, out var value)) return value;
        report.MissingValue(key);
        return null;
    }
}

internal static class Condition
{
    internal delegate object? Expression(Scope scope, RenderReport report);
    private static readonly Regex Lex = new(
        """\s*(?:(?<quote>['"‘’“”])(?<text>[^'"‘’“”]*)['"‘’“”]|(?<num>-?\d+(?:\.\d+)?)|(?<id>[\p{L}_][\p{L}\d_.]*)|(?<op>&&|\|\||!=|<>|<=|>=|==|[!<>=()]))""",
        RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);
    internal static Expression Parse(string input)
    {
        var text = input.Trim();
        if (text.Length > 4096) throw new FormatException("Condition is too long.");
        List<(string Kind, string Value)> tokens = [];
        for (int i = 0; i < text.Length;)
        {
            var match = Lex.Match(text, i);
            if (!match.Success || match.Index != i) throw new FormatException("Invalid condition token.");
            string kind = match.Groups["quote"].Success ? "text" : match.Groups["num"].Success ? "num" : match.Groups["id"].Success ? "id" : "op";
            tokens.Add((kind, match.Groups[kind].Value));
            if (tokens.Count > 256) throw new FormatException("Condition has too many tokens.");
            i += match.Length;
        }

        int at = 0;
        bool Take(string op)
        {
            if (at >= tokens.Count || tokens[at] != ("op", op)) return false;
            at++;
            return true;
        }

        void Need(string op) { if (!Take(op)) throw new FormatException($"Expected '{op}'."); }
        Expression Primary(int depth)
        {
            if (depth > 32 || at >= tokens.Count) throw new FormatException("Incomplete or overly nested condition.");
            if (Take("!"))
            {
                var e = Primary(depth + 1);
                return (s, r) => !ValueText.Truth(e(s, r), s.Culture);
            }
            if (Take("("))
            {
                var e = Or(depth + 1);
                Need(")");
                return e;
            }
            var (kind, v) = tokens[at++];
            if (kind == "text") return (_, _) => v;
            if (kind == "num")
            {
                if (!decimal.TryParse(v, NumberStyles.Number, CultureInfo.InvariantCulture, out var d)) throw new FormatException("Number is out of range.");
                return (_, _) => d;
            }
            if (kind != "id") throw new FormatException("Expected a value.");
            if (!Take("(")) return (s, r) => s.Resolve(v, r);
            if (!v.Equals("EOF", StringComparison.OrdinalIgnoreCase)) throw new FormatException($"Unknown condition function '{v}'.");
            string set = at < tokens.Count && tokens[at].Kind is "id" or "text" ? tokens[at++].Value : "";
            Need(")");
            return (s, _) => s.Source.GetRows(set) is not { Count: > 0 };
        }

        Expression Comparison(int depth)
        {
            var lhs = Primary(depth);
            if (at >= tokens.Count || tokens[at].Kind != "op" || tokens[at].Value is not ("=" or "==" or "!=" or "<>" or "<" or "<=" or ">" or ">=")) return lhs;
            string op = tokens[at++].Value;
            var rhs = Primary(depth);
            return (s, r) =>
            {
                var c = ValueText.Compare(lhs(s, r), rhs(s, r), s.Culture);
                return op switch { "=" or "==" => c == 0, "!=" or "<>" => c != 0, "<" => c < 0, "<=" => c <= 0, ">" => c > 0, _ => c >= 0 };
            };
        }

        Expression And(int depth)
        {
            var left = Comparison(depth);
            while (Take("&&"))
            {
                var lhs = left;
                var rhs = Comparison(depth);
                left = (s, r) => ValueText.Truth(lhs(s, r), s.Culture) && ValueText.Truth(rhs(s, r), s.Culture);
            }
            return left;
        }

        Expression Or(int depth)
        {
            var left = And(depth);
            while (Take("||"))
            {
                var lhs = left;
                var rhs = And(depth);
                left = (s, r) => ValueText.Truth(lhs(s, r), s.Culture) || ValueText.Truth(rhs(s, r), s.Culture);
            }
            return left;
        }

        var result = Or(0);
        if (at != tokens.Count) throw new FormatException("Unexpected token after condition.");
        return result;
    }
}
