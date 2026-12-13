using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace LawMaticOOXML.Templates;

/// <summary>Renders ordinary DOCX packages without installing Microsoft Word.</summary>
public sealed class TemplateRenderer(CultureInfo? culture = null)
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    private static readonly Regex Part = new(@"^word/(document|header[0-9]*|footer[0-9]*)\.xml$", RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);
    private static readonly Regex Tags = new(@"\{\{(?<body>.*?)\}\}", RegexOptions.Singleline | RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);
    private static readonly HashSet<string> Containers = new(StringComparer.Ordinal)
        { "document", "body", "hdr", "ftr", "tbl", "tr", "tc", "sdt", "sdtContent", "txbxContent", "customXml", "ins", "moveTo", "content", "AlternateContent", "Choice", "Fallback", "r", "drawing", "pict" };
    private const int MaxPartBytes = 32 * 1024 * 1024;
    private const int MaxPackageBytes = 128 * 1024 * 1024;
    private readonly CultureInfo culture = CultureInfo.ReadOnly((CultureInfo)(culture ?? CultureInfo.GetCultureInfo("ru-RU")).Clone());

    /// <summary>Renders a copy of the input. Source bytes are not modified; use the report before saving.</summary>
    public RenderResult Render(byte[] template, ITemplateData data, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(template);
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        using var input = new MemoryStream(template, writable: false);
        using var source = new ZipArchive(input, ZipArchiveMode.Read);
        if (source.GetEntry("word/document.xml") is null || source.GetEntry("[Content_Types].xml") is null ||
            source.Entries.Count > 8192 || source.Entries.Select(e => e.FullName).Distinct(StringComparer.Ordinal).Count() != source.Entries.Count ||
            source.Entries.Sum(e => (decimal)e.Length) > MaxPackageBytes)
            throw new InvalidDataException("Expected a DOCX package within the renderer's size limits.");

        var state = new RunState(cancellationToken);
        var scope = new Scope(data, culture, new(StringComparer.Ordinal));
        var changes = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        long totalSize = source.Entries.Sum(e => e.Length);
        foreach (var entry in source.Entries.Where(e => Part.IsMatch(e.FullName)))
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                if (entry.Length > MaxPartBytes) throw new InvalidDataException("XML part exceeds the size limit.");
                using var stream = entry.Open();
                using var reader = XmlReader.Create(stream, new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null,
                    MaxCharactersInDocument = MaxPartBytes,
                    IgnoreWhitespace = false
                });
                var xml = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
                var root = xml.Root ?? throw new InvalidDataException("Missing XML root.");
                if (!IsWord(root) || root.Name.LocalName != (entry.FullName == "word/document.xml" ? "document" : entry.Name.StartsWith("header", StringComparison.Ordinal) ? "hdr" : "ftr"))
                    throw new InvalidDataException("Unexpected root element.");
                if (!root.Descendants().Any(n => IsWord(n) && n.Name.LocalName == "t" && n.Value.Contains('{'))) continue;
                bool changed = false;
                xml.Changed += (_, _) => changed = true;
                Visit(root, scope, state, 0);
                if (!changed) continue;
                using var replacement = new MemoryStream();
                using (var writer = XmlWriter.Create(replacement, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, NewLineHandling = NewLineHandling.Entitize }))
                    xml.Save(writer);
                totalSize += replacement.Length - entry.Length;
                if (replacement.Length > MaxPartBytes || totalSize > MaxPackageBytes)
                    throw new InvalidDataException("Rendered output exceeds the size limit.");
                changes[entry.FullName] = replacement.ToArray();
            }
            catch (XmlException ex)
            {
                throw new InvalidDataException($"Invalid WordprocessingML in '{entry.FullName}'.", ex);
            }
        }

        if (changes.Count == 0) return new((byte[])template.Clone(), state.Report);
        using var output = new MemoryStream();
        using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            foreach (var entry in source.Entries)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var created = target.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                created.LastWriteTime = entry.LastWriteTime;
                created.ExternalAttributes = entry.ExternalAttributes;
                using var to = created.Open();
                if (changes.TryGetValue(entry.FullName, out var updated)) to.Write(updated);
                else { using var from = entry.Open(); from.CopyTo(to); }
            }

        return new(output.ToArray(), state.Report);
    }

    private sealed class RunState(CancellationToken cancellation)
    {
        private int steps;
        private long written;
        internal RenderReport Report { get; } = new();
        internal void Step(int depth)
        {
            cancellation.ThrowIfCancellationRequested();
            if (++steps > 200_000 || depth > 80) throw new InvalidDataException("Template expansion or nesting exceeds the limit.");
        }
        internal void Account(int chars)
        {
            written += chars;
            if (written > MaxPackageBytes / 2) throw new InvalidDataException("Expanded text exceeds the limit.");
        }
    }

    private enum Kind { Value, If, Else, EndIf, Each, EndEach, First, Unknown }
    private sealed record Tag(Kind Kind, string Arg, int Start, int End);
    private sealed record Span(int Start, int End, string Text);
    private sealed record Slot(XElement Element, int Start, int End);
    private sealed record Paragraph(string Text, Slot[] Slots, Tag[] Tags);
    private static bool IsWord(XElement e) => e.Name.Namespace == W || e.Name.Namespace == Strict;

    private static Tag ParseTag(Match m)
    {
        string body = m.Groups["body"].Value.Trim();
        string[] parts = body.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        string first = parts.FirstOrDefault()?.ToLowerInvariant() ?? "";
        var kind = first switch
        {
            "#если" or "#if" => Kind.If,
            "#иначе" or "#else" => Kind.Else,
            "/если" or "/if" => Kind.EndIf,
            "#каждый" or "#each" => Kind.Each,
            "/каждый" or "/each" => Kind.EndEach,
            "#первый" or "#first" => Kind.First,
            _ when first.StartsWith('#') || first.StartsWith('/') || first.Length == 0 => Kind.Unknown,
            _ => Kind.Value
        };
        var arg = kind switch
        {
            Kind.If => body[parts[0].Length..].Trim(),
            Kind.Each or Kind.First => parts.Length > 1 ? parts[^1] : "",
            _ => body
        };
        return new(kind, arg, m.Index, m.Index + m.Length);
    }

    private static Paragraph ReadParagraph(XElement paragraph)
    {
        var slots = new List<Slot>();
        var text = new StringBuilder();
        foreach (var t in paragraph.Descendants().Where(e => IsWord(e) && e.Name.LocalName == "t" &&
            e.Ancestors().First(a => IsWord(a) && a.Name.LocalName == "p") == paragraph))
        {
            if (t.Value.Length == 0) continue;
            int start = text.Length;
            text.Append(t.Value);
            slots.Add(new(t, start, text.Length));
        }
        string s = text.ToString();
        return new(s, slots.ToArray(), s.Contains("{{", StringComparison.Ordinal) ? Tags.Matches(s).Select(ParseTag).ToArray() : []);
    }

    private static Tag? Marker(XNode node)
    {
        if (node is not XElement e || !IsWord(e) || e.Name.LocalName != "p") return null;
        var p = ReadParagraph(e);
        if (p.Tags.Length != 1) return null;
        var t = p.Tags[0];
        return t.Kind is Kind.Each or Kind.EndEach or Kind.If or Kind.Else or Kind.EndIf &&
            p.Text.AsSpan(0, t.Start).Trim().IsEmpty && p.Text.AsSpan(t.End).Trim().IsEmpty ? t : null;
    }

    private static void Visit(XElement node, Scope scope, RunState state, int depth)
    {
        state.Step(depth);
        if (IsWord(node) && node.Name.LocalName == "p")
        {
            RenderParagraph(ReadParagraph(node), scope, state);
            foreach (var box in node.Descendants().Where(x => IsWord(x) && x.Name.LocalName == "txbxContent" &&
                x.Ancestors().First(a => IsWord(a) && a.Name.LocalName == "p") == node).ToArray())
                Visit(box, scope, state, depth + 1);
            return;
        }
        if (!Containers.Contains(node.Name.LocalName)) return;
        var nodes = node.Nodes().ToArray();
        var markers = nodes.Select(Marker).ToArray();
        if (markers.All(m => m is null))
        {
            foreach (var element in nodes.OfType<XElement>()) Visit(element, scope, state, depth + 1);
            return;
        }
        var rendered = RenderBlocks(nodes, markers, 0, nodes.Length, scope, state, depth + 1, clone: false);
        node.ReplaceNodes(rendered);
    }

    private static (int Middle, int End) Pair(int start, int end, Func<int, Kind?> role)
    {
        List<Kind> stack = [role(start)!.Value];
        int middle = -1;
        for (int i = start + 1; i < end; i++)
        {
            switch (role(i))
            {
                case Kind.If: stack.Add(Kind.If); break;
                case Kind.Each: stack.Add(Kind.Each); break;
                case Kind.Else:
                    if (stack.Count == 1 && stack[0] == Kind.If)
                    {
                        if (middle >= 0) return (-1, -1);
                        middle = i;
                    }
                    break;
                case Kind.EndIf: case Kind.EndEach:
                    var expected = role(i) == Kind.EndIf ? Kind.If : Kind.Each;
                    if (stack[^1] != expected) return (-1, -1);
                    stack.RemoveAt(stack.Count - 1);
                    if (stack.Count == 0) return (middle, i);
                    break;
            }
        }
        return (-1, -1);
    }

    private static List<XNode> RenderBlocks(XNode[] nodes, Tag?[] markers, int start, int end, Scope scope, RunState state, int depth, bool clone)
    {
        state.Step(depth);
        List<XNode> output = [];
        for (int i = start; i < end; i++)
        {
            state.Step(depth);
            if (markers[i] is { } mark)
            {
                if (mark.Kind is Kind.If or Kind.Each)
                {
                    var (middle, last) = Pair(i, end, j => markers[j]?.Kind);
                    if (last < 0 || mark.Arg.Length == 0)
                    {
                        state.Report.Problem($"Unclosed or malformed block: {mark.Kind} {mark.Arg}");
                        // Preserve the rest of the malformed container instead of deleting content.
                        for (; i < end; i++) output.Add(clone ? Copy(nodes[i]) : nodes[i]);
                        break;
                    }
                    if (mark.Kind == Kind.Each)
                    {
                        var rows = scope.Source.GetRows(mark.Arg);
                        if (rows is null) state.Report.MissingSet(mark.Arg);
                        else if (rows.Count == 0) state.Report.EmptySet(mark.Arg);
                        else
                            for (int row = 0; row < rows.Count; row++)
                                output.AddRange(RenderBlocks(nodes, markers, i + 1, last, scope.Push(mark.Arg, rows[row], row + 1), state, depth + 1, clone: true));
                    }
                    else if (TryEvaluate(mark.Arg, scope, state.Report, out bool yes))
                    {
                        if (yes) output.AddRange(RenderBlocks(nodes, markers, i + 1, middle < 0 ? last : middle, scope, state, depth + 1, clone));
                        else if (middle >= 0) output.AddRange(RenderBlocks(nodes, markers, middle + 1, last, scope, state, depth + 1, clone));
                    }
                    else
                    {
                        for (int j = i; j <= last; j++) output.Add(clone ? Copy(nodes[j]) : nodes[j]);
                    }
                    i = last;
                    continue;
                }
                state.Report.Problem($"Unexpected block marker: {mark.Kind}");
                output.Add(clone ? Copy(nodes[i]) : nodes[i]);
                continue;
            }
            var item = clone ? Copy(nodes[i]) : nodes[i];
            if (item is XElement e) Visit(e, scope, state, depth + 1);
            output.Add(item);
        }
        return output;
    }

    private static XNode Copy(XNode node) => node switch
    {
        XElement e => new XElement(e),
        XCData c => new XCData(c.Value),
        XText t => new XText(t.Value),
        XComment c => new XComment(c.Value),
        XProcessingInstruction p => new XProcessingInstruction(p.Target, p.Data),
        _ => throw new InvalidDataException("Unsupported XML node.")
    };

    private static bool TryEvaluate(string text, Scope scope, RenderReport report, out bool yes)
    {
        Condition.Expression expression;
        try { expression = Condition.Parse(text); }
        catch (FormatException error) { report.Problem($"Invalid condition '{text}': {error.Message}"); yes = false; return false; }
        yes = ValueText.Truth(expression(scope, report), scope.Culture);
        return true;
    }

    private static void RenderParagraph(Paragraph paragraph, Scope scope, RunState state)
    {
        state.Account(paragraph.Text.Length);
        var tags = paragraph.Tags;
        if (tags.Length == 0) return;
        List<Span> edits = [];
        void Remove(int left, int right) => edits.Add(new(left, right, ""));
        void Inline(int from, int to, int depth)
        {
            state.Step(depth);
            for (int i = from; i < to; i++)
            {
                state.Step(depth);
                var t = tags[i];
                if (t.Kind == Kind.If)
                {
                    var (middle, end) = Pair(i, to, j => tags[j].Kind is Kind.Each or Kind.EndEach ? null : tags[j].Kind);
                    if (end < 0)
                    {
                        state.Report.Problem("Unclosed inline condition.");
                        return;
                    }
                    if (TryEvaluate(t.Arg, scope, state.Report, out bool yes))
                    {
                        if (yes)
                        {
                            Remove(t.Start, t.End);
                            Inline(i + 1, middle < 0 ? end : middle, depth + 1);
                            Remove(tags[middle < 0 ? end : middle].Start, tags[end].End);
                        }
                        else
                        {
                            Remove(t.Start, tags[middle < 0 ? end : middle].End);
                            if (middle >= 0) { Inline(middle + 1, end, depth + 1); Remove(tags[end].Start, tags[end].End); }
                        }
                    }
                    i = end;
                }
                else if (t.Kind == Kind.Value)
                {
                    var parts = t.Arg.Split('|', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length == 0) continue;
                    object? value = scope.Resolve(parts[0], state.Report);
                    foreach (var filter in parts.Skip(1)) value = ValueText.Filter(value, filter, scope.Culture, state.Report);
                    string replacement = ValueText.Plain(value, scope.Culture);
                    state.Account(replacement.Length);
                    XmlConvert.VerifyXmlChars(replacement);
                    edits.Add(new(t.Start, t.End, replacement));
                }
                else if (t.Kind == Kind.First && t.Arg.Length > 0) Remove(t.Start, t.End);
                else state.Report.Problem($"Unsupported or misplaced tag '{{{{{t.Arg}}}}}'.");
            }
        }
        Inline(0, tags.Length, 0);
        foreach (var edit in edits.OrderByDescending(e => e.Start))
            Apply(paragraph.Slots, edit);
    }

    private static void Apply(Slot[] slots, Span edit)
    {
        int first = LowerBound(slots, edit.Start);
        bool inserted = false;
        for (int i = first; i < slots.Length && slots[i].Start < edit.End; i++)
        {
            var slot = slots[i];
            string current = slot.Element.Value;
            int start = Math.Max(slot.Start, edit.Start) - slot.Start;
            int stop = Math.Min(slot.End, edit.End) - slot.Start;
            var updated = current[..start] + (inserted ? "" : edit.Text) + current[stop..];
            inserted = true;
            if (updated == current) continue;
            slot.Element.Value = updated;
            if (updated.Length > 0 && (char.IsWhiteSpace(updated[0]) || char.IsWhiteSpace(updated[^1])))
                slot.Element.SetAttributeValue(XNamespace.Xml + "space", "preserve");
        }
    }

    private static int LowerBound(Slot[] slots, int position)
    {
        int lo = 0, hi = slots.Length;
        while (lo < hi)
        {
            int mid = lo + ((hi - lo) / 2);
            if (slots[mid].End <= position) lo = mid + 1;
            else hi = mid;
        }
        return lo;
    }
}
