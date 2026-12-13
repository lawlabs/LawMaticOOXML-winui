using LawMaticOOXML.Templates;

if (args.Length != 2)
{
    Console.Error.WriteLine("Usage: RenderTemplate <template.docx> <new-output.docx>");
    return 2;
}

var data = new TemplateData(
    new Dictionary<string, object?> { ["title"] = "DEMO", ["Show"] = true, ["Total"] = 1234.5m, ["Date"] = new DateOnly(2026, 12, 13) },
    new Dictionary<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>>
    {
        ["People"] = [
            new Dictionary<string, object?> { ["Name"] = "Ada", ["Active"] = 1 },
            new Dictionary<string, object?> { ["Name"] = "Grace", ["Active"] = 0 }
        ]
    });
var result = new TemplateRenderer().Render(await File.ReadAllBytesAsync(args[0]), data);
if (!result.Report.IsClean)
{
    Console.Error.WriteLine($"Missing values: {string.Join(", ", result.Report.MissingValues)}");
    Console.Error.WriteLine($"Missing row sets: {string.Join(", ", result.Report.MissingRowSets)}");
    Console.Error.WriteLine($"Unsupported filters: {string.Join(", ", result.Report.UnsupportedFilters)}");
    foreach (var problem in result.Report.Problems) Console.Error.WriteLine(problem);
    return 1;
}

// Do not replace the input or an existing file.
await using var output = new FileStream(args[1], FileMode.CreateNew, FileAccess.Write);
await output.WriteAsync(result.Document);
Console.WriteLine($"Wrote {args[1]}");
return 0;
