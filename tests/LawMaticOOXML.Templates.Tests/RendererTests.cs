using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace LawMaticOOXML.Templates.Tests;

public sealed class RendererTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Main = "word/document.xml";

    [Fact]
    public void FillsStyledSplitTagsLoopsAndConditionsWithoutChangingOtherParts()
    {
        var input = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "report-template.docx"));
        var result = new TemplateRenderer().Render(input, Data());
        Assert.True(result.Report.IsClean);
        Assert.Equal(["Report DEMO", "Visible", "1. ADA", "Active", "2. GRACE", "Inactive",
            "Ada", "Grace", "Balance 1\u00a0234,50", "Date 13.12.2026"], Lines(result.Document, Main));
        Assert.Equal(["Header DEMO"], Lines(result.Document, "word/header1.xml"));
        Assert.Equal(["Footer DEMO"], Lines(result.Document, "word/footer1.xml"));
        var p = XDocument.Parse(Read(result.Document, Main)).Descendants(W + "p").First();
        Assert.Equal("Report DEMO", p.Elements(W + "r").First().Element(W + "t")!.Value);
        Assert.NotNull(p.Elements(W + "r").First().Element(W + "rPr")!.Element(W + "b"));
        Assert.Equal(Read(input, "word/styles.xml"), Read(result.Document, "word/styles.xml"));
        Assert.Equal(Read(input, "word/_rels/document.xml.rels"), Read(result.Document, "word/_rels/document.xml.rels"));
        Assert.Equal("Report {{title}}", Lines(input, Main)[0]);
    }

    [Fact]
    public void MissingValuesAndSetsAreSeparateFromIntentionallyEmptySets()
    {
        var input = Package(P("{{Field | bad}}") + P("{{#each Missing}}") + P("Must not appear") + P("{{/each}}") +
            P("{{#each Empty}}") + P("Must not appear") + P("{{/each}}"), default);
        var data = new TemplateData(sets: new Dictionary<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>> { ["Empty"] = [] });
        var result = new TemplateRenderer().Render(input, data);
        Assert.False(result.Report.IsClean);
        Assert.Equal(["Field"], result.Report.MissingValues);
        Assert.Equal(["Missing"], result.Report.MissingRowSets);
        Assert.Equal(["Empty"], result.Report.EmptyRowSets);
        Assert.Equal(["bad"], result.Report.UnsupportedFilters);
        Assert.DoesNotContain("Must not appear", Read(result.Document, Main));
        Assert.True(new TemplateRenderer().Render(Package(P("{{#each Empty}}") + P("unused") + P("{{/each}}"), default), data).Report.IsClean);
    }

    [Fact]
    public void InlineBranchesShortCircuitAndNestedBlocksKeepTheirScope()
    {
        var content = P("{{#each People}}") + P("{{#if People.Active}}") +
            P("{{#each People}}") + P("{{rowCnt}} {{People.Name}}") + P("{{/each}}") +
            P("{{People.Name}}") + P("{{/if}}") + P("{{/each}}") +
            P("{{#if Show = 1 || Absent}}yes {{#if !EOF(People)}}nested{{#else}}no{{/if}}{{#else}}{{Missing}}{{/if}}");
        var result = new TemplateRenderer().Render(Package(content, default), Data());
        Assert.Equal(["1 Ada", "2 Grace", "Ada", "yes nested"], Lines(result.Document, Main));
        Assert.True(result.Report.IsClean);
    }

    [Fact]
    public void MalformedBlockPreservesItsContentAndReportsTheProblem()
    {
        var content = P("{{#each People}}") + P("Retain me");
        var result = new TemplateRenderer().Render(Package(content, default), Data());
        Assert.Contains("Retain me", Read(result.Document, Main));
        Assert.Single(result.Report.Problems);
    }

    [Fact]
    public void EscapesUserTextAndDoesNotInterpretItsTags()
    {
        var data = new TemplateData(new Dictionary<string, object?> { ["v"] = " <& {{literal}} " });
        var result = new TemplateRenderer(CultureInfo.GetCultureInfo("en-US")).Render(Package(P("{{v}}"), default), data);
        Assert.Equal([" <& {{literal}} "], Lines(result.Document, Main));
        Assert.Contains("xml:space=\"preserve\"", Read(result.Document, Main));
        Assert.True(result.Report.IsClean);
    }

    [Fact]
    public void SupportsStrictWordprocessingMlNamespace()
    {
        var strict = (XNamespace)"http://purl.oclc.org/ooxml/wordprocessingml/main";
        var result = new TemplateRenderer().Render(Package(P("{{title}}"), strict), Data());
        Assert.Contains("DEMO", Read(result.Document, Main));
    }

    [Fact]
    public void RejectsWrongPackagesDuplicatePartsAndExternalEntities()
    {
        Assert.Throws<InvalidDataException>(() => new TemplateRenderer().Render([1, 2, 3], Data()));
        var xml = $"<!DOCTYPE a [<!ENTITY x SYSTEM 'file:///missing'>]><w:document xmlns:w=\"{W}\"><w:body>{P("&x;")}</w:body></w:document>";
        Assert.Throws<InvalidDataException>(() => new TemplateRenderer().Render(BuildZip(("[Content_Types].xml", "<types/>"), (Main, xml)), Data()));
        Assert.Throws<InvalidDataException>(() => new TemplateRenderer().Render(BuildZip(("[Content_Types].xml", "<types/>"), (Main, xml), (Main, xml)), Data()));
    }

    [Fact]
    public void CancellationAndNoOpDoNotModifySource()
    {
        var input = Package(P("No variables here."), default);
        Assert.Equal(input, new TemplateRenderer().Render(input, Data()).Document);
        Assert.Throws<OperationCanceledException>(() => new TemplateRenderer().Render(input, Data(), new CancellationToken(true)));
    }

    private static TemplateData Data() => new(
        new Dictionary<string, object?> { ["title"] = "DEMO", ["Show"] = true, ["Total"] = 1234.5m, ["Date"] = new DateOnly(2026, 12, 13) },
        new Dictionary<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>>
        {
            ["People"] = [
                new Dictionary<string, object?> { ["Name"] = "Ada", ["Active"] = 1 },
                new Dictionary<string, object?> { ["Name"] = "Grace", ["Active"] = 0 }
            ]
        });

    private static string[] Lines(byte[] docx, string name) =>
        XDocument.Parse(Read(docx, name)).Descendants(W + "p").Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value))).ToArray();
    private static string P(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
    private static byte[] Package(string body, XNamespace? ns) =>
        BuildZip(("[Content_Types].xml", "<types/>"), (Main, $"<w:document xmlns:w=\"{ns ?? W}\"><w:body>{body}</w:body></w:document>"));
    private static byte[] BuildZip(params (string Name, string Text)[] entries)
    {
        using var ms = new MemoryStream();
        using (var z = new ZipArchive(ms, ZipArchiveMode.Create, true))
            foreach (var (name, value) in entries)
            {
                using var s = z.CreateEntry(name).Open();
                s.Write(Encoding.UTF8.GetBytes(value));
            }
        return ms.ToArray();
    }
    private static string Read(byte[] zip, string name)
    {
        using var z = new ZipArchive(new MemoryStream(zip));
        using var stream = z.GetEntry(name)!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }
}
