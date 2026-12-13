# LawMaticOOXML Templates for .NET

Fill editable Word (.docx) templates from C# without installing Microsoft Word.
Use the same library in WinUI 3, other desktop apps, services, and command-line
tools. The renderer is a .NET 8 library; Windows and a UI framework are not
required. It is the template-rendering counterpart of
[LegalDocumentKit for Swift](https://github.com/lawlabs/LawMaticOOXML#legaldocumentkit),
not a Word editor or a PDF converter.

## Try it

Run from the root of the repository:

    dotnet run --project examples/RenderTemplate -- tests/fixtures/report-template.docx report.docx

Open the new report in Word. The example uses fictional data and does not
overwrite an existing output file.

## Add it to your app

Download the .nupkg from [GitHub Releases](https://github.com/lawlabs/LawMaticOOXML-winui/releases), reference the library project, or build the package yourself:

    dotnet pack src/LawMaticOOXML.Templates -c Release -o artifacts

Add the absolute path to the artifacts directory as a local NuGet source in
Visual Studio or in the consuming project's NuGet.Config. Then reference
LawMaticOOXML.Templates version 0.1.0 from that source.
No Office, COM, network service, or WinUI dependency is required. The library uses
.NET ZIP and XML APIs to leave parts it does not edit untouched.

    using LawMaticOOXML.Templates;

    var data = new TemplateData(
        new Dictionary<string, object?> { ["client"] = "Example LLC" });
    var result = new TemplateRenderer().Render(
        await File.ReadAllBytesAsync("letter-template.docx"), data);

    if (!result.Report.IsClean)
        throw new InvalidOperationException("The template has unresolved data or syntax.");

    await using var target = new FileStream(
        "letter.docx", FileMode.CreateNew, FileAccess.Write);
    await target.WriteAsync(result.Document);

In WinUI 3, select the input and destination with file pickers, fetch the case
data, render off the UI thread, and inspect the report before saving. For
integration with a CRM, implement ITemplateData or prepare a TemplateData snapshot.

## Template syntax

Edit the template in Word and insert tags into ordinary document content,
table cells, headers, or footers:

    {{client}}
    {{total | number(2)}}
    {{#each People}}
    {{rowCnt}}. {{People.Name}}
    {{/each}}
    {{#if Show = 1}}Visible{{#else}}Hidden{{/if}}

Use standalone paragraphs for block markers, under the same XML parent.
To repeat content inside a table cell, put both markers and the content in
that cell. Repeating rows by putting markers into different cells or rows is
not supported. Conditions support parentheses, quoted text, numbers,
comparisons, short-circuiting Boolean operators, and EOF(People) for missing
or empty sets.

Russian aliases supported for existing templates: #каждый, /каждый, #если,
#иначе, /если, номерСтроки. #первый / #first is a compatibility marker,
not a row cursor. Filters: number/число, money/деньги, date/дата,
longdate/датарус, upper/верх, lower/низ. The default culture is ru-RU to
match existing LawMatic templates; pass a CultureInfo to select another format culture.

Tags may cross Word text runs. Replacement text is inserted in the first
affected text run; other runs and formatting outside the tag remain in place.
Unchanged ZIP entries retain their original uncompressed contents, not
necessarily the same archive compression. The renderer does not lay out or
recalculate a document, edit tracked-change semantics, or guarantee support
for every Word feature. Render an unsigned copy of a template; modifying a
signed package can invalidate its signature. Repeated content with drawings, bookmarks or other
elements that require unique IDs is outside the tested scope. No production
or client templates are included.

## Diagnostics

Render returns output bytes and a report. A missing value is rendered as empty;
a missing or empty row set omits the corresponding repeat body. Missing
values/sets, unsupported filters, and malformed constructs make the report
non-clean. An explicitly empty row set is reported but is not an error by itself.
Unknown or malformed tags can remain visible, so do not treat output with
warnings as a finished document. Broken or unsupported packages throw
InvalidDataException; the input is never overwritten by the library.

## Build and test

    dotnet build src/LawMaticOOXML.Templates -c Release
    dotnet test tests/LawMaticOOXML.Templates.Tests -c Release
    dotnet pack src/LawMaticOOXML.Templates -c Release -o artifacts

MIT licensed. Developed by [Legal Research Laboratory](https://www.lawlabs.ru/).
