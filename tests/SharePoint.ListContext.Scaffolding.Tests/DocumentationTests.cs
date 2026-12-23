using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The samples of the README and of the guides in <c>docs</c>: their commands are run over a stubbed SharePoint, and their C# compiled
/// together with the files that gives and run over a fake one, so none of it can drift from the code. Their Lists are those of the Playground's
/// PnP templates, so all of it can be tried there.
/// </summary>
public sealed partial class DocumentationTests : IDisposable
{
    /// <summary>Can be read alone, so its samples use the model of its own command.</summary>
    private const string Readme = "README.md";

    /// <summary>The guide whose command gives the model that the samples of every guide use.</summary>
    private const string Scaffolding = "docs/scaffolding.md";

    private const string Playground = "samples/SharePoint.ListContext.Playground";

    /// <summary>What an editor adds by itself above statements that are pasted into a program.</summary>
    private const string UsedByStatements =
        "using Contoso.Sales;\nusing Microsoft.Extensions.DependencyInjection;\nusing Microsoft.Extensions.Hosting;\nusing PnP.Core.Auth;\nusing SharePoint.Lists;";

    /// <summary>The end of the statement in a program after which it has a List Context.</summary>
    private const string CreatesContext = "await using var context = factory.Create();";

    /// <summary>Where the guides have you put the id of your app registration. The tool finds it there, and so does a sample.</summary>
    private const string ClientIdVariable = "ENTRAID_APP_ID";

    private const string ClientId = "00000000-0000-0000-0000-000000000000";

    private static readonly string Repository = Path.GetFullPath(Path.Combine(ThisFolder(), "..", ".."));

    private static readonly IReadOnlyList<string> Guides =
        Directory.GetFiles(Path.Combine(Repository, "docs"), "*.md").Select(path => $"docs/{Path.GetFileName(path)}").ToList();

    private static readonly IReadOnlyList<string> Documents = [Readme, .. Guides];

    /// <summary>The documents of what else is in the repository.</summary>
    private static readonly IReadOnlyList<string> OtherDocuments =
    [
        "CONTRIBUTING.md",
        $"{Playground}/README.md",
        "tests/SharePoint.ListContext.Benchmarks/README.md",
        "tests/SharePoint.ListContext.IntegrationTests/README.md",
        "tests/SharePoint.ListContext.IntegrationTests/DevProxy/README.md",
    ];

    private readonly string _folder = Directory.CreateTempSubdirectory("listcontext-").FullName;

    static DocumentationTests() => Environment.SetEnvironmentVariable(ClientIdVariable, ClientId);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    [Fact]
    public async Task Every_command_that_scaffolds_works_as_it_stands()
    {
        var commands = Documents.SelectMany(Commands).ToList();

        Assert.NotEmpty(commands);
        foreach (var command in commands)
        {
            Assert.NotEmpty((await ScaffoldAsync(command)).Files);
        }
    }

    /// <summary>The Sites and the mapping in SalesContext.cs, and Order.cs.</summary>
    [Fact]
    public async Task What_the_guides_show_of_the_generated_files_is_what_the_command_gives()
    {
        var (files, _) = await ScaffoldAsync(Commands(Scaffolding).First());

        Assert.Equal(3, SamplesUsing(Scaffolding).Count(s => IsGenerated(s, files)));
    }

    [Fact]
    public async Task The_command_of_the_Playground_gives_the_model_it_has()
    {
        var command = Assert.Single(Samples($"{Playground}/README.md", "sh"), s => s.Contains(" scaffold ", StringComparison.Ordinal));

        var (files, _) = await ScaffoldAsync(command);

        Assert.Equal(5, files.Count);
        Assert.All(files, file => Assert.Equal(file.Content.ReplaceLineEndings("\n"), Text($"{Playground}/Model/{file.Name}")));
    }

    [Fact]
    public async Task The_configuration_the_guides_show_is_what_the_tool_prints_when_it_leaves_the_Sites_out()
    {
        var (_, printed) = await ScaffoldAsync(Commands(Scaffolding).First(), "--no-onconfiguring");

        var section = Section().Match(Assert.Single(Guides.SelectMany(g => Samples(g, "json")), s => s.Contains("SiteRoles"))).Value;
        Assert.Contains(string.Join('\n', section.Split('\n').Select(line => line[2..])), printed);
    }

    [Theory]
    [InlineData(Readme)]
    [InlineData(Scaffolding)]
    public async Task Every_CSharp_sample_compiles_with_the_generated_files_and_runs(string model)
    {
        var (assembly, statements) = await CompiledAsync(model);
        await using var services = Services(assembly, out var factory, out _);
        for (var i = 0; i < statements.Count; i++)
        {
            await RunAsync(assembly, i, factory);
        }
    }

    [Fact]
    public async Task The_Query_Plan_the_guides_show_is_the_one_its_query_gives()
    {
        var (assembly, statements) = await CompiledAsync(Scaffolding);
        await using var services = Services(assembly, out var factory, out _);
        var console = Console.Out;
        var printed = new StringWriter();
        Console.SetOut(printed);
        try
        {
            await RunAsync(assembly, statements.FindIndex(s => s.Contains("ToQueryPlanAsync", StringComparison.Ordinal)), factory);
        }
        finally
        {
            Console.SetOut(console);
        }

        Assert.Contains(Assert.Single(Guides.SelectMany(g => Samples(g, "text")), s => s.StartsWith("1. ", StringComparison.Ordinal)), printed.ToString().ReplaceLineEndings("\n"));
    }

    [Fact]
    public async Task The_lines_of_the_log_that_the_guides_show_are_those_their_queries_give()
    {
        var (assembly, statements) = await CompiledAsync(Scaffolding);
        await using var services = Services(assembly, out var factory, out _);
        for (var i = 0; i < statements.Count; i++)
        {
            await RunAsync(assembly, i, factory);
        }

        var shown = Assert.Single(Guides.SelectMany(g => Samples(g, "text")), s => s.StartsWith("Ran a query", StringComparison.Ordinal)).Split('\n');
        Assert.Empty(shown.Except(services.GetRequiredService<RecordingLoggerProvider>().Entries.Select(entry => entry.Message)));
    }

    [Fact]
    public async Task The_edit_form_saves_and_tells_a_change_by_somebody_else_from_any_other_failure()
    {
        var (assembly, _) = await CompiledAsync(Scaffolding);
        await using var services = Services(assembly, out var factory, out var orders);
        orders.Rows.Clear();
        orders.Rows.Add(new SharePointRow(5, new Dictionary<string, object?> { ["Title"] = "Desks", ["Stage"] = "Planned", ["owshiddenversion"] = 1 }));
        dynamic editor = Activator.CreateInstance(assembly.Type("Contoso.Sales.OrderEditor"), factory)!;

        Assert.True(await (Task<bool>)editor.SaveAsync(await editor.LoadAsync(5)));

        var form = await editor.LoadAsync(5);
        orders.ChangeElsewhere(5, ("Stage", "Closed"));
        Assert.False(await (Task<bool>)editor.SaveAsync(form));
        Assert.Equal("Closed", (await editor.LoadAsync(5)).Stage);

        form = await editor.LoadAsync(5);
        orders.Rows.Clear();
        await Assert.ThrowsAsync<SaveChangesException>(() => (Task<bool>)editor.SaveAsync(form));
    }

    [Fact]
    public void The_command_for_making_an_app_registration_is_the_one_the_tool_gives()
    {
        var commands = Documents.SelectMany(document => Samples(document, "powershell"))
            .Where(s => s.StartsWith("Register-PnPEntraIDAppForInteractiveLogin", StringComparison.Ordinal))
            .Select(OnOneLine)
            .ToList();

        Assert.NotEmpty(commands);
        Assert.All(commands, command => Assert.Equal(BrowserSignIn.RegisterAppCommand("contoso.onmicrosoft.com"), command));
    }

    [Fact]
    public void The_table_of_options_has_every_option_of_the_tool_and_no_other()
    {
        var table = Text(Scaffolding).Split('\n').Where(line => line.StartsWith("| `--", StringComparison.Ordinal)).Select(row => row.Split('|')[1]);

        Assert.Equal(OptionsIn(ScaffoldArguments.Usage), table.SelectMany(OptionsIn).Order(StringComparer.Ordinal));
    }

    [Fact]
    public void Every_link_to_a_file_or_a_heading_in_the_repository_leads_there()
    {
        var links = Documents.Concat(OtherDocuments).SelectMany(document => LinksIn(document).Select(link => (Document: document, Link: link))).ToList();

        Assert.NotEmpty(links);
        Assert.All(links, found =>
        {
            var parts = found.Link.Split('#', 2);
            var target = parts[0].Length == 0 ? found.Document : Path.Combine(Path.GetDirectoryName(found.Document)!, parts[0]);
            Assert.True(Path.Exists(Path.Combine(Repository, target)), $"{found.Document} links to {found.Link}, which does not exist.");
            Assert.True(parts is [_] || Anchors(target).Contains(parts[1]), $"{found.Document} links to {found.Link}, and {target} has no such heading.");
        });
    }

    /// <summary>
    /// Runs a command as it stands, but for the folder it writes to, with these options added. It must succeed without a warning.
    /// </summary>
    /// <returns>The files it wrote, and what it printed.</returns>
    private async Task<(IReadOnlyList<ScaffoldedFile> Files, string Printed)> ScaffoldAsync(string command, params string[] more)
    {
        var folder = Path.Combine(_folder, Guid.NewGuid().ToString("N"));
        var words = OnOneLine(command).Split(' ');
        var arguments = words[Array.IndexOf(words, "scaffold")..]; // What comes before starts the tool.
        arguments[Array.IndexOf(arguments, "--output") + 1] = folder;
        var printed = new StringWriter();
        var error = new StringWriter();

        var exitCode = await ScaffoldCommand.RunAsync([.. arguments, .. more], printed, error, ClientIdIn, _ => new Scaffolder(new ContosoSites()));

        Assert.True(exitCode == 0, $"{command}\n{error}");
        Assert.DoesNotContain("warning:", error.ToString());
        return (
            Directory.GetFiles(folder).Select(f => new ScaffoldedFile(Path.GetFileName(f), File.ReadAllText(f))).ToList(),
            printed.ToString().ReplaceLineEndings("\n"));
    }

    /// <summary>The environment as the guides have it set up.</summary>
    private static string? ClientIdIn(string variable) => variable == ClientIdVariable ? ClientId : null;

    /// <summary>The C# samples that use the model of a document's command, compiled with it, and those of them that are statements.</summary>
    private async Task<(GeneratedAssembly Assembly, List<string> Statements)> CompiledAsync(string model)
    {
        var (files, _) = await ScaffoldAsync(Commands(model).First());
        var samples = SamplesUsing(model).Where(s => !IsGenerated(s, files)).ToList();
        var programs = samples.Where(s => s.Contains(CreatesContext, StringComparison.Ordinal)).ToList();
        var statements = samples.Where(s => !IsFile(s) && !programs.Contains(s))
            .Concat(programs.Select(p => p[(p.IndexOf(CreatesContext, StringComparison.Ordinal) + CreatesContext.Length)..]))
            .ToList();
        var assembly = GeneratedAssembly.Compile(
            files,
            [
                // What a new console application imports by itself.
                """
                global using System;
                global using System.Collections.Generic;
                global using System.IO;
                global using System.Linq;
                global using System.Net.Http;
                global using System.Threading;
                global using System.Threading.Tasks;
                """,
                // A sample need not have the XML comments the generated files are checked for.
                .. samples.Where(IsFile).Select((s, i) => $"#pragma warning disable CS1591\n{ModelOf(s, i)}"),
                WholeModel(samples.Count(IsFile)),
                .. programs.Select((p, i) => AsMethod($"WholeProgram{i}", p, "string[] args")),
                .. statements.Select((s, i) => AsMethod(
                    $"Sample{i}", $"{UsedByStatements}\n{s}", "SalesContext context, IListContextFactory<SalesContext> factory, HostApplicationBuilder builder")),
            ]);

        return (assembly, statements);
    }

    /// <summary>
    /// A sample that is a file, with what it adds to the model in a method of its own: each guide shows its own <c>OnModelCreatingPartial</c>, of which a
    /// class has only one.
    /// </summary>
    private static string ModelOf(string file, int number) =>
        file.Replace("partial void OnModelCreatingPartial(ListModelBuilder model)", $"static partial void AddToModel{number}(ListModelBuilder model)");

    /// <summary>The one <c>OnModelCreatingPartial</c>, with what every sample adds to the model.</summary>
    private static string WholeModel(int files) =>
        $$"""
        using SharePoint.Lists;

        namespace Contoso.Sales;

        public partial class SalesContext
        {
            partial void OnModelCreatingPartial(ListModelBuilder model)
            {
        {{string.Join('\n', Enumerable.Range(0, files).Select(i => $"        AddToModel{i}(model);"))}}
            }

        {{string.Join('\n', Enumerable.Range(0, files).Select(i => $"    static partial void AddToModel{i}(ListModelBuilder model);"))}}
        }
        """;

    /// <summary>Runs one of the samples that are statements, with a List Context and an application of its own.</summary>
    private static async Task RunAsync(GeneratedAssembly assembly, int sample, IListContextFactory<ListContext> factory)
    {
        await using var context = factory.Create();
        await (Task)assembly.Type($"Sample{sample}").GetMethod("RunAsync")!.Invoke(null, [context, factory, Host.CreateApplicationBuilder()])!;
    }

    /// <summary>
    /// The scaffolded List Context, registered for a fake SharePoint with Contoso's Sites, and one customer, one order and one shipment, of that,
    /// in Denmark. It binds the Sites itself.
    /// </summary>
    /// <param name="assembly">The generated files, compiled.</param>
    /// <param name="factory">What creates it.</param>
    /// <param name="orders">The Danish orders: one of chairs.</param>
    private static ServiceProvider Services(
        GeneratedAssembly assembly, out IListContextFactory<ListContext> factory, out FakeSharePointGateway.FakeList orders)
    {
        var gateway = new FakeSharePointGateway();
        FakeSharePointGateway.FakeList Add(string site, string list) =>
            gateway.AddList($"https://contoso.sharepoint.com/sites/{site}", new ListSchema(Guid.NewGuid(), list, ContosoSites.Columns[list]));

        Add("hub", "Lists/Products");
        orders = Add("sales-denmark", "Lists/Orders");
        orders.Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Chairs", ["Stage"] = "Planned", ["owshiddenversion"] = 1 }));
        foreach (var list in new[] { "Lists/Orders", "Lists/Customers", "Lists/Shipments", "Shared Documents" })
        {
            Add("sales-sweden", list);
        }

        Add("sales-denmark", "Shared Documents");
        Add("sales-denmark", "Lists/Customers").Rows.Add(new SharePointRow(7, new Dictionary<string, object?> { ["Title"] = "Fabrikam" }));
        Add("sales-denmark", "Lists/Shipments").Rows.Add(new SharePointRow(3, new Dictionary<string, object?>
        {
            ["Title"] = "Aarhus",
            ["Orders"] = new FieldValueCollection([new FieldLookupValue(1)]),
            ["owshiddenversion"] = 1,
        }));

        var contextType = assembly.Type("Contoso.Sales.SalesContext");
        var log = new RecordingLoggerProvider();
        var services = new ServiceCollection().AddSingleton(log).AddLogging(logging => logging.AddProvider(log));
        typeof(ListContextServiceCollectionExtensions)
            .GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Single(m => m.Name == nameof(ListContextServiceCollectionExtensions.AddListContext) && m.GetParameters().Length == 2)
            .MakeGenericMethod(contextType)
            .Invoke(null, [services, (Action<ListContextOptions>)(options => options.UseGateway(gateway.ForAnotherListContext))]);
        var provider = services.BuildServiceProvider();
        factory = (IListContextFactory<ListContext>)provider.GetRequiredService(typeof(IListContextFactory<>).MakeGenericType(contextType));
        return provider;
    }

    /// <summary>Statements, and the usings before them, as a method of a class of its own.</summary>
    private static string AsMethod(string className, string statements, string parameters)
    {
        var lines = statements.Split('\n');
        var usings = lines.TakeWhile(l => l.StartsWith("using ", StringComparison.Ordinal)).ToList();
        return $$"""
            {{string.Join('\n', usings.Distinct())}}

            internal static class {{className}}
            {
                public static async Task RunAsync({{parameters}})
                {
            {{string.Join('\n', lines.Skip(usings.Count))}}
                }
            }
            """;
    }

    /// <summary>Whether a sample shows part of a generated file, however far that is indented.</summary>
    private static bool IsGenerated(string sample, IEnumerable<ScaffoldedFile> files) =>
        files.Any(f => Unindented(f.Content).Contains(Unindented(sample), StringComparison.Ordinal));

    /// <summary>Whether a sample is a file of its own, rather than statements.</summary>
    private static bool IsFile(string sample) => $"\n{sample}".Contains("\nnamespace ", StringComparison.Ordinal);

    private static string Unindented(string code) => string.Join('\n', code.Split('\n').Select(l => l.Trim()));

    private static string Text(string document) => File.ReadAllText(Path.Combine(Repository, document)).ReplaceLineEndings("\n");

    private static IEnumerable<string> Samples(string document, string language) =>
        Sample().Matches(Text(document)).Where(m => m.Groups[1].Value == language).Select(m => m.Groups[2].Value);

    /// <summary>The C# samples that use the model of a document's command.</summary>
    private static List<string> SamplesUsing(string model) =>
        (model == Readme ? [Readme] : Guides).SelectMany(document => Samples(document, "csharp")).ToList();

    private static IEnumerable<string> Commands(string document) =>
        Samples(document, "sh").Where(s => s.StartsWith("dotnet listcontext scaffold", StringComparison.Ordinal));

    /// <summary>A command as it is typed, without the <c>\</c> of a shell, or PowerShell's backtick, that let it go on on the next line.</summary>
    private static string OnOneLine(string command) => GoesOn().Replace(command, " ");

    /// <summary>The options a text names, each once, in alphabetical order.</summary>
    private static IEnumerable<string> OptionsIn(string text) => Option().Matches(text).Select(m => m.Value).Distinct().Order(StringComparer.Ordinal);

    /// <summary>The links of a document that stay in the repository.</summary>
    private static IEnumerable<string> LinksIn(string document) =>
        Link().Matches(Sample().Replace(Text(document), "")).Select(m => m.Groups[1].Value).Where(l => !l.StartsWith("http", StringComparison.Ordinal));

    /// <summary>What GitHub calls a document's headings in links: in lower case, without punctuation, and with hyphens for spaces.</summary>
    private static IEnumerable<string> Anchors(string document) =>
        Heading().Matches(Sample().Replace(Text(document), "")).Select(m => Punctuation().Replace(m.Groups[1].Value.ToLowerInvariant(), "").Replace(' ', '-'));

    [GeneratedRegex(@"^```(\w+)\n(.*?)\n```$", RegexOptions.Multiline | RegexOptions.Singleline)]
    private static partial Regex Sample();

    [GeneratedRegex(@" [\\`]\n *")]
    private static partial Regex GoesOn();

    /// <summary>The List Context's section of a settings file, without the comma after it.</summary>
    [GeneratedRegex(@"^  ""SalesContext"": \{$.*?^  \}", RegexOptions.Multiline | RegexOptions.Singleline)]
    private static partial Regex Section();

    [GeneratedRegex("--[a-z]+(-[a-z]+)*")]
    private static partial Regex Option();

    [GeneratedRegex(@"\]\(([^)]+)\)")]
    private static partial Regex Link();

    [GeneratedRegex("^#+ (.+)$", RegexOptions.Multiline)]
    private static partial Regex Heading();

    [GeneratedRegex(@"[^\w\- ]")]
    private static partial Regex Punctuation();

    private static string ThisFolder([CallerFilePath] string path = "") => Path.GetDirectoryName(path)!;

    /// <summary>
    /// The Sites of the documents' example, with the Lists of the Playground's PnP templates: <c>Shared Documents</c> too, which is not scaffolded, but
    /// which the guide to files maps by hand.
    /// </summary>
    private sealed class ContosoSites : ISchemaReader
    {
        /// <summary>The Lists in the template of each kind of Site.</summary>
        private static readonly IReadOnlyDictionary<string, List<XElement>> Lists = new[] { "hub", "sales-denmark" }.ToDictionary(
            site => site,
            site => XDocument.Load(Path.Combine(Repository, Playground, "Templates", $"{site}.xml")).Descendants()
                .Where(element => element.Name.LocalName == "ListInstance")
                .ToList());

        /// <summary>The id of each List, by what a template calls it where a lookup points at it.</summary>
        private static readonly IReadOnlyDictionary<string, Guid> Ids =
            Lists.Values.SelectMany(lists => lists).ToDictionary(list => $"{{listid:{list.Attribute("Title")!.Value}}}", _ => Guid.NewGuid());

        /// <summary>The columns of each List, by its URL on its Site.</summary>
        public static readonly IReadOnlyDictionary<string, ColumnSchema[]> Columns = Lists.Values.SelectMany(lists => lists)
            .ToDictionary(list => list.Attribute("Url")!.Value, list => (ColumnSchema[])[ColumnItComesWith(list), .. list.Descendants("Field").Select(Column)]);

        private static bool IsLibrary(XElement list) => list.Attribute("TemplateType")!.Value == "101";

        private static ColumnSchema ColumnItComesWith(XElement list) =>
            IsLibrary(list) ? new("FileLeafRef", "Name", "Text") : new("Title", "Title", "Text") { Required = true };

        private static ColumnSchema Column(XElement field) =>
            new(field.Attribute("Name")!.Value, field.Attribute("DisplayName")!.Value, field.Attribute("Type")!.Value)
            {
                IsDateOnly = field.Attribute("Format")?.Value == "DateOnly",
                Choices = field.Descendants("CHOICE").Select(choice => choice.Value).ToList(),
                LookupList = field.Attribute("List") is { Value: var list } ? Ids[list] : null,
            };

        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<SiteList>>(Lists[site.AbsolutePath.EndsWith("hub", StringComparison.Ordinal) ? "hub" : "sales-denmark"]
                .Where(list => !IsLibrary(list))
                .Select(list => new SiteList(Ids[$"{{listid:{list.Attribute("Title")!.Value}}}"], list.Attribute("Url")!.Value))
                .ToList());

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<ListSchema>>(lists.Select(l => new ListSchema(l.Id, l.Url, Columns[l.Url])).ToList());
    }
}
