using Microsoft.Extensions.Hosting;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>The C# samples of the README or of the guides, compiled together with the files that their command scaffolds, so that they can be run.</summary>
internal sealed class GuideSamples
{
    /// <summary>The end of the statement in a program after which it has a List Context.</summary>
    public const string CreatesContext = "await using var context = factory.Create();";

    /// <summary>The query that the README begins with, up to what runs it. The guide to alternatives has it too, and what to do for it without the library.</summary>
    public static string FirstQueryOfTheReadme { get; } = Guides.Samples(Guides.Readme, "csharp").First().Split(".ToListAsync();")[0].TrimEnd();

    /// <summary>
    /// What is done with orders in Lists that are called something else, for which the guide to several Sites has a class: the first order of a customer is put off until 2027, and the customer gets another.
    /// No other order may be due as late.
    /// </summary>
    public const string ReadsAndSavesOrders = """
        var newYear = new DateTime(2027, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        var order = await context.Orders.Include(o => o.Customer).Where(o => o.DueDate < newYear && o.Customer!.Title == "Fabrikam").OrderBy(o => o.Id).FirstAsync();
        Console.WriteLine($"{order.Title} for {order.Customer!.Title}, due {order.DueDate:yyyy-MM-dd}");
        order.DueDate = new DateTime(2027, 3, 1, 9, 0, 0, DateTimeKind.Utc);
        context.Orders.Update(order, o => o.DueDate);
        context.Orders.Add(new Order { Title = "Lamps", DueDate = new DateTime(2027, 4, 1, 9, 0, 0, DateTimeKind.Utc), CustomerId = order.CustomerId });
        await context.SaveChangesAsync();
        var late = await context.Orders.Where(o => o.DueDate >= newYear && o.CustomerId == order.CustomerId).OrderBy(o => o.DueDate).ToListAsync();
        late.ForEach(o => Console.WriteLine($"{o.Title}, due {o.DueDate:yyyy-MM-dd}"));
        """;

    private const string Context = "global::Contoso.Sales.SalesContext context";

    /// <summary>The line of a sample that is a file of a test project, which <c>dotnet new xunit</c> gives the packages of xUnit.</summary>
    private const string UsesXunit = "using Xunit;";

    /// <summary>The line of the sample that turns on the traces, for which the guide to production has the packages to add.</summary>
    private const string UsesOpenTelemetry = "using OpenTelemetry.Trace;";

    private GuideSamples(GeneratedAssembly assembly, IReadOnlyList<string> statements)
    {
        Assembly = assembly;
        Statements = statements;
    }

    public GeneratedAssembly Assembly { get; }

    /// <summary>The samples that are statements, in the order they come in: those of a program are what it does with its List Context.</summary>
    public IReadOnlyList<string> Statements { get; }

    /// <summary>
    /// Compiles the samples that use the model of a document's command, with only what the text says: the packages of the README, those of xUnit if a sample is a test, and the <c>using</c> lines that a
    /// sample shows or that are named for all of them. A program is an application of its own, so only what it does with its List Context is compiled here.
    /// </summary>
    /// <param name="model">The document.</param>
    /// <param name="files">What its command wrote.</param>
    /// <param name="samples">The samples; <c>null</c> for those of the document as they stand.</param>
    /// <param name="andThen">What follows a sample's own statements, such as what prints what they found.</param>
    public static GuideSamples Compile(
        string model, IReadOnlyList<ScaffoldedFile> files, IReadOnlyList<string>? samples = null, Func<string, string>? andThen = null)
    {
        var own = (samples ?? Guides.SamplesUsing(model)).Where(s => !IsGenerated(s, files)).ToList();
        var programs = own.Where(s => s.Contains(CreatesContext, StringComparison.Ordinal)).ToList();
        var statements = own.Where(s => !IsFile(s) && !programs.Contains(s))
            .Concat(programs.Select(p => p[(p.IndexOf(CreatesContext, StringComparison.Ordinal) + CreatesContext.Length)..]))
            .ToList();
        var assembly = GeneratedAssembly.Compile(
            NewApplication.Web(
            [
                .. Guides.PackagesIn(Guides.Text(Guides.Readme)),
                .. AnyIsUsing(UsesXunit) ? ["xunit.core", "xunit.assert"] : Array.Empty<string>(),
                .. AnyIsUsing(UsesOpenTelemetry) ? Guides.PackagesIn(Guides.Text(Guides.Production)) : [],
            ]),
            files,
            [
                NewApplication.ForEveryFile(NewApplication.ConsoleUsings),
                // A sample need not have the XML comments the generated files are checked for.
                .. own.Where(IsFile).Select((s, i) => $"#pragma warning disable CS1591\n{ModelOf(s, i)}"),
                WholeModel(own.Count(IsFile)),
                .. statements.Select((s, i) => AsMethod(
                    $"Sample{i}",
                    [.. Guides.UsingsWith(model), .. HasBuilder(s) ? NewApplication.WebUsings : []],
                    $"{s}\n{andThen?.Invoke(s)}",
                    "Task",
                    $"{Context}, global::SharePoint.Lists.IListContextFactory<global::Contoso.Sales.SalesContext> factory, global::Microsoft.Extensions.Hosting.HostApplicationBuilder builder")),
            ]);

        return new GuideSamples(assembly, statements);

        bool AnyIsUsing(string line) => own.Any(sample => Guides.Parts(sample).Usings.Contains(line));
    }

    /// <summary>
    /// Statements that return something, with the <c>using</c> lines that a sample of the guides can have without showing them, as what
    /// <see cref="GeneratedAssembly.RunAsync"/> runs.
    /// </summary>
    public static string AsProgram(string statements) =>
        AsMethod("Program", [.. NewApplication.ConsoleUsings, .. Guides.UsingsWith(Guides.Scaffolding)], statements, "Task<object>", Context);

    /// <summary>
    /// The sample of the guide to saving that makes two orders and then their shipment, where the title of the lamps is too long for SharePoint. It corrects
    /// what was refused and goes on with the sample from the save that failed. It prints which order it was, how many shipments more there were then, and what there is more in the end.
    /// </summary>
    public static string StoppedHalfway()
    {
        const string save = "await context.SaveChangesAsync();";
        var sample = Guides.Samples(Guides.Saving, "csharp").Single(s => s.Contains("OrdersIds = [desks.Id, lamps.Id]", StringComparison.Ordinal));
        var fromSave = sample.IndexOf(save, StringComparison.Ordinal);
        return $$"""
            var ordersBefore = (await context.Orders.ToListAsync()).Count;
            var shipmentsBefore = (await context.Shipments.ToListAsync()).Count;
            {{sample[..fromSave]}}
            lamps.Title = new string('x', 300);
            try
            {
                {{save}}
            }
            catch (SaveChangesException failure)
            {
                var refused = (Order)failure.Changes.Single(c => c.Outcome == ChangeOutcome.Failed).Entity;
                Console.WriteLine($"Refused: {(refused == lamps ? "the lamps" : refused.Title)}");
                Console.WriteLine($"Shipments: {(await context.Shipments.ToListAsync()).Count - shipmentsBefore}");
                refused.Title = "Lamps";
            }

            {{sample[fromSave..]}}
            var shipment = (await context.Shipments.Include(s => s.Orders).ToListAsync()).MaxBy(s => s.Id)!;
            Console.WriteLine($"Shipments: {(await context.Shipments.ToListAsync()).Count - shipmentsBefore}, with {string.Join(" and ", shipment.Orders!.Select(o => o.Title))}");
            Console.WriteLine($"Orders: {(await context.Orders.ToListAsync()).Count - ordersBefore}");
            """;
    }

    /// <summary>What <see cref="StoppedHalfway"/> prints.</summary>
    public const string PrintedByStoppedHalfway = "Refused: the lamps\nShipments: 0\nShipments: 1, with Desks and Lamps\nOrders: 2\n";

    /// <summary>Runs one of the statements, with a List Context of its own, and gives what it prints.</summary>
    /// <remarks>The console is the process's: no two may run at the same time, and what other tests print meanwhile is among it.</remarks>
    /// <param name="statements">The statements.</param>
    /// <param name="factory">What creates the List Context.</param>
    /// <param name="application">The application that they register services in; <c>null</c> for one of their own.</param>
    public async Task<string> RunAsync(string statements, IListContextFactory<ListContext> factory, HostApplicationBuilder? application = null)
    {
        var console = Console.Out;
        var printed = new StringWriter();
        Console.SetOut(printed);
        try
        {
            await using var context = factory.Create();
            var sample = Assembly.Type($"Sample{Statements.ToList().IndexOf(statements)}");
            await (Task)sample.GetMethod("RunAsync")!.Invoke(null, [context, factory, application ?? Host.CreateApplicationBuilder()])!;
        }
        finally
        {
            Console.SetOut(console);
        }

        return printed.ToString().ReplaceLineEndings("\n");
    }

    /// <summary>The one of the statements that has these words in it.</summary>
    public string StatementsWith(string words) => Statements.Single(s => s.Contains(words, StringComparison.Ordinal));

    /// <summary>Whether a sample shows part of a generated file, however far that is indented.</summary>
    public static bool IsGenerated(string sample, IEnumerable<ScaffoldedFile> files) =>
        files.Any(f => Unindented(f.Content).Contains(Unindented(sample), StringComparison.Ordinal));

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

    /// <summary>Statements, and the usings before them, as a method of a class of its own. It names its own types in full, so that no sample gets by on usings of it.</summary>
    private static string AsMethod(string className, IEnumerable<string> usings, string sample, string returns, string parameters)
    {
        var (shown, statements) = Guides.Parts(sample);
        return $$"""
            {{string.Join('\n', usings.Concat(shown).Distinct())}}

            internal static class {{className}}
            {
                public static async {{returns}} RunAsync({{parameters}})
                {
            {{statements}}
                }
            }
            """;
    }

    /// <summary>Whether a sample registers services in the builder of its application, which a new web application has and a new console application has not.</summary>
    private static bool HasBuilder(string statements) => statements.Contains("builder.", StringComparison.Ordinal);

    /// <summary>Whether a sample is a file of its own, rather than statements.</summary>
    private static bool IsFile(string sample) => $"\n{sample}".Contains("\nnamespace ", StringComparison.Ordinal);

    private static string Unindented(string code) => string.Join('\n', code.Split('\n').Select(l => l.Trim()));
}
