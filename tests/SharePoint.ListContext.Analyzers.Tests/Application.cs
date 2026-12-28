using System.Collections.Immutable;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Diagnostics;

namespace SharePoint.Lists.Analyzers.Tests;

/// <summary>What the build of an application warns of.</summary>
/// <param name="Id">The number of the warning.</param>
/// <param name="At">The code that it points at.</param>
/// <param name="Message">What it says.</param>
internal sealed record BuildWarning(string Id, string At, string Message);

/// <summary>An application that has the library's package, compiled as its build does it: with the analyzer that comes in the package.</summary>
internal static class Application
{
    /// <summary>The application's own classes, as the tool scaffolds them.</summary>
    private const string Model = """
        using System;
        using System.Collections.Generic;
        using PnP.Core.Model.SharePoint;
        using SharePoint.Lists;

        namespace Contoso.Sales;

        public partial class Order
        {
            public int Id { get; set; }
            public string? Title { get; set; }
            public DateTime? DueDate { get; set; }
            public string? Stage { get; set; }
            public double? Total { get; set; }
            public int? CustomerId { get; set; }
            public Customer? Customer { get; set; }
            public bool IsLate { get; set; } // No column: see Ignore.
            public string? ProductNumber { get; set; } // Never written: see HasReadOnlyColumn.
            public int? Version { get; set; }
            public List<string>? Tags { get; set; }
            public HyperlinkValue? Link { get; set; }
            public TermValue? Category { get; set; }
            public List<LookupItemValue>? Carriers { get; set; }
            public DateTime? Created { get; set; }
            public DateTime? Modified { get; set; }
            public IFieldUserValue? Author { get; set; }
            public IFieldUserValue? Editor { get; set; }
            internal bool IsSelected { get; set; }
            public string? this[string column] { get => null; set { } }

            public void Close() => Stage = "Closed";
        }

        public partial class Customer
        {
            public int Id { get; set; }
            public string? Title { get; set; }
            public string? City { get; set; }
            public List<Order>? Orders { get; set; }
        }

        public partial class SalesContext(ListContextOptions options) : ListContext(options)
        {
            public ListSet<Order> Orders { get; set; } = null!;
            public ListSet<Customer> Customers { get; set; } = null!;

            protected override void OnModelCreating(ListModelBuilder model)
            {
                model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales").HasOne(o => o.Customer).ViaLookup("Customer", o => o.CustomerId);
                model.Entity<Order>().Ignore(o => o.IsLate).HasReadOnlyColumn(o => o.ProductNumber).HasVersion(o => o.Version);
                model.Entity<Contoso.Sales.Customer>().HasReadOnlyColumn(c => c.Title);
                model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales");
            }
        }
        """;

    /// <summary>What a new console application imports by itself.</summary>
    private const string Usings = """
        global using System;
        global using System.Collections.Generic;
        global using System.Linq;
        global using System.Threading;
        global using System.Threading.Tasks;
        global using Contoso.Sales;
        global using SharePoint.Lists;
        """;

    private static readonly CSharpParseOptions Language = new(LanguageVersion.Latest);

    private static readonly IReadOnlyList<MetadataReference> References = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!)
        .Split(Path.PathSeparator)
        .Select(path => MetadataReference.CreateFromFile(path))
        .ToList();

    /// <summary>What the build warns of in a method of the application's with these statements. It has a List Context, <c>context</c>.</summary>
    public static Task<IReadOnlyList<BuildWarning>> WarningsInAsync(string statements) =>
        WarningsOfAsync($$"""
            internal class OrderService(SalesContext context)
            {
                public async Task RunAsync(int id, string stage)
                {
            {{statements}}
                }
            }
            """);

    /// <summary>What the build warns of in a file of the application's.</summary>
    public static Task<IReadOnlyList<BuildWarning>> WarningsOfAsync(string file) => WarningsAsync(Project("Contoso.Sales", References, Usings, Model, file));

    /// <summary>What the build warns of in a project that has only this file, and gets the application's classes and its model from another project.</summary>
    public static Task<IReadOnlyList<BuildWarning>> WarningsOfAnotherProjectAsync(string file) =>
        WarningsAsync(Project("Contoso.Web", [.. References, Project("Contoso.Sales", References, Model).ToMetadataReference()], Usings, file));

    private static CSharpCompilation Project(string name, IEnumerable<MetadataReference> references, params string[] files)
    {
        var project = CSharpCompilation.Create(
            name,
            files.Select(code => CSharpSyntaxTree.ParseText(code, Language)),
            references,
            new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable, allowUnsafe: true));
        Assert.Empty(project.GetDiagnostics().Where(problem => problem.Severity == DiagnosticSeverity.Error));
        return project;
    }

    private static async Task<IReadOnlyList<BuildWarning>> WarningsAsync(CSharpCompilation project)
    {
        var warnings = await project.WithAnalyzers([new ForgottenUpdateAnalyzer()]).GetAnalyzerDiagnosticsAsync();
        return warnings.Select(warning => new BuildWarning(warning.Id, TextAt(warning.Location), warning.GetMessage())).ToList();
    }

    private static string TextAt(Location location) => location.SourceTree!.GetText().ToString(location.SourceSpan);
}
