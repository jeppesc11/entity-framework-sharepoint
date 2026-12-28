using System.Reflection;
using System.Text.Json;

namespace SharePoint.Lists.Tests;

public sealed class PackageTests
{
    [Fact]
    public void The_public_surface_is_ListContext_ListSet_their_configuration_types_the_save_outcome_types_and_DI_registration()
    {
        var exported = typeof(ListContext).Assembly.GetExportedTypes()
            .Select(t => t.FullName)
            .Order()
            .ToArray();

        Assert.Equal(
            new[]
            {
                "Microsoft.Extensions.DependencyInjection.ListContextServiceCollectionExtensions",
                "SharePoint.Lists.ChangeKind",
                "SharePoint.Lists.ChangeOutcome",
                "SharePoint.Lists.ChangeResult",
                "SharePoint.Lists.CollectionNavigationBuilder`2",
                "SharePoint.Lists.EntityTypeBuilder`1",
                "SharePoint.Lists.HyperlinkValue",
                "SharePoint.Lists.IIncludableQueryable`2",
                "SharePoint.Lists.IListContextFactory`1",
                "SharePoint.Lists.IListQueryable`1",
                "SharePoint.Lists.IListQueryableBase`1",
                "SharePoint.Lists.InvalidChangeException",
                "SharePoint.Lists.IOrderedListQueryable`1",
                "SharePoint.Lists.IUnsupportedGroupJoin`1",
                "SharePoint.Lists.ListContext",
                "SharePoint.Lists.ListContextOptions",
                "SharePoint.Lists.ListModelBuilder",
                "SharePoint.Lists.ListQueryableExtensions",
                "SharePoint.Lists.ListScope",
                "SharePoint.Lists.ListSet`1",
                "SharePoint.Lists.ListViewThresholdException",
                "SharePoint.Lists.LookupItemValue",
                "SharePoint.Lists.ModelDeviation",
                "SharePoint.Lists.QueryPlan",
                "SharePoint.Lists.QueryPlanStep",
                "SharePoint.Lists.QueryPlanStepKind",
                "SharePoint.Lists.ReferenceNavigationBuilder`2",
                "SharePoint.Lists.SaveChangesException",
                "SharePoint.Lists.SharePointError",
                "SharePoint.Lists.TermValue",
                "SharePoint.Lists.ThrottledException",
                "SharePoint.Lists.UnsupportedQueryableExtensions",
                "SharePoint.Lists.UnsupportedSetters`1",
            },
            exported);
    }

    /// <summary>What an application catches, its own tests have to be able to throw.</summary>
    [Fact]
    public void Every_public_exception_has_a_public_constructor()
    {
        var exceptions = typeof(ListContext).Assembly.GetExportedTypes().Where(type => type.IsAssignableTo(typeof(Exception))).ToList();

        Assert.NotEmpty(exceptions);
        Assert.All(exceptions, type => Assert.NotEmpty(type.GetConstructors()));
    }

    /// <summary>It names Entity Framework, which does track changes, and whoever finds the package reads it before anything else.</summary>
    [Fact]
    public void The_description_on_NuGet_says_that_changes_are_not_tracked() =>
        Assert.Contains("Changes are not tracked", typeof(ListContext).Assembly.GetCustomAttribute<AssemblyDescriptionAttribute>()!.Description);

    /// <summary>
    /// PnP.Core brings them along, but another version of it can bring older ones, or none (ADR 0001). An application would then end where the library first uses one.
    /// </summary>
    [Fact]
    public void The_package_asks_for_every_package_whose_types_the_library_uses()
    {
        // An assembly that does not lie with .NET's own comes from a package, which is called the same.
        var dotnet = Path.GetDirectoryName(typeof(object).Assembly.Location)!;
        var used = typeof(ListContext).Assembly.GetReferencedAssemblies()
            .Select(assembly => assembly.Name!)
            .Where(name => !File.Exists(Path.Combine(dotnet, $"{name}.dll")));

        Assert.Empty(used.Except(AskedFor()));
    }

    /// <summary>
    /// Every application that takes the library gets these. So the library knows the handlers of <c>Microsoft.Extensions.Http.Resilience</c> by name (ADR 0001).
    /// </summary>
    [Fact]
    public void The_package_asks_for_PnP_Core_and_five_of_Microsofts_packages_and_for_no_other() =>
        Assert.Equal(
            [
                "Microsoft.Extensions.Configuration.Abstractions",
                "Microsoft.Extensions.DependencyInjection.Abstractions",
                "Microsoft.Extensions.Http",
                "Microsoft.Extensions.Logging.Abstractions",
                "Microsoft.Extensions.Options",
                "PnP.Core",
            ],
            AskedFor().Order(StringComparer.Ordinal));

    /// <summary>What the library's package asks for, for the framework that the tests run on. .NET lists it in a file next to them.</summary>
    private static IReadOnlyList<string> AskedFor()
    {
        using var file = JsonDocument.Parse(File.ReadAllText(Path.ChangeExtension(typeof(PackageTests).Assembly.Location, "deps.json")));
        var library = file.RootElement.GetProperty("targets").EnumerateObject().Single().Value.EnumerateObject()
            .Single(package => package.Name.StartsWith("SharePoint.ListContext/", StringComparison.Ordinal));
        return library.Value.GetProperty("dependencies").EnumerateObject().Select(package => package.Name).ToList();
    }
}
