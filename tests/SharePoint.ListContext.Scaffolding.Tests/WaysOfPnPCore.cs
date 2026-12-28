using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The table in the guide to files of what the library does not do, with PnP.Core's code for each, compiled as it stands there. The unit tests run it over a
/// stubbed connection, and the integration tests on a tenant.
/// </summary>
internal sealed class WaysOfPnPCore
{
    private const string Heading = "## What the library does not do\n";

    private readonly GeneratedAssembly _assembly;

    private WaysOfPnPCore(GeneratedAssembly assembly, IReadOnlyList<string> all)
    {
        _assembly = assembly;
        All = all;
    }

    /// <summary>The code of each row, from the top.</summary>
    public IReadOnlyList<string> All { get; }

    /// <summary>Compiles the code of every row, with the names that the guide says it has.</summary>
    public static WaysOfPnPCore Compile()
    {
        var text = Guides.Text(Guides.Files);
        var section = text[text.IndexOf(Heading, StringComparison.Ordinal)..];
        var all = section.Split('\n').Where(line => line.StartsWith("| ", StringComparison.Ordinal)).Skip(1).Select(row => row.Split('|')[2].Trim().Trim('`')).ToList();
        return new WaysOfPnPCore(
            GeneratedAssembly.Compile(
                NewApplication.Web(Guides.PackagesIn(Guides.Text(Guides.Readme))),
                [],
                [NewApplication.ForEveryFile(NewApplication.ConsoleUsings), .. all.Select(AsMethod)]),
            all);
    }

    /// <summary>Runs the code of one row.</summary>
    /// <param name="way">The code.</param>
    /// <param name="list">The List.</param>
    /// <param name="order">An item of it.</param>
    /// <param name="ann">The id of a person on the Site.</param>
    /// <param name="created">When the item is to have been made.</param>
    /// <param name="termId">The id of a term that the column <c>Topics</c> can have.</param>
    /// <param name="content">The content of a file.</param>
    public Task RunAsync(string way, IList list, IListItem order, int ann, DateTime created, Guid termId, Stream content) =>
        (Task)_assembly.Type($"Way{All.ToList().IndexOf(way)}").GetMethod("RunAsync")!.Invoke(null, [list, order, ann, created, termId, content])!;

    private static string AsMethod(string way, int number) =>
        $$"""
        using PnP.Core.Model.SharePoint;

        internal static class Way{{number}}
        {
            public static async Task RunAsync(IList list, IListItem order, int ann, DateTime created, Guid termId, Stream content)
            {
                {{way}}
            }
        }
        """;
}
