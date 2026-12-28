using System.IO.Compression;
using System.Reflection;
using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;
using System.Runtime.Loader;
using System.Text;

namespace SharePoint.Lists.Analyzers.Tests;

/// <summary>What somebody gets who installs a package, and what NuGet shows of it. These tests run once, not for each framework: two could not pack at the same time.</summary>
public sealed class PackageTests(Packages packages) : IClassFixture<Packages>
{
    private const string Library = "SharePoint.ListContext";
    private const string Scaffolding = "SharePoint.ListContext.Scaffolding";
    private const string Tool = "SharePoint.ListContext.Tool";

    private const string Analyzer = "analyzers/dotnet/cs/SharePoint.ListContext.Analyzers.dll";

    private const string OnGitHub = "https://github.com/jeppesc11/entity-framework-sharepoint";

    /// <summary>Of the debug information that says where the source is, from the specification of Source Link.</summary>
    private static readonly Guid SourceLink = new("CC110556-A091-4D38-9FEC-25AB9A351A6A");

    [Fact]
    public void There_are_three_packages_and_each_has_a_description_of_its_own()
    {
        Assert.Equal([Library, Scaffolding, Tool], packages.Ids.Order(StringComparer.Ordinal));
        Assert.Equal(3, packages.Ids.Select(id => packages[id].Value("description")).Distinct().Count());
    }

    /// <summary>NuGet searches both. They say SharePoint Online since the library is for no other, and whose it is since the name does not.</summary>
    [Theory]
    [InlineData(Library, "SharePoint SharePointOnline Microsoft365 PnP LINQ CAML CSOM ORM")]
    [InlineData(Scaffolding, "SharePoint SharePointOnline Microsoft365 PnP scaffolding")]
    [InlineData(Tool, "SharePoint SharePointOnline Microsoft365 PnP scaffolding")]
    public void The_description_and_the_tags_have_the_words_to_find_a_package_by(string id, string tags)
    {
        Assert.Contains("SharePoint Online", packages[id].Value("description"));
        Assert.Contains("independent project, not affiliated with Microsoft", packages[id].Value("description"));
        Assert.Equal(tags, packages[id].Value("tags"));
    }

    [Theory]
    [InlineData(Library)]
    [InlineData(Scaffolding)]
    [InlineData(Tool)]
    public void A_package_names_the_repository_the_commit_and_its_release(string id)
    {
        var repository = packages[id].Element("repository")!;

        Assert.Equal("git", repository.Attribute("type")?.Value);
        Assert.Equal(OnGitHub, repository.Attribute("url")?.Value);
        Assert.Matches("^[0-9a-f]{40}$", repository.Attribute("commit")?.Value);
        Assert.Equal($"{OnGitHub}/releases/tag/v{packages[id].Value("version")}", packages[id].Value("releaseNotes"));
    }

    [Fact]
    public void The_package_of_the_library_has_the_analyzer_where_the_compiler_looks_and_depends_on_no_other_for_it()
    {
        Assert.Equal([Analyzer], packages[Library].OwnDlls.Where(path => path.Contains("Analyzers")));
        Assert.DoesNotContain("SharePoint.ListContext.Analyzers", packages[Library].Element("dependencies")!.ToString());
    }

    /// <summary>
    /// Such as in a temporary folder, or in one that all projects have in common. One that is left from another build may lie where a build is by default, so the version tells which it is.
    /// </summary>
    [Fact]
    public async Task The_analyzer_is_in_the_package_wherever_it_was_built()
    {
        var folder = Directory.CreateTempSubdirectory("listcontext-");
        try
        {
            await Packages.PackAsync($"src/{Library}", folder.FullName, "--artifacts-path", Path.Combine(folder.FullName, "built"));

            using var package = new Package(ZipFile.OpenRead(Assert.Single(folder.GetFiles("*.nupkg")).FullName));
            Assert.Equal([Analyzer], package.OwnDlls.Where(path => path.Contains("Analyzers")));
            Assert.Equal(new Version(99, 0, 0, 0), VersionOf(package.Read(Analyzer)));
        }
        finally
        {
            folder.Delete(recursive: true);
        }
    }

    private static Version VersionOf(byte[] dll)
    {
        using var image = new PEReader([.. dll]);
        return image.GetMetadataReader().GetAssemblyDefinition().Version;
    }

    [Theory]
    [InlineData(Library, 3)]
    [InlineData(Scaffolding, 2)]
    [InlineData(Tool, 4)]
    public void Every_DLL_of_ours_has_its_symbols_in_it(string id, int dlls)
    {
        Assert.Equal(dlls, packages[id].OwnDlls.Count());
        Assert.All(packages[id].OwnDlls, path => Assert.NotEmpty(new Symbols(packages[id].Read(path)).Files));
    }

    /// <summary>No one programs against the tool, and it holds a copy of the library that it is built on.</summary>
    [Theory]
    [InlineData(Library, 2)]
    [InlineData(Scaffolding, 2)]
    [InlineData(Tool, 0)]
    public void The_documentation_is_in_the_packages_of_the_libraries_and_not_in_that_of_the_tool(string id, int files) =>
        Assert.Equal(files, packages[id].Documentation.Count());

    /// <summary>What an application logs of an exception, and what its developer reports, then says where in the library it was. It takes no setting, and no file beside the DLL.</summary>
    [Fact]
    public void An_exception_from_inside_the_packed_library_has_the_file_and_the_line()
    {
        // Not deleted, since it is in use until the tests end. The next run writes over it.
        var alone = Directory.CreateDirectory(Path.Combine(AppContext.BaseDirectory, "packed")).FullName;
        var dll = Path.Combine(alone, $"{Library}.dll");
        File.WriteAllBytes(dll, packages[Library].Read($"lib/net10.0/{Library}.dll"));

        var options = new AssemblyLoadContext("An application").LoadFromAssemblyPath(dll).GetType(typeof(ListContextOptions).FullName!)!;
        var bind = options.GetMethod(nameof(ListContextOptions.BindSiteRole), [typeof(string), typeof(Uri)])!;
        var thrown = Assert.Throws<TargetInvocationException>(() => bind.Invoke(Activator.CreateInstance(options), ["", new Uri("https://contoso.sharepoint.com")])).InnerException!;

        Assert.Matches(@"ListContextOptions\.cs:line [1-9]", thrown.StackTrace);
    }

    /// <summary>A debugger takes the source from there. A clone may come from somewhere else than GitHub, so only the packages of the workflow lead to it.</summary>
    [WorkflowTheory]
    [InlineData(Library)]
    [InlineData(Scaffolding)]
    [InlineData(Tool)]
    public void The_symbols_lead_to_the_source_of_the_commit_on_GitHub(string id)
    {
        var commit = packages[id].Element("repository")!.Attribute("commit")!.Value;

        Assert.All(
            packages[id].OwnDlls,
            path => Assert.Matches($"\"/_/\\*\":\"https://raw\\.githubusercontent\\.com/[^/]+/[^/]+/{commit}/\\*\"", new Symbols(packages[id].Read(path)).SourceLink));
    }

    /// <summary>The compiler writes <c>/_/</c> for the folder of the repository, and <c>/_1/</c> and so on for others, if the build sets <c>ContinuousIntegrationBuild</c>.</summary>
    [WorkflowTheory]
    [InlineData(Library)]
    [InlineData(Scaffolding)]
    [InlineData(Tool)]
    public void No_DLL_of_ours_holds_a_path_of_the_machine_that_built_it(string id) =>
        Assert.All(packages[id].OwnDlls, path =>
        {
            var dll = packages[id].Read(path);
            var symbols = new Symbols(dll);

            Assert.All(symbols.Files, file => Assert.StartsWith("/_", file));
            Assert.Equal(Path.GetFileName(symbols.WrittenTo), symbols.WrittenTo);
            Assert.Equal(-1, dll.AsSpan().IndexOf(Encoding.UTF8.GetBytes(Repository.Folder)));
            Assert.Equal(-1, dll.AsSpan().IndexOf(Encoding.Unicode.GetBytes(Repository.Folder)));
        });

    /// <summary>What a DLL has in it for a debugger.</summary>
    private sealed class Symbols
    {
        public Symbols(byte[] dll)
        {
            using var image = new PEReader([.. dll]);
            var entries = image.ReadDebugDirectory();
            WrittenTo = image.ReadCodeViewDebugDirectoryData(entries.Single(entry => entry.Type is DebugDirectoryEntryType.CodeView)).Path;
            var embedded = entries.Where(entry => entry.Type is DebugDirectoryEntryType.EmbeddedPortablePdb).ToList();
            if (embedded.Count == 0)
            {
                return;
            }

            using var provider = image.ReadEmbeddedPortablePdbDebugDirectoryData(embedded.Single());
            var reader = provider.GetMetadataReader();
            Files = reader.Documents.Select(document => reader.GetString(reader.GetDocument(document).Name)).ToList();
            SourceLink = reader.CustomDebugInformation.Select(reader.GetCustomDebugInformation)
                .Where(information => reader.GetGuid(information.Kind) == PackageTests.SourceLink)
                .Select(information => Encoding.UTF8.GetString(reader.GetBlobBytes(information.Value)))
                .SingleOrDefault("");
        }

        /// <summary>The source files; none if the DLL has no symbols.</summary>
        public IReadOnlyList<string> Files { get; } = [];

        /// <summary>Where each of them is on the internet, as JSON; empty if it is not known.</summary>
        public string SourceLink { get; } = "";

        /// <summary>The path of the file that the compiler would have written them to.</summary>
        public string WrittenTo { get; }
    }
}

/// <summary>About how the build workflow builds, which is not how a developer does. Shows as skipped unless it gives its packages.</summary>
public sealed class WorkflowTheoryAttribute : TheoryAttribute
{
    public WorkflowTheoryAttribute()
    {
        if (Packages.OfTheWorkflow is null)
        {
            Skip = $"It is for the packages of the build workflow; set {Packages.Variable} to their folder to run it.";
        }
    }
}
