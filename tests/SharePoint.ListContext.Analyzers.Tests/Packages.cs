using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using System.Xml.Linq;

namespace SharePoint.Lists.Analyzers.Tests;

/// <summary>
/// The packages of this repository, opened. The build workflow gives the folder with those that it has packed, which a release puts on NuGet. Otherwise they are packed here, of what was
/// built for the tests.
/// </summary>
public sealed class Packages : IAsyncLifetime
{
    /// <summary>The environment variable for the folder with the packages.</summary>
    public const string Variable = "LISTCONTEXT_PACKAGES";

    /// <summary>The folder with the packages of the build workflow, or <c>null</c> if they are packed here.</summary>
    public static readonly string? OfTheWorkflow = Environment.GetEnvironmentVariable(Variable) is { Length: > 0 } folder ? folder : null;

    private readonly DirectoryInfo _temporary = Directory.CreateTempSubdirectory("listcontext-");

    private readonly Dictionary<string, Package> _packages = [];

    public IReadOnlyCollection<string> Ids => _packages.Keys;

    public Package this[string id] => _packages[id];

    public async Task InitializeAsync()
    {
        if (OfTheWorkflow is null)
        {
            await PackAsync("SharePoint.ListContext.slnx", _temporary.FullName, "--no-build");
        }

        foreach (var file in Directory.EnumerateFiles(OfTheWorkflow ?? _temporary.FullName, "*.nupkg"))
        {
            var package = new Package(ZipFile.OpenRead(file));
            _packages.Add(package.Value("id"), package);
        }
    }

    public Task DisposeAsync()
    {
        foreach (var package in _packages.Values)
        {
            package.Dispose();
        }

        _temporary.Delete(recursive: true);
        return Task.CompletedTask;
    }

    /// <summary>
    /// What is public has a check of its own, so it is not compared here. The version is a prerelease, since the tests may have one of PnP.Core, which a release cannot ask for.
    /// </summary>
    /// <param name="project">The path in the repository of what to pack.</param>
    /// <param name="folder">Where the packages go.</param>
    /// <param name="built">Where what is packed was built, or is to be.</param>
    public static async Task PackAsync(string project, string folder, params string[] built)
    {
        var configuration = typeof(Packages).Assembly.GetCustomAttribute<AssemblyConfigurationAttribute>()!.Configuration;
        using var pack = Process.Start(new ProcessStartInfo(
            "dotnet",
            [
                "pack", Path.Combine(Repository.Folder, project), .. built, "--configuration", configuration, "--output", folder,
                "-p:EnablePackageValidation=false", "-p:Version=99.0.0-test",

                // MSBuild's helpers would stay for the next build, and hold on to the output, which is read to its end here.
                "-nodeReuse:false",
            ])
        {
            RedirectStandardOutput = true,
        })!;
        var said = await pack.StandardOutput.ReadToEndAsync();
        await pack.WaitForExitAsync();
        Assert.True(pack.ExitCode == 0, said);
    }
}

public sealed class Package : IDisposable
{
    private readonly ZipArchive _file;

    private readonly XElement _says;

    public Package(ZipArchive file)
    {
        _file = file;
        using var nuspec = file.Entries.Single(entry => entry.FullName.EndsWith(".nuspec", StringComparison.Ordinal)).Open();
        _says = XDocument.Load(nuspec).Root!.Elements().Single();
    }

    /// <summary>The paths of the DLLs that this repository builds. A tool has those of PnP.Core and others beside them.</summary>
    public IEnumerable<string> OwnDlls => _file.Entries
        .Where(entry => entry.Name.StartsWith("SharePoint.ListContext", StringComparison.Ordinal) && entry.Name.EndsWith(".dll", StringComparison.Ordinal))
        .Select(entry => entry.FullName);

    /// <summary>The paths of the documentation that an editor shows of a DLL.</summary>
    public IEnumerable<string> Documentation => _file.Entries
        .Where(entry => entry.Name.StartsWith("SharePoint.ListContext", StringComparison.Ordinal) && entry.Name.EndsWith(".xml", StringComparison.Ordinal))
        .Select(entry => entry.FullName);

    /// <summary>What the package says of itself, such as its <c>description</c>, or empty if it does not say.</summary>
    public string Value(string name) => Element(name)?.Value ?? "";

    public XElement? Element(string name) => _says.Elements().SingleOrDefault(element => element.Name.LocalName == name);

    public byte[] Read(string path)
    {
        using var entry = _file.GetEntry(path)!.Open();
        using var bytes = new MemoryStream();
        entry.CopyTo(bytes);
        return bytes.ToArray();
    }

    public void Dispose() => _file.Dispose();
}
