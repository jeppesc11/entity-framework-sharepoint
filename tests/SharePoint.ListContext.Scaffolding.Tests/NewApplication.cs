using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>A project as <c>dotnet new</c> makes it, once some packages are added to it: what code has there that nobody told its author about.</summary>
internal sealed class NewApplication
{
    private static readonly IReadOnlyDictionary<string, string> Assemblies = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!)
        .Split(Path.PathSeparator)
        .DistinctBy(path => Path.GetFileNameWithoutExtension(path)) // The runtime names its core library twice.
        .ToDictionary(path => Path.GetFileNameWithoutExtension(path));

    private NewApplication(IReadOnlyList<string> usings, IEnumerable<Type> frameworks, IEnumerable<string> packages)
    {
        Usings = usings;
        var found = frameworks
            .SelectMany(type => Directory.GetFiles(Path.GetDirectoryName(type.Assembly.Location)!, "*.dll"))
            .Select(path => Path.GetFileNameWithoutExtension(path))
            .Where(Assemblies.ContainsKey) // Some of the files are not .NET's own.
            .ToHashSet();

        // A package has an assembly of its name, and depends on the packages of those that it refers to. So they come with it, and nothing else does.
        var coming = new Queue<string>(packages);
        while (coming.TryDequeue(out var name))
        {
            if (found.Add(name))
            {
                ReferredToBy(name).Where(Assemblies.ContainsKey).ToList().ForEach(coming.Enqueue);
            }
        }

        References = found.Select(name => Assemblies.TryGetValue(name, out var path) ? path : throw new InvalidOperationException($"The tests do not have the package {name}.")).ToList();
    }

    /// <summary>The <c>using</c> lines that the .NET SDK gives every file of a console application (its <c>Microsoft.NET.Sdk.CSharp.props</c>).</summary>
    public static IReadOnlyList<string> ConsoleUsings { get; } =
        Using("System", "System.Collections.Generic", "System.IO", "System.Linq", "System.Net.Http", "System.Threading", "System.Threading.Tasks");

    /// <summary>Those that it gives every file of a web application (its <c>Sdk.Server.props</c> too).</summary>
    public static IReadOnlyList<string> WebUsings { get; } =
    [
        .. ConsoleUsings,
        .. Using(
            "System.Net.Http.Json", "Microsoft.AspNetCore.Builder", "Microsoft.AspNetCore.Hosting", "Microsoft.AspNetCore.Http", "Microsoft.AspNetCore.Routing",
            "Microsoft.Extensions.Configuration", "Microsoft.Extensions.DependencyInjection", "Microsoft.Extensions.Hosting", "Microsoft.Extensions.Logging"),
    ];

    /// <summary>The <c>using</c> lines that every file has without showing them.</summary>
    public IReadOnlyList<string> Usings { get; }

    /// <summary>The paths of the assemblies that its code can use.</summary>
    public IReadOnlyList<string> References { get; }

    public static NewApplication Console(IEnumerable<string> packages) => new(ConsoleUsings, [typeof(object)], packages);

    public static NewApplication Web(IEnumerable<string> packages) => new(WebUsings, [typeof(object), typeof(Microsoft.AspNetCore.Http.HttpContext)], packages);

    /// <summary>Builds the application of its <c>Program.cs</c> and the files that were scaffolded in its folder.</summary>
    /// <exception cref="InvalidOperationException">It does not build without warnings.</exception>
    public void Build(IEnumerable<ScaffoldedFile> files, string program) =>
        GeneratedAssembly.Compile(this, files, ForEveryFile(Usings), program);

    /// <summary>The file that gives these <c>using</c> lines to every other file.</summary>
    public static string ForEveryFile(IEnumerable<string> usings) => string.Join('\n', usings.Select(line => $"global {line}"));

    private static IReadOnlyList<string> Using(params string[] namespaces) => namespaces.Select(name => $"using {name};").ToList();

    private static List<string> ReferredToBy(string assembly)
    {
        if (!Assemblies.TryGetValue(assembly, out var path))
        {
            return [];
        }

        using var file = new PEReader(File.OpenRead(path));
        var metadata = file.GetMetadataReader();
        return metadata.AssemblyReferences.Select(reference => metadata.GetString(metadata.GetAssemblyReference(reference).Name)).ToList();
    }
}
