using System.Reflection;
using System.Runtime.Loader;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// Generated files compiled as a developer's project would compile them at its strictest: nullable on, XML comments
/// checked, every warning an error, no implicit usings, and the C# version .NET 8 projects default to.
/// </summary>
public sealed class GeneratedAssembly
{
    private readonly Assembly _assembly;

    private GeneratedAssembly(Assembly assembly) => _assembly = assembly;

    /// <summary>Compiles the files, together with any <paramref name="handWritten"/> code, and loads the result.</summary>
    /// <exception cref="InvalidOperationException">The code does not compile without warnings.</exception>
    public static GeneratedAssembly Compile(IEnumerable<ScaffoldedFile> files, params string[] handWritten)
    {
        var parse = new CSharpParseOptions(LanguageVersion.CSharp12, DocumentationMode.Diagnose);
        var trees = files.Select(f => CSharpSyntaxTree.ParseText(f.Content, parse, f.Name))
            .Concat(handWritten.Select((code, i) => CSharpSyntaxTree.ParseText(code, parse, $"HandWritten{i}.cs")))
            .ToList();
        var references = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!)
            .Split(Path.PathSeparator)
            .Select(path => MetadataReference.CreateFromFile(path));
        var compilation = CSharpCompilation.Create(
            $"Generated_{Guid.NewGuid():N}",
            trees,
            references,
            new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable)
                .WithWarningLevel(9999)

                // The .NET SDK turns these off for every project: a reference in a newer version than another reference asks for.
                .WithSpecificDiagnosticOptions([new("CS1701", ReportDiagnostic.Suppress), new("CS1702", ReportDiagnostic.Suppress)]));

        using var image = new MemoryStream();
        using var documentation = new MemoryStream();
        var problems = compilation.Emit(image, xmlDocumentationStream: documentation).Diagnostics
            .Where(d => d.Severity >= DiagnosticSeverity.Warning)
            .ToList();
        if (problems.Count > 0)
        {
            throw new InvalidOperationException(
                "The generated code does not compile without warnings:" + Environment.NewLine +
                string.Join(Environment.NewLine, problems) + Environment.NewLine +
                string.Join(Environment.NewLine, trees.Select(t => $"--- {t.FilePath}{Environment.NewLine}{t}")));
        }

        image.Position = 0;
        return new GeneratedAssembly(AssemblyLoadContext.Default.LoadFromStream(image));
    }

    /// <summary>The full names of the generated public types.</summary>
    public IEnumerable<string> PublicTypes => _assembly.GetExportedTypes().Select(t => t.FullName!);

    /// <summary>A type of the generated code, by its full name.</summary>
    public Type Type(string fullName) => _assembly.GetType(fullName, throwOnError: true)!;

    /// <summary>A generated List Context, created with these options.</summary>
    public ListContext CreateContext(string fullName, ListContextOptions options) =>
        (ListContext)Activator.CreateInstance(Type(fullName), options)!;

    /// <summary>Runs <c>Program.RunAsync(context)</c> of the hand-written code: a developer's code using the generated model.</summary>
    public Task<object> RunAsync(ListContext context) =>
        (Task<object>)Type("Program").GetMethod("RunAsync")!.Invoke(null, [context])!;
}
