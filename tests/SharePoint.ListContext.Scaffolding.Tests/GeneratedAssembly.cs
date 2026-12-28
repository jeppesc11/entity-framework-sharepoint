using System.Reflection;
using System.Runtime.Loader;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// Generated files compiled as a developer's project would compile them at its strictest: nullable on, XML comments
/// checked, every warning an error, no implicit usings, and the C# version .NET 8 projects default to.
/// </summary>
public sealed class GeneratedAssembly
{
    /// <summary>
    /// What <c>Directory.Build.props</c> lets through as well when the tests get another version of PnP.Core than the library's: members that it has made obsolete. The guides' samples are
    /// for the library's own version too, where they have to be set.
    /// </summary>
    private static readonly KeyValuePair<string, ReportDiagnostic>[] ObsoleteInAnotherPnPCore =
#if ANOTHER_PNP_CORE
        [new("CS0612", ReportDiagnostic.Suppress), new("CS0618", ReportDiagnostic.Suppress)];
#else
        [];
#endif

    private readonly Assembly _assembly;

    private GeneratedAssembly(Assembly assembly) => _assembly = assembly;

    /// <summary>Compiles the files, together with any <paramref name="handWritten"/> code, and loads the result.</summary>
    /// <exception cref="InvalidOperationException">The code does not compile without warnings.</exception>
    public static GeneratedAssembly Compile(IEnumerable<ScaffoldedFile> files, params string[] handWritten) =>
        Compile(((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator), files, handWritten);

    /// <summary>The same, with only the assemblies that an application has. It is a program if some of the code is statements outside of a class.</summary>
    /// <exception cref="InvalidOperationException">The code does not compile without warnings.</exception>
    internal static GeneratedAssembly Compile(NewApplication application, IEnumerable<ScaffoldedFile> files, params string[] handWritten) =>
        Compile(application.References, files, handWritten);

    private static GeneratedAssembly Compile(IEnumerable<string> references, IEnumerable<ScaffoldedFile> files, string[] handWritten)
    {
        var parse = new CSharpParseOptions(LanguageVersion.CSharp12, DocumentationMode.Diagnose);
        var trees = files.Select(f => CSharpSyntaxTree.ParseText(f.Content, parse, f.Name))
            .Concat(handWritten.Select((code, i) => CSharpSyntaxTree.ParseText(code, parse, $"HandWritten{i}.cs")))
            .ToList();
        var isProgram = trees.Any(t => t.GetCompilationUnitRoot().Members.Any(m => m is GlobalStatementSyntax));

        // The .NET SDK turns the first two off for every project: a reference in a newer version than another reference asks for.
        KeyValuePair<string, ReportDiagnostic>[] turnedOff = [new("CS1701", ReportDiagnostic.Suppress), new("CS1702", ReportDiagnostic.Suppress), .. ObsoleteInAnotherPnPCore];
        var compilation = CSharpCompilation.Create(
            $"Generated_{Guid.NewGuid():N}",
            trees,
            references.Select(path => MetadataReference.CreateFromFile(path)),
            new CSharpCompilationOptions(isProgram ? OutputKind.ConsoleApplication : OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable)
                .WithWarningLevel(9999)
                .WithSpecificDiagnosticOptions(turnedOff));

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
