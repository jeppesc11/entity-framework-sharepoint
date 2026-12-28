using System.Diagnostics;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>What the scaffolding library's package promises (ADR 0006). Everything else is internal, and may change.</summary>
public sealed partial class PublicSurfaceTests
{
    [Fact]
    public void The_public_surface_is_the_Scaffolder_what_it_takes_what_it_gives_and_its_exception()
    {
        var exported = typeof(Scaffolder).Assembly.GetExportedTypes()
            .Select(t => t.FullName)
            .Order(StringComparer.Ordinal);

        Assert.Equal(
            new[]
            {
                "SharePoint.Lists.Scaffolding.RequestedList",
                "SharePoint.Lists.Scaffolding.RequestedSite",
                "SharePoint.Lists.Scaffolding.ScaffoldOptions",
                "SharePoint.Lists.Scaffolding.ScaffoldedCode",
                "SharePoint.Lists.Scaffolding.ScaffoldedFile",
                "SharePoint.Lists.Scaffolding.Scaffolder",
                "SharePoint.Lists.Scaffolding.ScaffoldingException",
            },
            exported);
    }

    /// <summary>What a program catches, its own tests have to be able to throw.</summary>
    [Fact]
    public void Every_public_exception_has_a_public_constructor()
    {
        var exceptions = typeof(Scaffolder).Assembly.GetExportedTypes().Where(type => type.IsAssignableTo(typeof(Exception))).ToList();

        Assert.NotEmpty(exceptions);
        Assert.All(exceptions, type => Assert.NotEmpty(type.GetConstructors()));
    }

    /// <summary>
    /// The names of the types, here and in the tests of the main library, do not tell what is in them. .NET compares that with the last release, and says nothing if it is turned
    /// off, or has nothing to compare with.
    /// </summary>
    [Theory]
    [InlineData("SharePoint.ListContext")]
    [InlineData("SharePoint.ListContext.Scaffolding")]
    public async Task What_is_in_the_types_of_a_library_is_compared_with_its_last_release_when_it_is_packed(string library)
    {
        var project = Path.Combine(Guides.Repository, "src", library);
        using var msbuild = Process.Start(new ProcessStartInfo("dotnet", ["msbuild", project, "-getProperty:EnablePackageValidation,PackageValidationBaselineVersion"])
        {
            RedirectStandardOutput = true,
        })!;
        using var printed = JsonDocument.Parse(await msbuild.StandardOutput.ReadToEndAsync());

        var properties = printed.RootElement.GetProperty("Properties");
        Assert.Equal("true", properties.GetProperty("EnablePackageValidation").GetString());
        Assert.NotEqual("", properties.GetProperty("PackageValidationBaselineVersion").GetString());
    }

    /// <summary>A developer reads it in the editor, and the packages have no ADR to look in. A comment on something internal may name one.</summary>
    [Theory]
    [InlineData(typeof(ListContext))]
    [InlineData(typeof(Scaffolder))]
    public void What_is_public_gives_its_reasons_itself_and_names_no_ADR(Type inLibrary)
    {
        var library = inLibrary.Assembly.Location;
        var documented = XDocument.Load(Path.ChangeExtension(library, "xml")).Descendants("member").ToList();
        var dotnet = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator);
        var compilation = CSharpCompilation.Create(
            "Reader",
            references: dotnet.Append(library).Distinct().Select(path => MetadataReference.CreateFromFile(path)),
            options: new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, metadataImportOptions: MetadataImportOptions.All));

        Assert.Contains(documented, member => IsPublic(NameOf(member), compilation));
        var namesAnAdr = documented.Where(member => Adr().IsMatch(member.ToString())).Select(NameOf);
        Assert.Equal([], namesAnAdr.Where(name => IsPublic(name, compilation)));
    }

    /// <summary>By the name that the documentation has for it, such as <c>M:SharePoint.Lists.ListContext.Dispose</c>. An application may derive from a type, so what is protected counts.</summary>
    private static bool IsPublic(string name, Compilation compilation)
    {
        var symbol = DocumentationCommentId.GetFirstSymbolForDeclarationId(name, compilation);
        Assert.True(symbol is not null, $"The library has no {name}.");
        for (; symbol is not null and not INamespaceSymbol; symbol = symbol.ContainingSymbol)
        {
            if (symbol.DeclaredAccessibility is not (Accessibility.Public or Accessibility.Protected or Accessibility.ProtectedOrInternal))
            {
                return false;
            }
        }

        return true;
    }

    private static string NameOf(XElement member) => member.Attribute("name")!.Value;

    [GeneratedRegex(@"\bADRs?\b|\badr/")]
    private static partial Regex Adr();
}
