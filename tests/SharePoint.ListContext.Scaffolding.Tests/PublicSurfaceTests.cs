using System.Diagnostics;
using System.Text.Json;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>What the scaffolding library's package promises (ADR 0006). Everything else is internal, and may change.</summary>
public sealed class PublicSurfaceTests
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
}
