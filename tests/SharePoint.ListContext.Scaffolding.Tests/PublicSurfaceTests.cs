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
}
