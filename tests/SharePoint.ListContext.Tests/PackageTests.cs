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
                "SharePoint.Lists.IIncludableQueryable`2",
                "SharePoint.Lists.IListContextFactory`1",
                "SharePoint.Lists.IListQueryable`1",
                "SharePoint.Lists.IOrderedListQueryable`1",
                "SharePoint.Lists.ListContext",
                "SharePoint.Lists.ListContextOptions",
                "SharePoint.Lists.ListModelBuilder",
                "SharePoint.Lists.ListQueryableExtensions",
                "SharePoint.Lists.ListScope",
                "SharePoint.Lists.ListSet`1",
                "SharePoint.Lists.ListViewThresholdException",
                "SharePoint.Lists.QueryPlan",
                "SharePoint.Lists.QueryPlanStep",
                "SharePoint.Lists.QueryPlanStepKind",
                "SharePoint.Lists.ReferenceNavigationBuilder`2",
                "SharePoint.Lists.SaveChangesException",
                "SharePoint.Lists.SharePointError",
            },
            exported);
    }
}
