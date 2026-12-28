namespace SharePoint.Lists.Tests;

public sealed class QueryPlanTests
{
    [Fact]
    public async Task ToQueryPlanAsync_names_the_Site_the_List_and_the_CAML_without_running_the_query()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.ToQueryPlanAsync();

        var step = Assert.Single(plan.Steps);
        Assert.Equal("CustomerSite", step.SiteRole);
        Assert.Equal(new Uri(Projects.CustomerSiteUrl), step.Site);
        Assert.Equal("Lists/ProjectRequests", step.List);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Budget" /><FieldRef Name="Cost" /><FieldRef Name="Deadline" /><FieldRef Name="Approved" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task The_Query_Plan_text_names_the_Site_the_List_and_the_CAML()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var text = (await context.ProjectRequests.ToQueryPlanAsync()).ToString();

        Assert.Contains(Projects.CustomerSiteUrl, text);
        Assert.Contains("Lists/ProjectRequests", text);
        Assert.Contains("<View Scope=\"Recursive\"><ViewFields>", text);
    }

    [Fact]
    public async Task An_untranslatable_operator_throws_before_any_CAML_query_is_sent()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.ProjectRequests.AsQueryable().Skip(1).AsListQueryable().ToListAsync());

        Assert.Contains("Skip", error.Message);
        Assert.Contains("ProjectRequest", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Synchronous_enumeration_is_not_supported()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.Throws<NotSupportedException>(() => context.ProjectRequests.ToList());
        Assert.Empty(gateway.Requests);
    }
}
