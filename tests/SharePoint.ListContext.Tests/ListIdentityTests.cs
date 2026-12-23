using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

public sealed class ListIdentityTests
{
    [Fact]
    public async Task A_List_identified_by_title_resolves_through_the_gateway_by_title()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tasks2019", title: "Employee Tasks")
            .Column("Title", FieldType.Text)
            .Row(9, ("Title", "Onboard"));
        await using var context = new TitledListContext(Options(gateway));

        var task = Assert.Single(await context.Tasks.ToListAsync());

        Assert.Equal("Onboard", task.Title);
        var resolved = Assert.Single(Assert.Single(gateway.ResolveRequests).Lists);
        Assert.Equal(ListIdentityKind.Title, resolved.Kind);
        Assert.Equal("Employee Tasks", resolved.Value);
    }

    [Fact]
    public async Task The_Query_Plan_shows_that_a_List_is_identified_by_title()
    {
        await using var context = new TitledListContext(Options(new FakeSharePointGateway()));

        var plan = await context.Tasks.ToQueryPlanAsync();

        Assert.Equal("title 'Employee Tasks'", Assert.Single(plan.Steps).List);
        Assert.Contains("title 'Employee Tasks'", plan.ToString());
    }

    [Fact]
    public async Task A_List_identified_by_URL_resolves_by_URL_and_the_Query_Plan_shows_the_URL()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.Equal("Lists/ProjectRequests", Assert.Single((await context.ProjectRequests.ToQueryPlanAsync()).Steps).List);
        await context.ProjectRequests.ToListAsync();

        Assert.Equal(ListIdentityKind.Url, Assert.Single(Assert.Single(gateway.ResolveRequests).Lists).Kind);
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway);

    public sealed class EmployeeTask
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    private sealed class TitledListContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<EmployeeTask> Tasks { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<EmployeeTask>()
                .ToListWithTitle("Employee Tasks")
                .InSiteRole("CustomerSite");
    }
}
