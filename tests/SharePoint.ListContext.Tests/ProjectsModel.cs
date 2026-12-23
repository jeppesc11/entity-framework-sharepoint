using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class ProjectRequest
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int Budget { get; set; }
    public decimal? Cost { get; set; }
    public DateTime Deadline { get; set; }
    public bool Approved { get; set; }
}

public sealed class ProjectsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ProjectRequest> ProjectRequests { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ProjectRequest>()
            .ToList("Lists/ProjectRequests")
            .InSiteRole("CustomerSite");
}

internal static class Projects
{
    public const string CustomerSiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    /// <summary>A fake serving the ProjectRequests List on the customer Site, with its schema and no rows.</summary>
    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(CustomerSiteUrl, "Lists/ProjectRequests")
            .Column("Title", FieldType.Text)
            .Column("Budget", FieldType.Number)
            .Column("Cost", FieldType.Currency)
            .Column("Deadline", FieldType.DateTime)
            .Column("Approved", FieldType.Boolean);
        return (gateway, list);
    }

    public static ProjectsContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}
