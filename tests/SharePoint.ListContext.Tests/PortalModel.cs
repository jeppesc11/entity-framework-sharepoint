using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class Customer
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>A model with a fixed Site Role (Hub) and a varying one (CustomerSite).</summary>
public sealed class PortalContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Customer> Customers { get; set; } = null!;

    public ListSet<ProjectRequest> ProjectRequests { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<Customer>()
            .ToList("Lists/Customers")
            .InSiteRole("Hub");
        model.Entity<ProjectRequest>()
            .ToList("Lists/ProjectRequests")
            .InSiteRole("CustomerSite");
    }
}

internal static class Portal
{
    public const string HubUrl = "https://contoso.sharepoint.com/sites/hub";

    public static string CustomerSiteUrl(int number) => $"https://contoso.sharepoint.com/sites/customer-{number}";

    /// <summary>A fake serving the Customers List on the hub and the ProjectRequests List on the given customer Sites.</summary>
    public static FakeSharePointGateway Fake(params int[] customerSites)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(HubUrl, "Lists/Customers")
            .Column("Title", FieldType.Text)
            .Row(1, ("Title", "Contoso"));
        foreach (var number in customerSites)
        {
            gateway.AddList(CustomerSiteUrl(number), "Lists/ProjectRequests")
                .Column("Title", FieldType.Text)
                .Column("Budget", FieldType.Number)
                .Column("Cost", FieldType.Currency)
                .Column("Deadline", FieldType.DateTime)
                .Column("Approved", FieldType.Boolean)
                .Row(number, ("Title", $"Request {number}"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        }

        return gateway;
    }

    public static PortalContext Context(FakeSharePointGateway gateway, int customerSite = 1, TimeProvider? clock = null) =>
        new(new ListContextOptions()
            .BindSiteRole("Hub", new Uri(HubUrl))
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl(customerSite)))
            .UseGateway(gateway)
            .UseClock(clock ?? TimeProvider.System));
}
