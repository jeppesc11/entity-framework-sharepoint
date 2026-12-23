using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class ClientCustomer
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? City { get; set; }
}

public sealed class SiteUser
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Email { get; set; }
}

/// <summary>A Junction List: each item connects one user to one customer.</summary>
public sealed class UserCustomerRelation
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? UserId { get; set; }
    public SiteUser? User { get; set; }
    public int? CustomerId { get; set; }
    public ClientCustomer? Customer { get; set; }
}

public sealed class RelationsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<UserCustomerRelation> Relations { get; set; } = null!;
    public ListSet<ClientCustomer> Customers { get; set; } = null!;
    public ListSet<SiteUser> Users { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ClientCustomer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
        model.Entity<SiteUser>().ToList("Lists/SiteUsers").InSiteRole("CustomerSite");
        model.Entity<UserCustomerRelation>()
            .ToList("Lists/UsersCustomerRelations")
            .InSiteRole("CustomerSite")
            .HasOne(r => r.User).ViaLookup("RelationUser")
            .HasOne(r => r.Customer).ViaLookup("RelationCustomer");
    }
}

internal static class Relations
{
    public const string CustomerSiteUrl = Projects.CustomerSiteUrl;

    /// <summary>A lookup column's value as PnP.Core returns it: reading <c>LookupValue</c> of it throws, like on real results.</summary>
    public static IFieldLookupValue Lookup(int id) => new FieldLookupValue(id);

    /// <summary>An empty lookup column, as PnP.Core returns it: a lookup value with id -1, not null.</summary>
    public static IFieldLookupValue NoLookup() => new FieldLookupValue(-1);

    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Relations) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Customers")
            .Column("Title", FieldType.Text)
            .Column("City", FieldType.Text);
        gateway.AddList(CustomerSiteUrl, "Lists/SiteUsers")
            .Column("Title", FieldType.Text)
            .Column("Email", FieldType.Text);
        var relations = gateway.AddList(CustomerSiteUrl, "Lists/UsersCustomerRelations")
            .Column("Title", FieldType.Text)
            .Column("RelationUser", FieldType.Lookup)
            .Column("RelationCustomer", FieldType.Lookup);
        return (gateway, relations);
    }

    public static RelationsContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}
