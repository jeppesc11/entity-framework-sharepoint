using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public enum AccountTier
{
    Bronze,
    Silver,
    Gold,
}

public sealed class SalesRegion
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>A Referenced Entity with columns that travel through a Server Join (Text, Number, DateTime, Currency) and columns that do not.</summary>
public sealed class Account
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>A string property on a multi-line text (Note) column: not a Projectable Column.</summary>
    public string? Notes { get; set; }

    public double? Revenue { get; set; }
    public DateTime? Since { get; set; }
    public decimal? Balance { get; set; }
    public AccountTier Tier { get; set; }
    public int? RegionId { get; set; }
    public SalesRegion? Region { get; set; }
}

public sealed class SalesOrder
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? AccountId { get; set; }
    public Account? Account { get; set; }
}

public sealed class AccountsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<SalesOrder> Orders { get; set; } = null!;
    public ListSet<Account> Accounts { get; set; } = null!;
    public ListSet<SalesRegion> Regions { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<SalesRegion>().ToList("Lists/Regions").InSiteRole("CustomerSite");
        model.Entity<Account>()
            .ToList("Lists/Accounts")
            .InSiteRole("CustomerSite")
            .HasOne(a => a.Region).ViaLookup("AccountRegion");
        model.Entity<SalesOrder>()
            .ToList("Lists/Orders")
            .InSiteRole("CustomerSite")
            .HasOne(o => o.Account).ViaLookup("OrderAccount");
    }
}

internal static class Accounts
{
    public const string CustomerSiteUrl = Projects.CustomerSiteUrl;

    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Orders, FakeSharePointGateway.FakeList Accounts) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Regions").Column("Title", FieldType.Text);
        var accounts = gateway.AddList(CustomerSiteUrl, "Lists/Accounts")
            .Column("Title", FieldType.Text)
            .Column("Notes", FieldType.Note)
            .Column("Revenue", FieldType.Number)
            .Column("Since", FieldType.DateTime)
            .Column("Balance", FieldType.Currency)
            .Column("Tier", FieldType.Choice)
            .Column("AccountRegion", FieldType.Lookup);
        var orders = gateway.AddList(CustomerSiteUrl, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("OrderAccount", FieldType.Lookup);
        return (gateway, orders, accounts);
    }

    public static AccountsContext Context(FakeSharePointGateway gateway, ListContextOptions? options = null) =>
        new((options ?? new ListContextOptions())
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}
