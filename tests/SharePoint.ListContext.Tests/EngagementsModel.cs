using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>A client on the hub Site, identified across Sites by its client number.</summary>
public sealed class HubClient
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ClientNumber { get; set; }
    public double? Revenue { get; set; }
}

/// <summary>A ledger account on the hub Site, identified across Sites by a whole number held in a Number column.</summary>
public sealed class LedgerAccount
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int LedgerNumber { get; set; }
}

/// <summary>An engagement on a customer Site, pointing at hub items by key values, not by lookup columns.</summary>
public sealed class Engagement
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ClientNumber { get; set; }
    public HubClient? Client { get; set; }
    public int? LedgerNumber { get; set; }
    public LedgerAccount? Ledger { get; set; }
}

public sealed class EngagementsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Engagement> Engagements { get; set; } = null!;
    public ListSet<HubClient> Clients { get; set; } = null!;
    public ListSet<LedgerAccount> Ledger { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<HubClient>().ToList("Lists/Clients").InSiteRole("Hub");
        model.Entity<LedgerAccount>().ToList("Lists/LedgerAccounts").InSiteRole("Hub");
        model.Entity<Engagement>()
            .ToList("Lists/Engagements")
            .InSiteRole("CustomerSite")
            .HasOne(e => e.Client).ViaKey(e => e.ClientNumber, c => c.ClientNumber)
            .HasOne(e => e.Ledger).ViaKey(e => e.LedgerNumber, l => l.LedgerNumber);
    }
}

internal static class Engagements
{
    public const string HubUrl = Portal.HubUrl;
    public static readonly string CustomerSiteUrl = Portal.CustomerSiteUrl(1);

    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Engagements, FakeSharePointGateway.FakeList Clients, FakeSharePointGateway.FakeList Ledger) Fake(
        string language = "English")
    {
        var gateway = new FakeSharePointGateway();
        var clients = gateway.AddList(HubUrl, "Lists/Clients")
            .Column("Title", FieldType.Text)
            .Column("ClientNumber", FieldType.Text)
            .Column("Revenue", FieldType.Number);
        var ledger = gateway.AddList(HubUrl, "Lists/LedgerAccounts")
            .Column("Title", FieldType.Text)
            .Column("LedgerNumber", FieldType.Number);
        var engagements = gateway.AddList(CustomerSiteUrl, "Lists/Engagements")
            .Column("Title", FieldType.Text)
            .Column("ClientNumber", FieldType.Text)
            .Column("LedgerNumber", FieldType.Number);
        clients.AreOneText = engagements.AreOneText = SharePointText.In(language).Equals;
        return (gateway, engagements, clients, ledger);
    }

    public static EngagementsContext Context(FakeSharePointGateway gateway, ListContextOptions? options = null) =>
        new((options ?? new ListContextOptions())
            .BindSiteRole("Hub", new Uri(HubUrl))
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}
