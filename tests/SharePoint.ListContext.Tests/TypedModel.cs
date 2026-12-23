using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public enum Stage
{
    Planned,
    Active,
    Closed,
}

/// <summary>An item with a column of every type the library writes, named as in the tenant suite's ItTyped.</summary>
public sealed class TypedItem
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>A Note column.</summary>
    public string? Body { get; set; }

    public double? Amount { get; set; }

    /// <summary>A Currency column.</summary>
    public decimal? Price { get; set; }

    /// <summary>An Integer column.</summary>
    public int? Quantity { get; set; }

    public bool? Done { get; set; }
    public DateTime? Due { get; set; }

    /// <summary>A Choice column.</summary>
    public Stage? Stage { get; set; }

    /// <summary>A MultiChoice column.</summary>
    public IReadOnlyList<string>? Tags { get; set; }

    /// <summary>The lookup column itEngagement, by id.</summary>
    public int? EngagementId { get; set; }

    public TypedEngagement? Engagement { get; set; }

    /// <summary>The multi-value lookup column itEngagements, by ids.</summary>
    public IReadOnlyList<int>? EngagementIds { get; set; }

    public IReadOnlyList<TypedEngagement>? Engagements { get; set; }
}

public sealed class TypedEngagement
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

public sealed class TypedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<TypedItem> Items { get; set; } = null!;
    public ListSet<TypedEngagement> Engagements { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<TypedEngagement>().ToList("Lists/Engagements").InSiteRole("CustomerSite");
        model.Entity<TypedItem>()
            .ToList("Lists/Typed")
            .InSiteRole("CustomerSite")
            .HasOne(t => t.Engagement).ViaLookup("itEngagement", t => t.EngagementId)
            .HasMany(t => t.Engagements).ViaLookup("itEngagements", t => t.EngagementIds);
    }
}

internal static class Typed
{
    public const string CustomerSiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    /// <summary>A fake serving the Typed List and the Engagements it looks up on the customer Site, with no rows.</summary>
    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Engagements").Column("Title", FieldType.Text);
        var list = gateway.AddList(CustomerSiteUrl, "Lists/Typed")
            .Column("Title", FieldType.Text)
            .Column("Body", FieldType.Note)
            .Column("Amount", FieldType.Number)
            .Column("Price", FieldType.Currency)
            .Column("Quantity", FieldType.Integer)
            .Column("Done", FieldType.Boolean)
            .Column("Due", FieldType.DateTime)
            .Column("Stage", FieldType.Choice, choices: ["Planned", "Active", "Closed"])
            .Column("Tags", FieldType.MultiChoice, choices: ["Red", "Green", "Blue"])
            .Column("itEngagement", FieldType.Lookup)
            .Column("itEngagements", FieldType.Lookup, allowsMultipleValues: true);
        return (gateway, list);
    }

    public static TypedContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));

    /// <summary>An item with a value in every column.</summary>
    public static TypedItem Full() => new()
    {
        Title = "All",
        Body = "line1\nline2",
        Amount = 1234.5,
        Price = 1234.56m,
        Quantity = 42,
        Done = true,
        Due = new DateTime(2026, 12, 21, 23, 59, 59, DateTimeKind.Utc),
        Stage = Tests.Stage.Active,
        Tags = ["Red", "Blue"],
        EngagementId = 2,
        EngagementIds = [1, 2],
    };
}
