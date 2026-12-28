namespace SharePoint.Lists.Benchmarks;

public sealed class Buyer
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>A choice, which SharePoint brings along through no join.</summary>
    public string? Segment { get; set; }
}

public sealed class Sale
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>One of a few, whom many sales share.</summary>
    public int? RegularId { get; set; }
    public Buyer? Regular { get; set; }

    /// <summary>A buyer that no other sale has.</summary>
    public int? SingleId { get; set; }
    public Buyer? Single { get; set; }
}

public sealed class Article
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

public sealed class Basket
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public List<Article> Articles { get; set; } = [];
}

/// <summary>An item that a run has added.</summary>
public sealed class AddedItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public double? Amount { get; set; }
    public string? Stage { get; set; }
}

/// <summary>An item that is updated in every round. Each side has its own, so that none finds the work done by the one before it.</summary>
public sealed class UpdatedItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Side { get; set; }
    public double? Number { get; set; }
    public double? Amount { get; set; }
    public string? Stage { get; set; }
}

/// <summary>The List Context over the Lists that the benchmark makes itself, on a Site of its own.</summary>
public sealed class OwnContext(ListContextOptions options) : ListContext(options)
{
    public const string SiteRole = "Benchmark";

    public ListSet<Buyer> Buyers => Set<Buyer>();
    public ListSet<Sale> Sales => Set<Sale>();
    public ListSet<Article> Articles => Set<Article>();
    public ListSet<Basket> Baskets => Set<Basket>();
    public ListSet<WideItem> Wide => Set<WideItem>();
    public ListSet<AddedItem> Added => Set<AddedItem>();
    public ListSet<UpdatedItem> Updated => Set<UpdatedItem>();

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<Buyer>().ToList(OwnLists.Buyers).InSiteRole(SiteRole);
        model.Entity<Sale>()
            .ToList(OwnLists.Sales)
            .InSiteRole(SiteRole)
            .HasOne(s => s.Regular).ViaLookup("RegularBuyer")
            .HasOne(s => s.Single).ViaLookup("SingleBuyer");
        model.Entity<Article>().ToList(OwnLists.Articles).InSiteRole(SiteRole);
        model.Entity<Basket>().ToList(OwnLists.Baskets).InSiteRole(SiteRole).HasMany(b => b.Articles).ViaLookup("BasketArticles");
        model.Entity<WideItem>().ToList(OwnLists.Wide).InSiteRole(SiteRole);
        model.Entity<AddedItem>().ToList(OwnLists.Added).InSiteRole(SiteRole);
        model.Entity<UpdatedItem>().ToList(OwnLists.Updated).InSiteRole(SiteRole);
    }
}
