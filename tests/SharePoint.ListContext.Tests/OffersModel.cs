using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>An offer of several products of the <see cref="Catalog"/>, each of which leads on: to one supplier, and to several categories.</summary>
public sealed class Offer
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>Their ids are in no property.</summary>
    public List<Product>? Products { get; set; }
    public int? MainProductId { get; set; }
    public Product? MainProduct { get; set; }
}

public sealed class OffersContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Offer> Offers { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
        model.Entity<Supplier>().ToList("Lists/Suppliers").InSiteRole("CustomerSite");
        model.Entity<Product>().ToList("Lists/Products").InSiteRole("CustomerSite")
            .HasMany(p => p.Categories).ViaLookup("ProductCategories")
            .HasOne(p => p.Supplier).ViaLookup("ProductSupplier");
        model.Entity<Offer>().ToList("Lists/Offers").InSiteRole("CustomerSite")
            .HasMany(o => o.Products).ViaLookup("OfferProducts")
            .HasOne(o => o.MainProduct).ViaLookup("MainProduct");
    }
}

internal static class Offers
{
    /// <summary>
    /// Offers 1 and 2, of products 5 (Saw, from supplier 9, in categories 11 and 10) and 6 (Rake, from none, in none), the second of which has both and
    /// Saw as its main product, and offer 3 of nothing.
    /// </summary>
    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Offers, FakeSharePointGateway.FakeList Products, FakeSharePointGateway.FakeList Categories) Fake()
    {
        var (gateway, products, categories) = Catalog.Fake();
        categories.Row(10, ("Title", "Tools"), ("Rank", 1d)).Row(11, ("Title", "Garden"), ("Rank", 2d));
        products
            .Row(5,
                ("Title", "Saw"), ("ProductCategories", Catalog.Lookups(11, 10)), ("ProductSupplier", Relations.Lookup(9)),
                ("Supplier_Title", new Projected(9, "Acme")))
            .Row(6, ("Title", "Rake"), ("ProductCategories", Catalog.Lookups()), ("ProductSupplier", Relations.NoLookup()));
        var offers = gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Offers")
            .Column("Title", FieldType.Text)
            .Column("OfferProducts", FieldType.Lookup, allowsMultipleValues: true)
            .Column("MainProduct", FieldType.Lookup)
            .Row(1, ("Title", "Spring"), ("OfferProducts", Catalog.Lookups(5)), ("MainProduct", Relations.NoLookup()))
            .Row(2, ("Title", "Summer"), ("OfferProducts", Catalog.Lookups(6, 5)), ("MainProduct", Relations.Lookup(5)), ("MainProduct_Title", new Projected(5, "Saw")))
            .Row(3, ("Title", "Autumn"), ("OfferProducts", Catalog.Lookups()), ("MainProduct", Relations.NoLookup()));
        return (gateway, offers, products, categories);
    }

    public static OffersContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Catalog.CustomerSiteUrl)).UseGateway(gateway));
}
