using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class ProductCategory
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>A multi-line text (Note) column.</summary>
    public string? Notes { get; set; }

    public double? Rank { get; set; }
}

public sealed class Supplier
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>An Entity with a multi-value lookup (<see cref="Categories"/>) and a single-value lookup (<see cref="Supplier"/>).</summary>
public sealed class Product
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public List<int>? CategoryIds { get; set; }
    public List<ProductCategory>? Categories { get; set; }
    public int? SupplierId { get; set; }
    public Supplier? Supplier { get; set; }
}

public sealed class CatalogContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Product> Products { get; set; } = null!;
    public ListSet<ProductCategory> Categories { get; set; } = null!;
    public ListSet<Supplier> Suppliers { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
        model.Entity<Supplier>().ToList("Lists/Suppliers").InSiteRole("CustomerSite");
        model.Entity<Product>()
            .ToList("Lists/Products")
            .InSiteRole("CustomerSite")
            .HasMany(p => p.Categories).ViaLookup("ProductCategories")
            .HasOne(p => p.Supplier).ViaLookup("ProductSupplier");
    }
}

internal static class Catalog
{
    public const string CustomerSiteUrl = Projects.CustomerSiteUrl;

    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Products, FakeSharePointGateway.FakeList Categories) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var categories = gateway.AddList(CustomerSiteUrl, "Lists/Categories")
            .Column("Title", FieldType.Text)
            .Column("Notes", FieldType.Note)
            .Column("Rank", FieldType.Number);
        gateway.AddList(CustomerSiteUrl, "Lists/Suppliers").Column("Title", FieldType.Text);
        var products = gateway.AddList(CustomerSiteUrl, "Lists/Products")
            .Column("Title", FieldType.Text)
            .Column("ProductCategories", FieldType.Lookup, allowsMultipleValues: true)
            .Column("ProductSupplier", FieldType.Lookup);
        return (gateway, products, categories);
    }

    /// <summary>A multi-value lookup column's value as PnP.Core returns it: a collection of lookup values, empty when nothing is referenced.</summary>
    public static IFieldValueCollection Lookups(params int[] ids) =>
        new FieldValueCollection(ids.Select(id => (IFieldValue)new FieldLookupValue(id)));

    public static CatalogContext Context(FakeSharePointGateway gateway, ListContextOptions? options = null) =>
        new((options ?? new ListContextOptions())
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}
