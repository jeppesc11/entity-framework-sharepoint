using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>An order whose navigations write the ids and the key that they go by, so that the two never disagree.</summary>
public sealed class WritingOrder
{
    private WritingCustomer? _customer;
    private StockItem? _item;
    private IReadOnlyList<StockItem>? _extras;

    public int Id { get; set; }
    public string? Title { get; set; }
    public int? CustomerId { get; set; }

    public WritingCustomer? Customer
    {
        get => _customer;
        set => (_customer, CustomerId) = (value, value?.Id);
    }

    public int? ItemNumber { get; set; }

    public StockItem? Item
    {
        get => _item;
        set => (_item, ItemNumber) = (value, value?.Number);
    }

    public IReadOnlyList<int>? ExtraIds { get; set; }

    public IReadOnlyList<StockItem>? Extras
    {
        get => _extras;
        set => (_extras, ExtraIds) = (value, value?.Select(extra => extra.Id).ToArray());
    }
}

public sealed class WritingCustomer
{
    private WritingCustomer? _parent;

    public int Id { get; set; }
    public string? City { get; set; }
    public string? Level { get; set; }
    public int? ParentId { get; set; }

    public WritingCustomer? Parent
    {
        get => _parent;
        set => (_parent, ParentId) = (value, value?.Id);
    }
}

/// <summary>An order whose ids and key empty the navigations that go by them, since what those hold is no longer what they name.</summary>
public sealed class EmptyingOrder
{
    private int? _customerId;
    private LookupItemValue? _customerShown;
    private int? _itemNumber;
    private IReadOnlyList<int>? _extraIds;

    public int Id { get; set; }
    public string? Title { get; set; }

    public int? CustomerId
    {
        get => _customerId;
        set => (_customerId, Customer) = (value, null);
    }

    /// <summary>The same lookup, as its id and what it shows.</summary>
    public LookupItemValue? CustomerShown
    {
        get => _customerShown;
        set => (_customerShown, Customer) = (value, null);
    }

    public EmptyingCustomer? Customer { get; set; }

    public int? ItemNumber
    {
        get => _itemNumber;
        set => (_itemNumber, Item) = (value, null);
    }

    public StockItem? Item { get; set; }

    /// <summary>A copy, as a class gives that lets nobody else change its list.</summary>
    public IReadOnlyList<int>? ExtraIds
    {
        get => _extraIds;
        set => (_extraIds, Extras) = (value?.ToArray(), null);
    }

    public IReadOnlyList<StockItem>? Extras { get; set; }
    public int? ReplacedId { get; set; }
    public EmptyingOrder? Replaced { get; set; }
}

public sealed class EmptyingCustomer
{
    private int? _parentId;

    public int Id { get; set; }
    public string? City { get; set; }
    public string? Level { get; set; }

    public int? ParentId
    {
        get => _parentId;
        set => (_parentId, Parent) = (value, null);
    }

    public EmptyingCustomer? Parent { get; set; }
}

/// <summary>An order with a customer that nobody may read before it is included, as Entity Framework's documentation has it, and with a date from the beginning.</summary>
public sealed class ThrowingOrder
{
    public static readonly DateTime FirstDue = new(2027, 1, 1);

    private ThrowingCustomer? _customer;

    public int Id { get; set; }
    public DateTime Due { get; set; } = FirstDue;
    public int? CustomerId { get; set; }

    public ThrowingCustomer Customer
    {
        get => _customer ?? throw new InvalidOperationException("Include the customer.");
        set => _customer = value;
    }
}

public sealed class ThrowingCustomer
{
    private ThrowingCustomer? _parent;

    public int Id { get; set; }
    public string? City { get; set; }
    public int? ParentId { get; set; }

    public ThrowingCustomer Parent
    {
        get => _parent ?? throw new InvalidOperationException("Include the parent.");
        set => _parent = value;
    }
}

/// <summary>An order whose customer may not be read before it is included, and writes the id.</summary>
public sealed class KeepingOrder
{
    private StockItem? _item;
    private ThrowingCustomer? _customer;

    public int Id { get; set; }
    public int Version { get; set; }
    public int? CustomerId { get; set; }
    public int? ItemNumber { get; set; }

    public ThrowingCustomer Customer
    {
        get => _customer ?? throw new InvalidOperationException("Include the customer.");
        set => (_customer, CustomerId) = (value, value?.Id);
    }

    public StockItem Item
    {
        get => _item ?? throw new InvalidOperationException("Include the item.");
        set => (_item, ItemNumber) = (value, value?.Number);
    }
}

/// <summary>An order whose customer may not be read before it is included, and takes no <c>null</c>.</summary>
public sealed class DemandingOrder
{
    private ThrowingCustomer? _customer;

    public int Id { get; set; }
    public int? CustomerId { get; set; }

    public ThrowingCustomer Customer
    {
        get => _customer ?? throw new InvalidOperationException("Include the customer.");
        set => _customer = value ?? throw new ArgumentNullException(nameof(value));
    }
}

/// <summary>An order that makes itself a customer when it is asked for one that it does not have.</summary>
public sealed class MakingOrder
{
    private StockItem? _item;

    public int Id { get; set; }
    public int? ItemNumber { get; set; }

    public StockItem Item
    {
        get => _item ??= new StockItem();
        set => _item = value;
    }

    public bool HasItem() => _item is not null;
}

public sealed class StockItem
{
    public int Id { get; set; }
    public string? Name { get; set; }
    public int? Number { get; set; }
}

/// <summary>The Lists of the orders, read by the classes whose navigations write the ids.</summary>
public sealed class WritingContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<WritingOrder> Orders { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<StockItem>().ToList("Lists/Stock").InSiteRole("CustomerSite");
        model.Entity<WritingCustomer>().ToList("Lists/Customers").InSiteRole("CustomerSite").HasOne(c => c.Parent).ViaLookup("CustomerParent");
        model.Entity<WritingOrder>()
            .ToList("Lists/Orders")
            .InSiteRole("CustomerSite")
            .HasOne(o => o.Customer).ViaLookup("OrderCustomer")
            .HasOne(o => o.Item).ViaKey(o => o.ItemNumber, i => i.Number)
            .HasMany(o => o.Extras).ViaLookup("OrderExtras");
    }
}

/// <summary>The same Lists, read by the classes whose ids empty the navigations.</summary>
public sealed class EmptyingContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<EmptyingOrder> Orders { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<StockItem>().ToList("Lists/Stock").InSiteRole("CustomerSite");
        model.Entity<EmptyingCustomer>()
            .ToList("Lists/Customers")
            .InSiteRole("CustomerSite")
            .HasOne(c => c.Parent).ViaLookup("CustomerParent");
        model.Entity<EmptyingOrder>()
            .ToList("Lists/Orders")
            .InSiteRole("CustomerSite")
            .HasColumnName(o => o.CustomerShown, "OrderCustomer")
            .HasOne(o => o.Customer).ViaLookup("OrderCustomer")
            .HasOne(o => o.Item).ViaKey(o => o.ItemNumber, i => i.Number)
            .HasMany(o => o.Extras).ViaLookup("OrderExtras")
            .HasOne(o => o.Replaced).ViaKey(o => o.ReplacedId, o => o.Id);
    }
}

/// <summary>The same Lists, read by the classes whose navigations throw, or make something, while they are empty.</summary>
public sealed class ThrowingContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ThrowingOrder> Orders { get; set; } = null!;
    public ListSet<MakingOrder> Made { get; set; } = null!;
    public ListSet<KeepingOrder> Keeping { get; set; } = null!;
    public ListSet<DemandingOrder> Demanding { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<StockItem>().ToList("Lists/Stock").InSiteRole("CustomerSite");
        model.Entity<ThrowingCustomer>().ToList("Lists/Customers").InSiteRole("CustomerSite").HasOne(c => c.Parent).ViaLookup("CustomerParent");
        model.Entity<ThrowingOrder>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("OrderCustomer");
        model.Entity<MakingOrder>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Item).ViaKey(o => o.ItemNumber, i => i.Number);
        model.Entity<KeepingOrder>()
            .ToList("Lists/Orders")
            .InSiteRole("CustomerSite")
            .HasVersion(o => o.Version)
            .HasOne(o => o.Customer).ViaLookup("OrderCustomer")
            .HasOne(o => o.Item).ViaKey(o => o.ItemNumber, i => i.Number);
        model.Entity<DemandingOrder>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("OrderCustomer");
    }
}

/// <summary>An order whose product writes the number that it goes by.</summary>
public sealed class ProductOrder
{
    private OrderedProduct? _product;

    public int Id { get; set; }
    public int Version { get; set; }
    public string? Title { get; set; }
    public string? ProductNumber { get; set; }

    public OrderedProduct? Product
    {
        get => _product;
        set => (_product, ProductNumber) = (value, value?.Number);
    }
}

/// <summary>The same order, whose number also empties the product, unless that has it.</summary>
public sealed class StrictProductOrder
{
    private OrderedProduct? _product;
    private string? _productNumber;

    public int Id { get; set; }

    public string? ProductNumber
    {
        get => _productNumber;
        set => (_productNumber, _product) = (value, _product?.Number == value ? _product : null);
    }

    public OrderedProduct? Product
    {
        get => _product;
        set => (_product, _productNumber) = (value, value?.Number);
    }
}

public sealed class OrderedProduct
{
    public int Id { get; set; }
    public string? Number { get; set; }
}

public sealed class ProductOrderContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ProductOrder> Orders { get; set; } = null!;
    public ListSet<StrictProductOrder> StrictOrders { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<OrderedProduct>().ToList("Lists/Products").InSiteRole("CustomerSite");
        model.Entity<ProductOrder>()
            .ToList("Lists/ProductOrders")
            .InSiteRole("CustomerSite")
            .HasVersion(o => o.Version)
            .HasOne(o => o.Product).ViaKey(o => o.ProductNumber, p => p.Number);
        model.Entity<StrictProductOrder>()
            .ToList("Lists/ProductOrders")
            .InSiteRole("CustomerSite")
            .HasOne(o => o.Product).ViaKey(o => o.ProductNumber, p => p.Number);
    }
}

internal static class Setters
{
    /// <summary>The Lists of the orders.</summary>
    /// <param name="level">The type of the column Level: a Server Join brings a text, while a choice takes a follow-up fetch.</param>
    public static (FakeSharePointGateway Gateway, SettersLists Lists) Fake(FieldType level = FieldType.Text)
    {
        var gateway = new FakeSharePointGateway();
        var stock = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Stock")
            .Column("Name", FieldType.Text)
            .Column("Number", FieldType.Number);
        var customers = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Customers")
            .Column("City", FieldType.Text)
            .Column("Level", level)
            .Column("CustomerParent", FieldType.Lookup);
        var orders = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("OrderCustomer", FieldType.Lookup)
            .Column("ItemNumber", FieldType.Number)
            .Column("OrderExtras", FieldType.Lookup, allowsMultipleValues: true)
            .Column("ReplacedId", FieldType.Number)
            .Column("Due", FieldType.DateTime);
        return (gateway, new SettersLists(orders, customers, stock));
    }

    public static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway);
}

internal sealed record SettersLists(FakeSharePointGateway.FakeList Orders, FakeSharePointGateway.FakeList Customers, FakeSharePointGateway.FakeList Stock);
