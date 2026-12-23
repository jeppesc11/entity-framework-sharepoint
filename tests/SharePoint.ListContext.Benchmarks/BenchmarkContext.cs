namespace SharePoint.Lists.Benchmarks;

// The entities: plain classes, one per List. Id maps to ID, a property maps to the column of the same name unless
// OnModelCreating says otherwise, and a navigation's id property (CustomerId for Customer) holds the lookup's id.

public sealed class Customer
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? CustomerNo { get; set; }
    public string? CustomerName { get; set; }
}

public sealed class Order
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? CustomerId { get; set; }
    public Customer? Customer { get; set; }
}

public sealed class OrderTask
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? OrderId { get; set; }
    public Order? Order { get; set; }
}

public sealed class MainItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? OrderTaskId { get; set; }
    public OrderTask? OrderTask { get; set; }
}

/// <summary>
/// The List Context over the benchmark Lists on Project Charlie: Main → OrderTasks → Orders → Customers, each arrow a
/// Lookup Relationship.
/// </summary>
public sealed class BenchmarkContext(ListContextOptions options) : ListContext(options)
{
    /// <summary>
    /// Which benchmark set to query: "Bm" has 1,000 items per List, "Bg" has 10,000, past the list view threshold.
    /// The model is built once per context type, so restart after changing it.
    /// </summary>
    public const string Prefix = "Bg";

    public ListSet<MainItem> Main => Set<MainItem>();
    public ListSet<OrderTask> OrderTasks => Set<OrderTask>();
    public ListSet<Order> Orders => Set<Order>();
    public ListSet<Customer> Customers => Set<Customer>();

    protected override void OnModelCreating(ListModelBuilder model)
    {
        // "Project" is a Site Role: its URL comes from ProjectCharlie:SiteRoles:Project in appsettings.local.json.
        model.Entity<Customer>()
            .ToList($"Lists/{Prefix}Customers")
            .InSiteRole("Project")
            .HasColumnName(c => c.CustomerNo, "customerNo")
            .HasColumnName(c => c.CustomerName, "customerName");

        model.Entity<Order>()
            .ToList($"Lists/{Prefix}Orders")
            .InSiteRole("Project")
            .HasOne(o => o.Customer).ViaLookup("CustomerLookUp");

        model.Entity<OrderTask>()
            .ToList($"Lists/{Prefix}OrderTasks")
            .InSiteRole("Project")
            .HasOne(t => t.Order).ViaLookup("OrderDetailLookUp");

        model.Entity<MainItem>()
            .ToList($"Lists/{Prefix}Main")
            .InSiteRole("Project")
            .HasOne(m => m.OrderTask).ViaLookup("OrderTaskLookUp");
    }
}
