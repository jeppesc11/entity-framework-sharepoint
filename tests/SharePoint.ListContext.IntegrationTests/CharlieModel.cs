namespace SharePoint.Lists.IntegrationTests;

/// <summary>Which of Project Charlie's two identical benchmark sets of Lists a model maps.</summary>
public interface IBenchmarkSet
{
    /// <summary>The prefix of the set's List names.</summary>
    static abstract string Prefix { get; }
}

/// <summary>The Bm* Lists: 1,000 items each, 51 Customers.</summary>
public sealed class Small : IBenchmarkSet
{
    public static string Prefix => "Bm";
}

/// <summary>The Bg* Lists: 10,000 items each (492 Customers), past the list view threshold of 5,000.</summary>
public sealed class Large : IBenchmarkSet
{
    public static string Prefix => "Bg";
}

public sealed class Customer<TSet> where TSet : IBenchmarkSet
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? CustomerNo { get; set; }
    public string? CustomerName { get; set; }
}

public sealed class Order<TSet> where TSet : IBenchmarkSet
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? CustomerId { get; set; }
    public Customer<TSet>? Customer { get; set; }
}

public sealed class OrderTask<TSet> where TSet : IBenchmarkSet
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? OrderId { get; set; }
    public Order<TSet>? Order { get; set; }
}

public sealed class MainItem<TSet> where TSet : IBenchmarkSet
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? OrderTaskId { get; set; }
    public OrderTask<TSet>? OrderTask { get; set; }
}

/// <summary>One benchmark set of Project Charlie: Main -> OrderTasks -> Orders -> Customers, all on the "Project" Site Role.</summary>
public sealed class CharlieContext<TSet>(ListContextOptions options) : ListContext(options) where TSet : IBenchmarkSet
{
    public ListSet<MainItem<TSet>> Main { get; set; } = null!;
    public ListSet<OrderTask<TSet>> OrderTasks { get; set; } = null!;
    public ListSet<Order<TSet>> Orders { get; set; } = null!;
    public ListSet<Customer<TSet>> Customers { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<Customer<TSet>>()
            .ToList($"Lists/{TSet.Prefix}Customers")
            .InSiteRole("Project")
            .HasColumnName(c => c.CustomerNo, "customerNo")
            .HasColumnName(c => c.CustomerName, "customerName");
        model.Entity<Order<TSet>>()
            .ToList($"Lists/{TSet.Prefix}Orders")
            .InSiteRole("Project")
            .HasOne(o => o.Customer).ViaLookup("CustomerLookUp");
        model.Entity<OrderTask<TSet>>()
            .ToList($"Lists/{TSet.Prefix}OrderTasks")
            .InSiteRole("Project")
            .HasOne(t => t.Order).ViaLookup("OrderDetailLookUp");
        model.Entity<MainItem<TSet>>()
            .ToList($"Lists/{TSet.Prefix}Main")
            .InSiteRole("Project")
            .HasOne(m => m.OrderTask).ViaLookup("OrderTaskLookUp");
    }
}
