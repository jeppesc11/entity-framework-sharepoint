using SharePoint.Lists;

namespace Contoso.Sales;

// Your own code, next to what is scaffolded: scaffolding again never touches it.
public partial class Order
{
    /// <summary>The product with this order's product number. It is on the hub, so no lookup column can point at it.</summary>
    public Product? Product { get; set; }
}

public partial class SalesContext
{
    partial void OnModelCreatingPartial(ListModelBuilder model) =>
        model.Entity<Order>().HasOne(o => o.Product).ViaKey(o => o.ProductNumber, p => p.ProductNumber);
}
