using Contoso.Sales;

namespace SharePoint.Lists.Playground;

/// <summary>Something to try.</summary>
internal sealed record Example(string Name, Func<Task> Run);

/// <summary>
/// One method for each example, on the Lists of the documentation: what you find there can be pasted in here. Each makes a List Context of its
/// own, as a unit of work does, and those that save something take it away again.
/// </summary>
/// <param name="factory">Makes a List Context for the hub and the Danish sales Site.</param>
/// <param name="sweden">The Swedish sales Site, which has the same Lists.</param>
internal sealed class Examples(IListContextFactory<SalesContext> factory, Uri sweden)
{
    public IReadOnlyList<Example> All =>
    [
        new("Your own query (Examples.YourOwn)", YourOwn),
        new("The planned orders from Aarhus that are most overdue (Include, Where, OrderBy, Take)", MostOverdue),
        new("Only some columns, the customer's city too (Select)", OnlySomeColumns),
        new("A search where every field may be empty (IListQueryable)", Search),
        new("Orders with their product on the hub (a relationship of your own)", WithProduct),
        new("Shipments with their orders, and each order's customer (ThenInclude from a lookup with several values)", WithOrders),
        new("Shipments that hold one of some orders, or a planned one (Any)", HoldingOne),
        new("How many orders in each stage (GroupBy, in memory)", PerStage),
        new("A page at a time (Take, and a filter that goes on)", InPages),
        new("One at a time (AsAsyncEnumerable)", OneAtATime),
        new("What a query sends, without sending it (ToQueryPlanAsync)", WhatIsSent),
        new("Add, change and remove an order (SaveChangesAsync)", AddChangeRemove),
        new("Two change the same order (IsVersionConflict)", TwoAtOnce),
        new("One bad order among good ones (SaveChangesException)", OneBad),
        new("The same classes on another Site (BindSiteRole)", OnAnotherSite),
        new("Do the classes still fit the Lists? (ValidateModelAsync)", StillFits),
    ];

    /// <summary>Write your own query here, and set a breakpoint.</summary>
    private async Task YourOwn()
    {
        await using var context = factory.Create();

        var orders = await context.Orders
            .Where(o => o.Stage == "Planned")
            .ToListAsync();

        Print(orders);
    }

    private async Task MostOverdue()
    {
        await using var context = factory.Create();
        Print(await context.Orders
            .Include(o => o.Customer)
            .Where(o => o.Stage == "Planned" && o.DueDate < DateTime.UtcNow && o.Customer!.City == "Aarhus")
            .OrderBy(o => o.DueDate)
            .Take(10)
            .ToListAsync());
    }

    private async Task OnlySomeColumns()
    {
        await using var context = factory.Create();
        foreach (var row in await context.Orders.Where(o => o.Customer!.Title == "Fabrikam").Select(o => new { o.Title, o.DueDate, o.Customer!.City }).ToListAsync())
        {
            Console.WriteLine(row);
        }
    }

    private async Task Search()
    {
        string? stage = "Planned", city = null; // As from a form: null is a field left empty.

        await using var context = factory.Create();
        IListQueryable<Order> query = context.Orders.Include(o => o.Customer);
        if (stage is not null)
        {
            query = query.Where(o => o.Stage == stage);
        }

        if (city is not null)
        {
            query = query.Where(o => o.Customer!.City == city);
        }

        Print(await query.OrderBy(o => o.DueDate).ToListAsync());
    }

    private async Task WithProduct()
    {
        await using var context = factory.Create();
        foreach (var order in await context.Orders.Include(o => o.Product).ToListAsync())
        {
            Console.WriteLine($"{order.Title,-28} {order.ProductNumber ?? "-",-6} {order.Product?.Price.ToString() ?? "no such product"}");
        }
    }

    private async Task WithOrders()
    {
        await using var context = factory.Create();
        foreach (var shipment in await context.Shipments.Include(s => s.Orders).ThenInclude(o => o.Customer).ToListAsync())
        {
            Console.WriteLine($"{shipment.Title,-20} {string.Join(", ", shipment.Orders!.Select(o => $"{o.Title} for {o.Customer?.Title}"))}");
        }
    }

    private async Task HoldingOne()
    {
        await using var context = factory.Create();
        var ids = await context.Orders.Where(o => o.Customer!.City == "Aarhus").Select(o => o.Id).ToListAsync();
        var toAarhus = await context.Shipments.Where(s => s.OrdersIds!.Any(id => ids.Contains(id))).Select(s => s.Title).ToListAsync();
        Console.WriteLine($"With an order for Aarhus: {string.Join(", ", toAarhus)}");

        var planned = await context.Shipments.Where(s => s.Orders!.Any(o => o.Stage == "Planned")).Select(s => s.Title).ToListAsync();
        Console.WriteLine($"With a planned order: {string.Join(", ", planned)}");

        var empty = await context.Shipments.Where(s => !s.Orders!.Any()).Select(s => s.Title).ToListAsync();
        Console.WriteLine($"With no orders: {string.Join(", ", empty)}");
    }

    private async Task PerStage()
    {
        await using var context = factory.Create();
        var stages = await context.Orders.Select(o => new { o.Stage }).ToListAsync();
        foreach (var stage in stages.GroupBy(o => o.Stage))
        {
            Console.WriteLine($"{stage.Key}: {stage.Count()}");
        }
    }

    private async Task InPages()
    {
        await using var context = factory.Create();
        var lastId = 0;
        while (await context.Orders.Where(o => o.Id > lastId).OrderBy(o => o.Id).Take(5).ToListAsync() is { Count: > 0 } page)
        {
            Console.WriteLine($"After {lastId}:");
            Print(page);
            lastId = page[^1].Id;
        }
    }

    private async Task OneAtATime()
    {
        await using var context = factory.Create();
        await foreach (var order in context.Orders.AsAsyncEnumerable())
        {
            Console.WriteLine(order.Title);
        }
    }

    private async Task WhatIsSent()
    {
        await using var context = factory.Create();
        Console.WriteLine(await context.Orders.Include(o => o.Customer).Include(o => o.Product).Where(o => o.Customer!.City == "Aarhus").ToQueryPlanAsync());
    }

    private async Task AddChangeRemove()
    {
        await using var context = factory.Create();
        var customer = await context.Customers.FirstAsync(c => c.Title == "Fabrikam");
        var order = new Order { Title = "From the Playground", Stage = "Planned", CustomerId = customer.Id, DueDate = DateTime.UtcNow.AddDays(14) };

        context.Orders.Add(order);
        await context.SaveChangesAsync();
        Console.WriteLine($"Added as item {order.Id}");

        order.Stage = "In progress";
        context.Orders.Update(order, o => o.Stage);
        await context.SaveChangesAsync();
        Console.WriteLine($"Now {(await context.Orders.FindAsync(order.Id))?.Stage}");

        context.Orders.Remove(order); // To the recycle bin.
        await context.SaveChangesAsync();
        Console.WriteLine($"There after it was removed: {await context.Orders.AnyAsync(o => o.Id == order.Id)}");
    }

    private async Task TwoAtOnce()
    {
        await using var mine = factory.Create();
        var order = new Order { Title = "From the Playground", Stage = "Planned" };
        mine.Orders.Add(order);
        await mine.SaveChangesAsync();

        // Somebody else is faster.
        await using (var theirs = factory.Create())
        {
            var same = await theirs.Orders.SingleAsync(o => o.Id == order.Id);
            same.Title = "Changed by somebody else";
            theirs.Orders.Update(same, o => o.Title);
            await theirs.SaveChangesAsync();
        }

        order.Stage = "Closed";
        mine.Orders.Update(order, o => o.Stage);
        try
        {
            await mine.SaveChangesAsync();
        }
        catch (SaveChangesException failure) when (failure.Changes.Any(c => c.IsVersionConflict))
        {
            Console.WriteLine("Refused, since somebody else changed it first. This is what they made of it:");
            mine.DiscardPendingChange(order);
            Print([(await mine.Orders.FindAsync(order.Id))!]);
        }

        mine.Orders.Remove(order);
        await mine.SaveChangesAsync();
    }

    private async Task OneBad()
    {
        await using var context = factory.Create();
        Order[] orders = [new() { Title = "Good" }, new() { Title = new string('x', 300) }, new() { Title = "Good too" }]; // A title has at most 255 characters.
        context.Orders.AddRange(orders);
        try
        {
            await context.SaveChangesAsync();
        }
        catch (SaveChangesException failure)
        {
            foreach (var change in failure.Changes)
            {
                Console.WriteLine($"Order {Array.IndexOf(orders, change.Entity) + 1}: {change.Outcome} {change.Error?.StatusCode} {change.Error?.Message}");
            }
        }

        context.DiscardPendingChange(orders[1]);
        context.Orders.RemoveRange(orders.Where(o => o.Id > 0));
        await context.SaveChangesAsync();
    }

    private async Task OnAnotherSite()
    {
        await using var danish = factory.Create();
        await using var swedish = factory.Create(sites => sites.BindSiteRole("Sales", sweden));
        foreach (var (country, context) in new[] { ("Denmark", danish), ("Sweden", swedish) })
        {
            Console.WriteLine(country);
            Print(await context.Orders.Include(o => o.Customer).Where(o => o.Customer!.Title == "Fabrikam").ToListAsync());
        }
    }

    private async Task StillFits()
    {
        await using var context = factory.Create();
        await context.ValidateModelAsync();
        Console.WriteLine("Yes: every List and column in the model is there, with a type it can read.");
    }

    private static void Print(IEnumerable<Order> orders)
    {
        foreach (var order in orders)
        {
            Console.WriteLine($"{order.Id,3}  {order.Title,-28} {order.Stage,-12} due {order.DueDate?.ToLocalTime().ToString("d") ?? "-",-11} {order.Customer?.Title}");
        }
    }
}
