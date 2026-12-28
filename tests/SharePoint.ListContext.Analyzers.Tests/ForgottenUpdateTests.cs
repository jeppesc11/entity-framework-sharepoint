using System.Diagnostics;

namespace SharePoint.Lists.Analyzers.Tests;

/// <summary>What the analyzer finds: an item that a method reads and changes, and that no Update takes before it saves.</summary>
public sealed class ForgottenUpdateTests
{
    [Theory]
    [InlineData("")]
    [InlineData("context.Orders.Add(new Order { Title = \"Lamps\" });")]
    public async Task An_item_that_is_read_and_changed_without_an_Update_is_reported_whatever_else_is_saved(string andAlso)
    {
        var warnings = await Application.WarningsInAsync($"""
            var order = await context.Orders.FindAsync(5);
            order!.Stage = "Closed"; // No Update.
            {andAlso}
            await context.SaveChangesAsync();
            """);

        var warning = Assert.Single(warnings);
        Assert.Equal("SPLC001", warning.Id);
        Assert.Equal("order!.Stage", warning.At);
        Assert.Equal(
            "What is set in 'Order.Stage' is not saved: no Update is registered for the item. Changes are not tracked, so an item that was changed needs an Update.",
            warning.Message);
    }

    [Theory]
    [InlineData("context.Orders.Update(order!);")]
    [InlineData("context.Orders.Update(order!, o => o.Stage);")]
    [InlineData("context.Orders.Update(order!, o => new { o.Stage, o.DueDate }, overwrite: true);")]
    [InlineData("context.Orders.UpdateRange([order!]);")]
    [InlineData("context.Orders.UpdateRange(new[] { order! }, o => o.Stage);")]
    [InlineData("context.Orders.Remove(order!);")]
    [InlineData("context.Orders.Remove(order!, permanently: true);")]
    [InlineData("context.Orders.RemoveRange([order!]);")]
    [InlineData("context.Orders.Add(order!);")]
    public async Task Nothing_is_reported_if_the_item_is_registered(string registration)
    {
        Assert.Empty(await Application.WarningsInAsync($"""
            var order = await context.Orders.FindAsync(5);
            order!.Stage = "Closed";
            {registration}
            await context.SaveChangesAsync();
            """));

        // What is saved is what the object holds then, so the change may as well come afterwards.
        Assert.Empty(await Application.WarningsInAsync($"""
            var order = await context.Orders.FindAsync(5);
            {registration}
            order!.Stage = "Closed";
            await context.SaveChangesAsync();
            """));
    }

    [Theory]
    [InlineData("await context.Orders.FindAsync(id)")]
    [InlineData("await context.Orders.FindAsync(id).ConfigureAwait(false)")]
    [InlineData("context.Orders.FindAsync(id).Result")]
    [InlineData("context.Orders.FindAsync(id).GetAwaiter().GetResult()")]
    [InlineData("await context.Orders.FirstAsync(o => o.Id == id)")]
    [InlineData("await context.Orders.FirstOrDefaultAsync(o => o.Id == id)")]
    [InlineData("await context.Orders.SingleAsync(o => o.Id == id)")]
    [InlineData("await context.Orders.SingleOrDefaultAsync(o => o.Id == id)")]
    [InlineData("await context.Orders.Include(o => o.Customer).Where(o => o.Stage == stage).OrderBy(o => o.Title).ThenBy(o => o.Id).Take(1).FirstAsync()")]
    [InlineData("await context.Orders.Where(o => o.Id == id).Select(o => new Order { Id = o.Id, Stage = o.Stage }).SingleAsync()")]
    [InlineData("await context.Set<Order>().FindAsync(id)")]
    [InlineData("await query.FirstAsync()")]
    public async Task However_an_item_is_read_it_is_followed(string read)
    {
        var warnings = await Application.WarningsInAsync($"""
            IListQueryable<Order> query = context.Orders.Where(o => o.Stage == stage);
            query = query.OrderBy(o => o.Id);
            var order = {read};
            order!.Stage = "Closed";
            await context.SaveChangesAsync();
            """);

        Assert.Equal("order!.Stage", Assert.Single(warnings).At);
    }

    [Theory]
    [InlineData("var order = await context.Orders.FindAsync(id); if (order is null) return;")]
    [InlineData("var order = await context.Orders.FindAsync(id); if (order == null) throw new InvalidOperationException($\"No order {id}\");")]
    [InlineData("var order = await context.Orders.FindAsync(id); if (order is not { Stage: \"Planned\" }) return;")]
    [InlineData("var order = await context.Orders.FindAsync(id); ArgumentNullException.ThrowIfNull(order);")]
    [InlineData("var order = await context.Orders.FindAsync(id) ?? throw new InvalidOperationException();")]
    [InlineData("if (await context.Orders.FindAsync(id) is not { } order) return;")]
    [InlineData("if (await context.Orders.FindAsync(id) is not Order order) return;")]
    [InlineData("var order = id == 0 ? await context.Orders.FirstAsync() : await context.Orders.SingleAsync(o => o.Id == id);")]
    public async Task An_item_is_followed_through_the_check_that_it_is_there(string read)
    {
        var warnings = await Application.WarningsInAsync($"""
            {read}
            order.Stage = "Closed";
            await context.SaveChangesAsync();
            """);

        Assert.All(warnings, warning => Assert.Equal("order.Stage", warning.At));
        Assert.NotEmpty(warnings);
    }

    [Theory]
    [InlineData("order!.Stage = \"Closed\";")]
    [InlineData("await context.SaveChangesAsync(); order!.Stage = \"Closed\";")]
    [InlineData("if (id > 0) { order!.Stage = \"Closed\"; Console.WriteLine(id); return; } await context.SaveChangesAsync();")]
    [InlineData("if (id > 0) { order!.Stage = \"Closed\"; } else { await context.SaveChangesAsync(); }")]
    [InlineData("switch (id) { case 1: order!.Stage = \"Closed\"; break; default: await context.SaveChangesAsync(); break; }")]
    [InlineData("foreach (var each in new[] { 1, 2 }) { if (each == id) { order!.Stage = \"Closed\"; return; } } await context.SaveChangesAsync();")]
    [InlineData("while (id > 0) { if (id == 1) { order!.Stage = \"Closed\"; throw new InvalidOperationException(); } id--; } await context.SaveChangesAsync();")]
    public async Task Nothing_is_reported_if_no_save_comes_after_the_change(string changeAndSave)
    {
        Assert.Empty(await Application.WarningsInAsync($"""
            var order = await context.Orders.FindAsync(5);
            {changeAndSave}
            """));
    }

    /// <summary>What is changed in the last lines goes round the loop to the save, but that is the save of the next List Context.</summary>
    [Theory]
    [InlineData("await using var context = contexts.Create();", 0)]
    [InlineData("if (!all.TryDequeue(out var context)) { return; }", 0)]
    [InlineData("if (all.Peek() is not { } context) { return; }", 0)]
    [InlineData("", 1)]
    public async Task Nothing_is_reported_if_the_save_is_one_of_the_next_List_Context(string next, int warnings) =>
        Assert.Equal(warnings, (await Application.WarningsOfAsync($$"""
            internal class OrderService(IListContextFactory<SalesContext> contexts, Queue<SalesContext> all, SalesContext {{(next.Length == 0 ? "context" : "other")}})
            {
                public async Task RunAsync(int[] ids)
                {
                    foreach (var id in ids)
                    {
                        {{next}}
                        var order = await context.Orders.FindAsync(id);
                        if (order is null)
                        {
                            context.Orders.Add(new Order { Title = "Lamps" });
                            await context.SaveChangesAsync();
                            continue;
                        }

                        order.Title = order.Title!.Trim();
                        Console.WriteLine(order.Title);
                    }
                }
            }
            """)).Count);

    /// <summary>Entity Framework saves both. Here the first import saves everything, and the next ones only what is new.</summary>
    [Theory]
    [InlineData("if (order is null) { order = new Order { Title = title }; context.Orders.Add(order); }")]
    [InlineData("if (order is null) { context.Orders.Add(order = new Order { Title = title }); }")]
    [InlineData("if (order is null) { order = new Order { Title = title }; context.Orders.Add(order); } else { Console.WriteLine(order.Id); }")]
    [InlineData("order ??= new Order { Title = title };")]
    public async Task An_item_that_is_there_is_reported_though_a_new_one_is_added(string addNew)
    {
        var warnings = await Application.WarningsInAsync($$"""
            foreach (var title in new[] { "Chairs", "Tables" })
            {
                var order = await context.Orders.FirstOrDefaultAsync(o => o.Title == title);
                {{addNew}}
                order.Stage = stage;
            }

            await context.SaveChangesAsync();
            """);

        Assert.Equal("order.Stage", Assert.Single(warnings).At);
    }

    [Fact]
    public async Task Nothing_is_reported_if_the_item_that_is_there_is_updated_and_a_new_one_added() =>
        Assert.Empty(await Application.WarningsInAsync("""
            foreach (var title in new[] { "Chairs", "Tables" })
            {
                var order = await context.Orders.FirstOrDefaultAsync(o => o.Title == title);
                if (order is null)
                {
                    order = new Order { Title = title };
                    context.Orders.Add(order);
                }
                else
                {
                    context.Orders.Update(order);
                }

                order.Stage = stage;
            }

            await context.SaveChangesAsync();
            """));

    [Theory]
    [InlineData("order.Stage = id > 5 ? \"Closed\" : \"Planned\";", "Order.Stage")]
    [InlineData("order.Stage = next ?? \"Planned\";", "Order.Stage")]
    [InlineData("order.Stage = id switch { 1 => \"Planned\", _ => \"Closed\" };", "Order.Stage")]
    [InlineData("order.Stage ??= \"Planned\";", "Order.Stage")]
    [InlineData("order.Stage += \" (late)\";", "Order.Stage")]
    [InlineData("order.Total++;", "Order.Total")]
    [InlineData("--order.Total;", "Order.Total")]
    [InlineData("order.Total *= 1.25;", "Order.Total")]
    [InlineData("order.CustomerId = (await context.Customers.FirstAsync(c => c.City == \"Aarhus\")).Id;", "Order.CustomerId")]
    [InlineData("order.Title = order.Title!.Trim();", "Order.Title")]
    [InlineData("order.Title = order.Stage = next;", "Order.Title")]
    [InlineData("order.Link = new HyperlinkValue(\"https://contoso.com\");", "Order.Link")]
    [InlineData("order.Link = order.Link! with { Description = next };", "Order.Link")]
    [InlineData("order.Category = null;", "Order.Category")]
    [InlineData("order.Carriers = [new LookupItemValue(5)];", "Order.Carriers")]
    public async Task Every_form_of_assignment_is_a_change(string change, string property)
    {
        var warnings = await Application.WarningsInAsync($"""
            string? next = null;
            var order = await context.Orders.SingleAsync(o => o.Id == id);
            {change}
            await context.SaveChangesAsync();
            """);

        Assert.Contains($"'{property}'", Assert.Single(warnings).Message);
    }

    [Theory]
    [InlineData("foreach (var order in orders) { order.Stage = stage; }")]
    [InlineData("foreach (var order in await context.Orders.Where(o => o.Id > id).ToListAsync().ConfigureAwait(false)) { order.Stage = stage; }")]
    [InlineData("await foreach (var order in context.Orders.AsAsyncEnumerable()) { order.Stage = stage; }")]
    [InlineData("await foreach (var order in context.Orders.AsAsyncEnumerable().WithCancellation(default).ConfigureAwait(false)) { order.Stage = stage; }")]
    [InlineData("foreach (var order in orders.ToArray()) { order.Stage = stage; }")]
    [InlineData("foreach (var order in orders.Where(o => o.Stage != stage).OrderBy(o => o.Title)) { order.Stage = stage; }")]
    [InlineData("foreach (var order in from o in orders where o.Stage != stage select o) { order.Stage = stage; }")]
    [InlineData("foreach (var sameTitle in orders.GroupBy(o => o.Title)) { foreach (var order in sameTitle) { order.Stage = stage; } }")]
    [InlineData("for (var i = 0; i < orders.Count; i++) { orders[i].Stage = stage; }")]
    [InlineData("foreach (var order in await context.Orders.ToArrayAsync()) { order.Stage = stage; }")]
    [InlineData("(await context.Orders.ToDictionaryAsync(o => o.Id))[id].Stage = stage;")]
    [InlineData("var byId = await context.Orders.ToDictionaryAsync(o => o.Id); foreach (var order in byId.Values) { order.Stage = stage; }")]
    [InlineData("orders[^1].Stage = stage;")]
    [InlineData("orders.ToArray()[0].Stage = stage;")]
    [InlineData("orders.First(o => o.Id == id).Stage = stage;")]
    [InlineData("var order = orders.Find(o => o.Id == id); if (order != null) { order.Stage = stage; }")]
    [InlineData("var byId = orders.ToDictionary(o => o.Id); byId[id].Stage = stage;")]
    [InlineData("var byId = orders.ToDictionary(o => o.Id); if (byId.TryGetValue(id, out var order)) { order.Stage = stage; }")]
    [InlineData("var byId = orders.ToDictionary(o => o.Id, o => o); byId[id].Stage = stage;")]
    [InlineData("var late = orders.Select(o => o.DueDate < DateTime.UtcNow ? o : null).ToList(); late[0]!.Stage = stage;")]
    [InlineData("orders.ForEach(o => o.Stage = stage);")]
    [InlineData("orders.ForEach(o => { if (o.Stage is null) { o.Stage = stage; } });")]
    public async Task The_items_of_a_list_are_followed_however_it_is_gone_through(string change)
    {
        var warnings = await Application.WarningsInAsync($$"""
            var orders = await context.Orders.ToListAsync();
            {{change}}
            await context.SaveChangesAsync();
            """);

        Assert.Contains("'Order.Stage'", Assert.Single(warnings).Message);
    }

    /// <summary>Whoever gets the item may register it.</summary>
    [Theory]
    [InlineData("Close(order);")]
    [InlineData("order.Close();")]
    [InlineData("OrderChanges.Close(order);")]
    [InlineData("order.MarkAsClosed();")]
    [InlineData("var closing = new Closing(order);")]
    [InlineData("var closing = new Closing { Order = order };")]
    [InlineData("_order = order;")]
    [InlineData("Last = order;")]
    [InlineData("_orders[order.Id] = order;")]
    [InlineData("_changed.Add(order);")]
    [InlineData("var changed = new List<Order>(); changed.Add(order); context.Orders.UpdateRange(changed);")]
    [InlineData("List<Order> changed = [order]; context.Orders.UpdateRange(changed);")]
    [InlineData("var changed = new[] { order }; context.Orders.UpdateRange(changed);")]
    [InlineData("var pair = (order, id); context.Orders.Update(pair.order);")]
    [InlineData("var pair = new { order }; context.Orders.Update(pair.order);")]
    [InlineData("var same = order; context.Orders.Update(same);")]
    [InlineData("var same = (object)order; context.Orders.Update((Order)same);")]
    [InlineData("var same = order as Order; context.Orders.Update(same);")]
    [InlineData("var same = id > 5 ? order : new Order(); context.Orders.Update(same);")]
    [InlineData("var same = id switch { 5 => order, _ => null }; context.Orders.Update(same!);")]
    [InlineData("if (order is { } same) { context.Orders.Update(same); }")]
    [InlineData("var (same, title) = (order, order.Title); context.Orders.Update(same);")]
    [InlineData("Replace(ref order);")]
    [InlineData("var task = Task.FromResult(order); context.Orders.Update(await task);")]
    [InlineData("Register(); void Register() => context.Orders.Update(order);")]
    [InlineData("Action register = () => context.Orders.Update(order); register();")]
    [InlineData("Action register = () => { if (order is { } same) { context.Orders.Update(same); } }; register();")]
    [InlineData("new[] { 1 }.ToList().ForEach(_ => context.Orders.Update(order));")]
    [InlineData("other.Orders.Update(order);")]
    [InlineData("Task.Run(order.Close);")]
    public async Task Nothing_is_reported_if_something_else_gets_the_item(string gets) =>
        Assert.Empty(await Application.WarningsOfAsync($$"""
            internal class OrderService(SalesContext context, SalesContext other)
            {
                private readonly Dictionary<int, Order> _orders = [];
                private readonly List<Order> _changed = [];
                private Order? _order;

                public Order? Last { get; set; }

                public async Task RunAsync(int id)
                {
                    var order = await context.Orders.SingleAsync(o => o.Id == id);
                    order.Stage = "Closed";
                    {{gets}}
                    await context.SaveChangesAsync();
                }

                private void Close(Order order) => context.Orders.Update(order);

                private void Replace(ref Order order) => context.Orders.Update(order);
            }

            internal class Closing
            {
                public Closing() { }

                public Closing(Order order) => Order = order;

                public Order? Order { get; set; }
            }

            internal static class OrderChanges
            {
                public static void MarkAsClosed(this Order order) => Close(order);

                public static void Close(Order order) => order.Close();
            }
            """));

    [Theory]
    [InlineData("context.Orders.UpdateRange(orders);")]
    [InlineData("context.Orders.UpdateRange(orders, o => o.Stage);")]
    [InlineData("context.Orders.UpdateRange(orders.Where(o => o.Stage == stage));")]
    [InlineData("context.Orders.UpdateRange(from o in orders where o.Stage == stage select o);")]
    [InlineData("context.Orders.RemoveRange(orders);")]
    [InlineData("foreach (var each in orders) { context.Orders.Update(each); }")]
    [InlineData("foreach (var each in orders.Where(o => o.Stage == stage).ToList()) { context.Orders.Update(each); }")]
    [InlineData("for (var i = 0; i < orders.Count; i++) { context.Orders.Update(orders[i]); }")]
    [InlineData("orders.ForEach(o => context.Orders.Update(o));")]
    [InlineData("orders.ForEach(context.Orders.Update);")]
    [InlineData("Action<Order> register = context.Orders.Update; orders.ForEach(register);")]
    [InlineData("foreach (var (stageOf, inStage) in orders.GroupBy(o => o.Stage).ToDictionary(g => g.Key!, g => g.ToList())) { context.Orders.UpdateRange(inStage); }")]
    [InlineData("var copy = new Order[orders.Count]; orders.CopyTo(copy); context.Orders.UpdateRange(copy);")]
    [InlineData("var copy = new List<Order>(orders); context.Orders.UpdateRange(copy);")]
    [InlineData("List<Order> copy = [.. orders]; context.Orders.UpdateRange(copy);")]
    [InlineData("var all = new List<Order>(); all.AddRange(orders); context.Orders.UpdateRange(all);")]
    [InlineData("var rows = orders.Select(o => new { Row = o, o.Title }); foreach (var row in rows) { context.Orders.Update(row.Row); }")]
    [InlineData("var rows = orders.Select(o => (o, o.Title)).ToList(); rows.ForEach(row => context.Orders.Update(row.o));")]
    [InlineData("if (orders is [var first, ..]) { context.Orders.Update(first); }")]
    [InlineData("var byId = orders.ToDictionary(o => o.Id); if (byId.TryGetValue(id, out var one)) { context.Orders.Update(one); }")]
    [InlineData("Order? one; var byId = orders.ToDictionary(o => o.Id); if (byId.TryGetValue(id, out one)) { context.Orders.Update(one); }")]
    [InlineData("var queue = new Queue<Order>(orders); while (queue.TryDequeue(out var one)) { context.Orders.Update(one); }")]
    [InlineData("using var each = orders.GetEnumerator(); while (each.MoveNext()) { context.Orders.Update(each.Current); }")]
    [InlineData("System.Collections.IEnumerable any = orders; foreach (Order one in any) { context.Orders.Update(one); }")]
    [InlineData("var last = orders.Aggregate((a, b) => a.Id > b.Id ? a : b); context.Orders.Update(last);")]
    [InlineData("var last = orders.MaxBy(o => o.Id); context.Orders.Update(last!);")]
    [InlineData("if (orders is [_, ..] some) { context.Orders.UpdateRange(some); }")]
    [InlineData("context.Orders.UpdateRange(orders switch { [_, ..] some => some, _ => [] });")]
    public async Task Nothing_is_reported_if_the_list_that_the_item_came_in_is_registered(string registration)
    {
        Assert.Empty(await Application.WarningsInAsync($$"""
            var orders = await context.Orders.ToListAsync();
            foreach (var order in orders) { order.Stage = stage; }
            {{registration}}
            await context.SaveChangesAsync();
            """));
    }

    [Theory]
    [InlineData("Console.WriteLine(order.Stage);")]
    [InlineData("Console.WriteLine(order);")]
    [InlineData("var title = order.Title; title += stage;")]
    [InlineData("var added = new Order { Title = order.Title }; added.Stage = stage; context.Orders.Add(added);")]
    [InlineData("var added = new Order(); added.Stage = stage;")]
    [InlineData("order = new Order(); order.Stage = stage;")]
    [InlineData("var customer = new Customer(); customer.City = stage;")]
    [InlineData("var added = orders.Select(o => new Customer { Title = o.Title }).ToList(); added.ForEach(c => c.City = stage);")]
    [InlineData("var copies = orders.Select(o => new Order { Title = o.Title }).ToList(); copies.ForEach(o => o.Stage = stage);")]
    [InlineData("var copies = orders.ToDictionary(o => o.Id, o => { var copy = new Order(); return copy; }); copies[id].Stage = stage;")]
    [InlineData("foreach (var each in orders) { (each.Id == id ? new Order { Title = each.Title } : new Order()).Stage = stage; }")]
    [InlineData("orders.Capacity = 10;")]
    [InlineData("orders[0] = new Order { Stage = stage };")]
    public async Task Nothing_is_reported_for_an_item_that_is_only_read_or_made_with_new(string use) =>
        Assert.Empty(await Application.WarningsInAsync($"""
            var orders = await context.Orders.ToListAsync();
            var order = await context.Orders.SingleAsync(o => o.Id == id);
            {use}
            await context.SaveChangesAsync();
            """));

    /// <summary>The related item is never saved, and so is no property that the model leaves out. An Update would change nothing.</summary>
    [Theory]
    [InlineData("order.Customer = new Customer { Title = stage };")]
    [InlineData("order.Customer = null;")]
    [InlineData("order.IsLate = true;")]
    [InlineData("order.ProductNumber = stage;")]
    [InlineData("order.Version = 3;")]
    [InlineData("order.IsSelected = true;")]
    [InlineData("order[\"Stage\"] = stage;")]
    [InlineData("order.Created = order.Modified = DateTime.Today;")]
    [InlineData("order.Author = order.Editor = null;")]
    [InlineData("var customer = await context.Customers.FirstAsync(); customer.Orders = [];")]
    [InlineData("var customer = await context.Customers.FirstAsync(); customer.Title = stage;")]
    public async Task Nothing_is_reported_for_a_property_that_no_Update_would_save(string change) =>
        Assert.Empty(await Application.WarningsInAsync($"""
            var order = await context.Orders.SingleAsync(o => o.Id == id);
            {change}
            await context.SaveChangesAsync();
            """));

    [Fact]
    public async Task Nothing_is_reported_for_a_property_that_only_a_class_for_a_page_has() =>
        Assert.Equal("row.Title", Assert.Single(await Application.WarningsOfAsync("""
            public class OrderRow : Order { public string? Css { get; set; } }

            internal class OrdersPage(SalesContext context)
            {
                public async Task<List<OrderRow>> RowsAsync()
                {
                    var rows = await context.Orders.Select(o => new OrderRow { Id = o.Id, Title = o.Title }).ToListAsync();
                    foreach (var row in rows) { row.Css = "late"; }
                    foreach (var row in rows) { row.Title = "Late"; }
                    await context.SaveChangesAsync();
                    return rows;
                }
            }
            """)).At);

    /// <summary>Which Entities the helper is called for is not looked up, so the property is left out for all.</summary>
    [Theory]
    [InlineData("internal static class Model { public static void Leave<T>(ListModelBuilder model) where T : Order, new() => model.Entity<T>().Ignore(o => o.Stage); }")]
    [InlineData("internal class Model<T> where T : Order, new() { public void Leave(ListModelBuilder model) => model.Entity<T>().Ignore(o => o.Stage); }")]
    [InlineData("internal class Model { public void Leave(ListModelBuilder model) { Do<Order>(); void Do<T>() where T : Order, new() => model.Entity<T>().Ignore(o => o.Stage); } }")]
    public async Task Nothing_is_reported_for_a_property_that_a_helper_ignores_for_any_Entity(string helper) =>
        Assert.Empty(await Application.WarningsOfAsync($$"""
            internal class OrderService(SalesContext context)
            {
                public async Task CloseAsync()
                {
                    var order = await context.Orders.FirstAsync();
                    order.Stage = "Closed";
                    await context.SaveChangesAsync();
                }
            }

            {{helper}}
            """));

    /// <summary>What a project gets of another has no code, so an Ignore there is not seen. The guide says so.</summary>
    [Theory]
    [InlineData("order.Stage = \"Closed\";", 1)]
    [InlineData("order.IsLate = true;", 1)]
    [InlineData("\n#pragma warning disable SPLC001\norder.IsLate = true;\n#pragma warning restore SPLC001\n", 0)]
    [InlineData("order.Stage = \"Closed\"; context.Orders.Update(order);", 0)]
    public async Task What_the_model_in_another_project_ignores_is_reported_and_can_be_turned_off(string change, int warnings) =>
        Assert.Equal(warnings, (await Application.WarningsOfAnotherProjectAsync($$"""
            internal class OrderService(SalesContext context)
            {
                public async Task CloseAsync()
                {
                    var order = await context.Orders.FirstAsync();
                    {{change}}
                    await context.SaveChangesAsync();
                }
            }
            """)).Count);

    [Fact]
    public async Task Each_item_is_reported_once_with_all_that_is_set_on_it()
    {
        var warnings = await Application.WarningsInAsync("""
            var order = await context.Orders.SingleAsync(o => o.Id == id);
            var customer = await context.Customers.FirstAsync();
            var saved = await context.Orders.FirstAsync();
            order.Stage = stage;
            customer.City = "Odense";
            saved.Stage = stage;
            order.DueDate = DateTime.UtcNow;
            order.Stage += "!";
            context.Orders.Update(saved);
            await context.SaveChangesAsync();
            await context.SaveChangesAsync();
            """);

        Assert.Equal(["customer.City", "order.Stage"], warnings.Select(warning => warning.At).Order(StringComparer.Ordinal));
        Assert.Contains(warnings, warning => warning.Message.StartsWith("What is set in 'Order.Stage', 'Order.DueDate' is not saved", StringComparison.Ordinal));
        Assert.Contains(warnings, warning => warning.Message.StartsWith("What is set in 'Customer.City' is not saved", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { CHANGE } }")]
    [InlineData("internal class S { private readonly SalesContext context; public S(SalesContext c) => context = c; public async Task RunAsync() { CHANGE } }")]
    [InlineData("internal class S { private readonly SalesContext context = null!; public async Task RunAsync() { var c = 1; c++; { CHANGE } } }")]
    [InlineData("internal class S { protected SalesContext context { get; init; } = null!; public async Task RunAsync() { CHANGE } }")]
    [InlineData("internal static class S { public static async Task RunAsync(SalesContext context) { CHANGE } }")]
    [InlineData("internal static class S { public static async Task RunAsync(IListContextFactory<SalesContext> contexts) { await using var context = contexts.Create(); CHANGE } }")]
    [InlineData("internal static class S { public static async Task RunAsync(IListContextFactory<SalesContext> contexts) { await using (var context = contexts.Create()) { CHANGE } } }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { try { CHANGE } catch (SaveChangesException failure) { Console.WriteLine(failure); } } }")]
    [InlineData("internal static class S { public static readonly Func<SalesContext, Task> Run = async context => { CHANGE }; }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { await CloseAsync(); async Task CloseAsync() { CHANGE } } }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { await Task.Run(async () => { CHANGE }); } }")]
    [InlineData("internal class S(SalesContext context) { public void Run() { new List<int> { 1 }.ForEach(async _ => { Func<Task> close = async () => { CHANGE }; await close(); }); } }")]
    [InlineData("internal class S { public S(SalesContext context) : this(1) { _ = RunAsync(); async Task RunAsync() { CHANGE } } public S(int id = 1) { } }")]
    public async Task An_item_is_followed_wherever_the_code_and_the_List_Context_are(string file)
    {
        var warnings = await Application.WarningsOfAsync(file.Replace(
            "CHANGE", "var order = await context.Orders.FirstAsync(); order.Stage = \"Closed\"; await context.SaveChangesAsync();", StringComparison.Ordinal));

        Assert.Equal("order.Stage", Assert.Single(warnings).At);
    }

    [Fact]
    public async Task An_item_is_followed_in_a_List_Context_of_the_applications_own() =>
        Assert.Equal("order.Stage", Assert.Single(await Application.WarningsOfAsync("""
            internal class ClosingContext(ListContextOptions options) : ListContext(options)
            {
                public ListSet<Order> Orders { get; set; } = null!;

                public async Task CloseAsync(int id)
                {
                    var order = await Orders.SingleAsync(o => o.Id == id);
                    order.Stage = "Closed";
                    await SaveChangesAsync();
                }

                protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales");
            }
            """)).At);

    [Fact]
    public async Task An_item_is_followed_to_a_save_that_the_List_Context_overrides() =>
        Assert.Equal("order.Stage", Assert.Single(await Application.WarningsOfAsync("""
            internal class LoggingContext(ListContextOptions options) : SalesContext(options)
            {
                public override Task<int> SaveChangesAsync(CancellationToken cancellationToken = default) => base.SaveChangesAsync(cancellationToken);
            }

            internal class TimingContext(ListContextOptions options) : LoggingContext(options)
            {
                public override Task<int> SaveChangesAsync(CancellationToken cancellationToken = default) => base.SaveChangesAsync(cancellationToken);
            }

            internal class OrderService(TimingContext context)
            {
                public async Task CloseAsync(int id)
                {
                    var order = await context.Orders.SingleAsync(o => o.Id == id);
                    order.Stage = "Closed";
                    await context.SaveChangesAsync();
                }
            }
            """)).At);

    [Fact]
    public async Task An_item_of_any_Entity_is_followed() =>
        Assert.Contains("'T.Stage'", Assert.Single(await Application.WarningsOfAsync("""
            internal interface IHasStage { int Id { get; } string? Stage { get; set; } }

            internal class Stages<T>(SalesContext context) where T : class, IHasStage, new()
            {
                public async Task CloseAsync()
                {
                    foreach (var item in await context.Set<T>().ToListAsync()) { item.Stage = "Closed"; }
                    await context.SaveChangesAsync();
                }
            }
            """)).Message);

    /// <summary>Which Entity it is may turn out only when the code runs.</summary>
    [Theory]
    [InlineData("foreach (var item in items) { if (item is Order order) { context.Orders.Update(order); } }")]
    [InlineData("foreach (var item in items) { if (item is TOther other) { context.Set<TOther>().Update(other); } }")]
    [InlineData("context.Orders.UpdateRange(items.OfType<Order>());")]
    public async Task Nothing_is_reported_if_an_item_of_any_Entity_is_registered_as_one_of_its_own(string registration) =>
        Assert.Empty(await Application.WarningsOfAsync($$"""
            internal interface IHasStage { string? Stage { get; set; } }

            internal class Stages<T, TOther>(SalesContext context) where T : class, IHasStage, new() where TOther : class, new()
            {
                public async Task CloseAsync()
                {
                    var items = await context.Set<T>().ToListAsync();
                    foreach (var item in items) { item.Stage = "Closed"; }
                    {{registration}}
                    await context.SaveChangesAsync();
                }
            }
            """));

    /// <summary>An item that is shown after it was saved is the usual end of a web request.</summary>
    [Theory]
    [InlineData("Task<Order>", "order")]
    [InlineData("Task<IResult>", "Results.Ok(order)")]
    [InlineData("Task<IResult>", "Results.Created($\"/orders/{order.Id}\", order)")]
    [InlineData("Task<Microsoft.AspNetCore.Http.HttpResults.Ok<Order>>", "TypedResults.Ok(order)")]
    [InlineData("Task<IActionResult>", "Ok(order)")]
    [InlineData("Task<IActionResult>", "View(order)")]
    [InlineData("Task<ActionResult<Order>>", "order")]
    [InlineData("Task<string?>", "order.Title")]
    public async Task An_item_is_followed_though_it_is_the_answer(string returns, string answer)
    {
        var warnings = await Application.WarningsOfAsync($$"""
            using Microsoft.AspNetCore.Http;
            using Microsoft.AspNetCore.Mvc;

            public class OrdersController(SalesContext context) : Controller
            {
                public async {{returns}} CloseAsync(int id)
                {
                    var order = await context.Orders.SingleAsync(o => o.Id == id);
                    order.Stage = "Closed";
                    await context.SaveChangesAsync();
                    return {{answer}};
                }
            }
            """);

        Assert.Equal("order.Stage", Assert.Single(warnings).At);
    }

    [Fact]
    public async Task An_item_is_followed_in_a_minimal_API() =>
        Assert.Equal("order.Stage", Assert.Single(await Application.WarningsOfAsync("""
            using Microsoft.AspNetCore.Builder;
            using Microsoft.AspNetCore.Http;

            internal static class Api
            {
                public static void Map(WebApplication app) =>
                    app.MapPost("/orders/{id}/close", async (int id, SalesContext context) =>
                    {
                        if (await context.Orders.FindAsync(id) is not { } order)
                        {
                            return Results.NotFound();
                        }

                        order.Stage = "Closed";
                        await context.SaveChangesAsync();
                        return Results.Ok(order);
                    });
            }
            """)).At);

    [Theory]
    [InlineData("await other.SaveChangesAsync();")]
    [InlineData("await holder.Context.SaveChangesAsync();")]
    [InlineData("await SaveAsync();")]
    public async Task Nothing_is_reported_if_it_is_not_known_that_the_List_Context_of_the_item_saves(string save) =>
        Assert.Empty(await Application.WarningsOfAsync($$"""
            internal class Holder { public SalesContext Context { get; set; } = null!; }

            internal class OrderService(SalesContext context, SalesContext other, Holder holder)
            {
                public async Task RunAsync()
                {
                    var order = await context.Orders.FirstAsync();
                    order.Stage = "Closed";
                    {{save}}
                }

                private Task SaveAsync() => context.SaveChangesAsync();
            }
            """));

    [Theory]
    [InlineData("internal class S(SalesContext context) { public async IAsyncEnumerable<Order> RunAsync() { READ yield return order; await context.SaveChangesAsync(); } }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { Order? order = null; await Task.Run(async () => { order = await context.Orders.FirstAsync(); order.Stage = null; await context.SaveChangesAsync(); }); context.Orders.Update(order!); } }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { READ await Task.WhenAll(new[] { 1 }.Select(async _ => { context.Orders.Update(order); await context.SaveChangesAsync(); })); await context.SaveChangesAsync(); } }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { READ try { await context.SaveChangesAsync(); } finally { context.Orders.Update(order); await context.SaveChangesAsync(); } } }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { READ if (order.Customer is { } customer) { customer.City = null; context.Customers.Update(customer); } context.Orders.Update(order); await context.SaveChangesAsync(); } }")]
    [InlineData("internal class S(SalesContext context) { public void Run() { var order = context.Orders.FirstAsync().Result; ref var same = ref order; same.Stage = null; context.Orders.Update(same); context.SaveChangesAsync().Wait(); } }")]
    [InlineData("internal class S(SalesContext context) { public void Run(Order[] all) { var order = context.Orders.FirstAsync().Result; order.Stage = null; ref var first = ref all[0]; first = order; context.Orders.UpdateRange(all); context.SaveChangesAsync().Wait(); } }")]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { var o = await context.Orders.FirstAsync(); if (o is { Customer: { } customer }) { customer.City = null; } await context.SaveChangesAsync(); } }")]
    public async Task Nothing_is_reported_if_another_part_of_the_code_may_register_the_item(string file) =>
        Assert.Empty(await Application.WarningsOfAsync(
            file.Replace("READ", "var order = await context.Orders.FirstAsync(); order.Stage = \"Closed\";", StringComparison.Ordinal)));

    /// <summary>
    /// The time once grew with the third power of the columns, since each may throw: almost a minute for these, which now take a few seconds. An editor goes through them again and again.
    /// The machines that GitHub has take ten times as long, with all the other tests at the same time.
    /// </summary>
    [Theory]
    [InlineData("employee.C# = row[\"C#\"] ?? \"\"; ", 1)]
    [InlineData("employee.C# = row[\"C#\"] ?? \"\"; manager.C# = employee.C# ?? manager.C#; ", 0)]
    [InlineData("employee.C# = row[\"C#\"] ?? \"\"; row[\"C#\"] = employee.C#; ", 1)]
    public async Task An_import_of_many_columns_takes_no_long_build(string column, int warnings)
    {
        var columns = Enumerable.Range(1, 300).Select(number => $"C{number}").ToList();
        var watch = Stopwatch.StartNew();
        var found = await Application.WarningsOfAsync($$"""
            public class Employee { public int Id { get; set; } {{string.Concat(columns.Select(name => $"public string? {name} {{ get; set; }} "))}} }

            internal class Import(ListContext context)
            {
                public async Task RunAsync(IReadOnlyList<Dictionary<string, string?>> rows)
                {
                    foreach (var row in rows)
                    {
                        try
                        {
                            var employee = await context.Set<Employee>().FirstAsync();
                            var manager = await context.Set<Employee>().FirstAsync(e => e.Id == 5);
                            {{string.Concat(columns.Select(name => column.Replace("C#", name, StringComparison.Ordinal)))}}
                            context.Set<Employee>().Update(manager);
                        }
                        catch (FormatException wrong)
                        {
                            Console.WriteLine(wrong.Message);
                        }
                    }

                    await context.SaveChangesAsync();
                }
            }
            """);

        Assert.Equal(warnings, found.Count);
        Assert.InRange(watch.Elapsed, TimeSpan.Zero, TimeSpan.FromMinutes(Environment.GetEnvironmentVariable("GITHUB_ACTIONS") is null ? 0.5 : 4));
    }

    /// <summary>The compiler can take it. The analyzer calls itself for each part, and a stack that is full ends the build without a word on where.</summary>
    [Fact]
    public async Task A_text_of_thousands_of_parts_is_passed_over_and_the_build_goes_on()
    {
        if (OperatingSystem.IsMacOS() && Environment.Version.Major == 8)
        {
            return; // There the first compiler for .NET 8 overflows by itself, for any analyzer that leaves generated code out, as .NET's own do.
        }

        var warnings = await Application.WarningsOfAsync($$"""
            internal class OrderService(SalesContext context)
            {
                public async Task WriteAsync(int id)
                {
                    var text = ""{{string.Concat(Enumerable.Repeat(" + id", 3000))}};
                    context.Orders.Add(new Order { Title = text });
                    await context.SaveChangesAsync();
                }

                public async Task CloseAsync()
                {
                    var order = await context.Orders.FirstAsync();
                    order.Stage = "Closed";
                    await context.SaveChangesAsync();
                }
            }
            """);

        Assert.Equal(["SPLC001 at order.Stage"], warnings.Select(warning => $"{warning.Id} at {warning.At}"));
    }

    /// <summary>As when a change goes onto the item that was read again after a conflict, or into a copy.</summary>
    [Theory]
    [InlineData("var now = await context.Orders.SingleAsync(o => o.Id == id); now.Stage = order.Stage; context.Orders.Update(now, o => o.Stage);")]
    [InlineData("var now = await context.Orders.SingleAsync(o => o.Id == id); now.Stage = order.Stage ?? \"Planned\"; context.Orders.Update(now, o => o.Stage);")]
    [InlineData("var now = await context.Orders.SingleAsync(o => o.Id == id); now.Stage = id > 5 ? order.Stage : null; context.Orders.Update(now, o => o.Stage);")]
    [InlineData("var now = await context.Orders.SingleAsync(o => o.Id == id); now.Stage += order.Stage; context.Orders.Update(now, o => o.Stage);")]
    [InlineData("var now = await context.Orders.SingleAsync(o => o.Id == id); if (order.Stage is { } mine) { now.Stage = mine; } context.Orders.Update(now, o => o.Stage);")]
    [InlineData("context.Orders.Update(new Order { Id = order.Id, Stage = order.Stage }, o => o.Stage);")]
    [InlineData("var mine = order.Stage; context.Orders.Update(new Order { Id = order.Id, Stage = mine }, o => o.Stage);")]
    [InlineData("context.Orders.Update(Same(new Order { Id = order.Id, Stage = order.Stage }), o => o.Stage);")]
    [InlineData("context.Orders.Add(new Order { Title = \"Copy: \" + order.Stage });")]
    [InlineData("context.Orders.Add(new Order { Title = $\"Copy: {order.Stage.Trim()}\" });")]
    [InlineData("context.Orders.Add(new Order { Title = string.Concat(order.Stage, \" (copy)\") });")]
    [InlineData("context.Orders.Add(new Order { Link = new HyperlinkValue(\"https://contoso.com\", order.Stage) });")]
    [InlineData("context.Customers.Add(new Customer { Title = order.Stage });")]
    [InlineData("var customer = new Customer(); customer.Title = order.Stage; context.Customers.AddRange([customer]);")]
    public async Task Nothing_is_reported_if_what_was_set_is_saved_through_another_object(string save) =>
        Assert.Empty(await Application.WarningsInAsync($"""
            var order = await context.Orders.SingleAsync(o => o.Id == id);
            order.Stage = stage.Trim();
            {save}
            await context.SaveChangesAsync();
            static Order Same(Order one) => one;
            """));

    [Fact]
    public async Task Nothing_is_reported_if_what_was_set_on_the_items_of_a_list_is_saved_through_others() =>
        Assert.Empty(await Application.WarningsInAsync("""
            var orders = await context.Orders.ToListAsync();
            foreach (var order in orders) { order.Stage = stage; }
            context.Orders.UpdateRange(orders.Select(o => new Order { Id = o.Id, Stage = o.Stage }), o => o.Stage, overwrite: true);
            await context.SaveChangesAsync();
            """));

    [Theory]
    [InlineData("order.Stage = stage; context.Orders.Add(new Order { Title = order.Title });")] // Another property.
    [InlineData("context.Customers.Add(new Customer { Title = order.Stage }); order.Stage = stage;")] // What it was before.
    [InlineData("var before = order.Stage; order.Stage = stage; context.Customers.Add(new Customer { Title = before });")]
    [InlineData("order.Stage = stage; context.Orders.Add(new Order { Id = order.Id }); Console.WriteLine(new { order.Stage });")] // Only shown.
    [InlineData("order.Stage = stage; context.Orders.Add(new Order()); Console.WriteLine(new Row { Stage = order.Stage });")]
    [InlineData("order.Stage = stage; order.Stage = order.Stage.Trim(); context.Orders.Add(new Order());")] // The same item.
    public async Task An_item_is_reported_if_another_object_does_not_save_what_was_set_on_it(string change) =>
        Assert.Contains("'Order.Stage'", Assert.Single(await Application.WarningsOfAsync($$"""
            internal class Row { public string? Stage { get; set; } }

            internal class OrderService(SalesContext context)
            {
                public async Task RunAsync(int id, string stage)
                {
                    var order = await context.Orders.SingleAsync(o => o.Id == id);
                    {{change}}
                    await context.SaveChangesAsync();
                }
            }
            """)).Message, StringComparison.Ordinal);

    /// <summary>A value that goes where the analyzer does not see what becomes of it may be saved there.</summary>
    [Theory]
    [InlineData("context.Orders.Update(new Order(order.Id, order.Stage), o => o.Stage);")]
    [InlineData("context.Orders.Update(Order.ForStage(order.Id, order.Stage), o => o.Stage);")]
    [InlineData("Register(order.Id, order.Stage);")]
    [InlineData("var change = new Change(order.Id, order.Stage); context.Orders.Update(change.ToEntity(), o => o.Stage);")]
    [InlineData("var stage = order.Stage = \"x\"; context.Customers.Add(new Customer { City = stage });")]
    [InlineData("var (title, stage) = (order.Title, order.Stage); context.Customers.Add(new Customer { City = stage });")]
    [InlineData("string? title, stage; (title, stage) = (order.Title, order.Stage); context.Customers.Add(new Customer { Title = title, City = stage });")]
    [InlineData("var customer = new Customer(); context.Customers.Add(customer); (customer.Title, customer.City) = (order.Title, order.Stage);")]
    [InlineData("var text = \"Was: \"; text += order.Stage; context.Customers.Add(new Customer { City = text });")]
    [InlineData("_stage = order.Stage; Flush();")]
    [InlineData("Stage = order.Stage; Flush();")]
    [InlineData("_changes.Add(new Change(order.Id, order.Stage)); Flush();")]
    [InlineData("_changes.Add(new Change { Id = order.Id, Stage = order.Stage }); Flush();")]
    [InlineData("_stages[order.Id] = order.Stage; Flush();")]
    [InlineData("var stages = new Dictionary<int, string?>(); stages[order.Id] = order.Stage; Register(stages);")]
    [InlineData("var stages = new Dictionary<int, string?> { [order.Id] = order.Stage }; Register(stages);")]
    [InlineData("var stages = new Dictionary<int, string?>(); stages.TryAdd(order.Id, order.Stage); Register(stages);")]
    [InlineData("var changes = new List<Change> { new(order.Id, order.Stage) }; foreach (var one in changes) { Register(one); }")]
    [InlineData("var stages = new string?[1]; stages[0] = order.Stage; context.Customers.Add(new Customer { City = stages[0] });")]
    [InlineData("var text = new System.Text.StringBuilder(); text.Append(\"Was: \").Append(order.Stage); context.Customers.Add(new Customer { City = text.ToString() });")]
    [InlineData("var text = new System.Text.StringBuilder(); text.Append($\"Was: {order.Stage}\"); context.Customers.Add(new Customer { City = text.ToString() });")]
    [InlineData("var change = new Change { Id = order.Id, Stage = order.Stage }; context.Orders.Update(change.ToEntity(), o => o.Stage);")]
    [InlineData("var change = new Change(); change.Stage = order.Stage; Register(change);")]
    [InlineData("var change = new Change() with { Stage = order.Stage }; Register(change);")]
    [InlineData("var change = new Change(); var same = change; change.Stage = order.Stage; Register(same);")]
    [InlineData("var change = new Change(); _changes.Add(change); change.Stage = order.Stage; Flush();")]
    [InlineData("var changes = new List<Change>(); var change = new Change(); changes.Add(change); change.Stage = order.Stage; foreach (var one in changes) { Register(one); }")]
    [InlineData("var changes = new List<Change>(); var change = new Change(); changes.Add(change); change.Stage = order.Stage; context.Customers.AddRange(changes.Select(one => new Customer { City = one.Stage }));")]
    [InlineData("Action<int, string?> register = Register; register(order.Id, order.Stage);")]
    [InlineData("var change = new Change(order.Id, order.Stage); Action flush = change.Register; flush();")]
    [InlineData("Add(); void Add() => context.Customers.Add(new Customer { City = order.Stage });")]
    [InlineData("Action add = () => context.Customers.Add(new Customer { City = order.Stage }); add();")]
    [InlineData("var stage = order.Stage; Add(); void Add() => context.Customers.Add(new Customer { City = stage });")]
    [InlineData("context.Customers.AddRange(new[] { 1, 2 }.Select(_ => new Customer { City = order.Stage }));")]
    [InlineData("var customer = await context.Customers.FirstAsync(); customer.City = order.Stage; RegisterCustomer(customer);")]
    [InlineData("var customer = new Customer { Orders = [] }; context.Customers.Add(customer); customer.Tags.Add(order.Stage);")]
    [InlineData("if (Enum.TryParse(order.Stage, out DayOfWeek day)) { context.Customers.Add(new Customer { City = day.ToString() }); }")]
    [InlineData("dynamic registrar = this; registrar.Register(order.Id, order.Stage);")]
    public async Task Nothing_is_reported_if_what_was_set_goes_where_it_may_be_saved(string gives) => Assert.Empty(await WarningsOfClosingAsync(gives));

    /// <summary>A log, a comparison and a text that is only written out save nothing.</summary>
    [Theory]
    [InlineData("logger.LogInformation(\"{Stage}\", order.Stage);")]
    [InlineData("Log.Closed(logger, order.Stage);")]
    [InlineData("Console.WriteLine(\"{0} is {1}\", order.Id, order.Stage);")]
    [InlineData("Console.WriteLine(order.Stage.ToString(System.Globalization.CultureInfo.InvariantCulture));")]
    [InlineData("Console.WriteLine(string.Format(System.Globalization.CultureInfo.InvariantCulture, \"{0}\", order.Stage));")]
    [InlineData("var text = \"Now: \"; text += order.Stage; Console.WriteLine(text);")]
    [InlineData("var text = new System.Text.StringBuilder(); text.Append(order.Stage); Console.WriteLine(text.ToString());")]
    [InlineData("var (title, stage) = (order.Title, order.Stage); Console.WriteLine(title + stage);")]
    [InlineData("Console.WriteLine(string.Join(\", \", orders.Select(o => o.Stage).ToList()));")]
    [InlineData("orders.Select(o => o.Stage).ToList().ForEach(s => Console.WriteLine(s));")]
    [InlineData("if (order.Stage == \"Planned\" || string.IsNullOrEmpty(order.Stage) || allowed.Contains(order.Stage)) { Console.WriteLine(id); }")]
    [InlineData("if (allowed.Any(one => one == order.Stage)) { Console.WriteLine(id); }")]
    [InlineData("var customer = await context.Customers.FirstOrDefaultAsync(c => c.City == order.Stage); Console.WriteLine(customer?.Id);")]
    [InlineData("var row = new Change(order.Id, order.Stage); Console.WriteLine(row);")]
    [InlineData("var row = new Change { Stage = order.Stage }; Console.WriteLine(row.Stage);")]
    [InlineData("var rows = new List<Change>(); rows.Add(new Change(order.Id, order.Stage)); Console.WriteLine(rows.Count);")]
    [InlineData("_ = order.Stage;")]
    public async Task An_item_is_reported_if_what_was_set_on_it_is_only_shown_or_compared(string shows) =>
        Assert.Equal(["order.Stage"], (await WarningsOfClosingAsync(shows)).Select(warning => warning.At));

    private static Task<IReadOnlyList<BuildWarning>> WarningsOfClosingAsync(string andThen, string change = "order.Stage = \"Closed\";") =>
        Application.WarningsOfAsync($$"""
            using Microsoft.Extensions.Logging;

            namespace Contoso.Sales
            {
                public partial class Order
                {
                    public Order() { }

                    public Order(int id, string? stage) => (Id, Stage) = (id, stage);

                    public static Order ForStage(int id, string? stage) => new(id, stage);
                }

                public partial class Customer
                {
                    public List<string?> Tags { get; set; } = [];
                }
            }

            namespace Contoso.Sales.Closing
            {
                internal record Change(int Id = 0, string? Stage = null)
                {
                    public string? Stage { get; set; } = Stage;

                    public Order ToEntity() => new() { Id = Id, Stage = Stage };

                    public void Register() { }
                }

                internal static class Log
                {
                    [LoggerMessage(1, LogLevel.Information, "{Stage}")]
                    public static void Closed(ILogger logger, string? stage) => logger.LogInformation(1, "{Stage}", stage);
                }

                internal class OrderService(SalesContext context, ILogger<OrderService> logger, HashSet<string?> allowed)
                {
                    private readonly Dictionary<int, string?> _stages = [];
                    private readonly List<Change> _changes = [];
                    private string? _stage;

                    public string? Stage { get; set; }

                    public async Task RunAsync(int id)
                    {
                        var order = await context.Orders.SingleAsync(o => o.Id == id);
                        var orders = await context.Orders.ToListAsync();
                        {{change}}
                        {{andThen}}
                        await context.SaveChangesAsync();
                    }

                    private void Register(int id, string? stage) => context.Orders.Update(new Order { Id = id, Stage = stage }, o => o.Stage);

                    private void Register(Change change) => context.Orders.Update(change.ToEntity(), o => o.Stage);

                    private void Register(Dictionary<int, string?> stages) { foreach (var (id, stage) in stages) { Register(id, stage); } }

                    private void RegisterCustomer(Customer customer) => context.Customers.Update(customer);

                    private void Flush() => Register(_stages.Count + _changes.Count, _stage ?? Stage);
                }
            }
            """);

    /// <summary>The same, of what was set on all the items of a list.</summary>
    [Theory]
    [InlineData("var all = orders.Select(o => o.Stage).ToList(); context.Customers.Add(new Customer { City = all[0] });")]
    [InlineData("var stages = orders.Select(o => o.Stage).ToList(); context.Customers.AddRange(stages.Select(s => new Customer { City = s }));")]
    [InlineData("orders.Select(o => o.Stage).ToList().ForEach(s => context.Customers.Add(new Customer { City = s }));")]
    [InlineData("foreach (var change in orders.Select(o => new Change(o.Id, o.Stage))) { context.Orders.Update(change.ToEntity(), o => o.Stage); }")]
    [InlineData("orders.Select(o => new Change(o.Id, o.Stage)).ToList().ForEach(Register);")]
    public async Task Nothing_is_reported_if_what_was_set_on_the_items_of_a_list_goes_where_it_may_be_saved(string gives) =>
        Assert.Empty(await WarningsOfClosingAsync(gives, "foreach (var one in orders) { one.Stage = \"Closed\"; }"));

    /// <summary>What the guide to saving says is missed. The rest of it is in the tests above.</summary>
    [Theory]
    [InlineData("order.Customer!.City = \"Odense\";")]
    [InlineData("order.Tags!.Add(\"late\");")]
    [InlineData("Map(stage, order);")]
    public async Task Nothing_is_reported_of_a_related_item_an_added_value_or_a_mapper(string change) =>
        Assert.Empty(await Application.WarningsInAsync($"""
            var order = await context.Orders.Include(o => o.Customer).SingleAsync(o => o.Id == id);
            {change}
            await context.SaveChangesAsync();
            static void Map(string from, Order to) => to.Stage = from;
            """));

    [Fact]
    public async Task The_warning_can_be_turned_off_where_an_item_is_changed_only_to_be_shown() =>
        Assert.Empty(await Application.WarningsInAsync("""
            var order = await context.Orders.SingleAsync(o => o.Id == id);
            #pragma warning disable SPLC001
            order.Title = order.Title!.Trim();
            #pragma warning restore SPLC001
            await context.SaveChangesAsync();
            Console.WriteLine(order.Title);
            """));

    [Fact]
    public async Task The_guide_to_saving_shows_the_warning()
    {
        var warning = Assert.Single(await Application.WarningsInAsync("""
            var order = await context.Orders.SingleAsync(o => o.Id == id);
            order.Stage = stage;
            await context.SaveChangesAsync();
            """));

        Assert.Contains($"warning {warning.Id}: {warning.Message}", await File.ReadAllTextAsync(Path.Combine(Repository.Folder, "docs", "saving.md")));
    }
}
