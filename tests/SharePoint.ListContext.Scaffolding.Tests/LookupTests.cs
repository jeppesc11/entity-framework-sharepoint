using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>Lookup columns: a navigation where their List is scaffolded too, a field value and a warning where it is not.</summary>
public sealed class LookupTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/customer-1";

    private static readonly ScaffoldOptions Options = new("PortalContext", "Contoso.Portal");

    private static readonly SelectedList Customers =
        Selected.List("CustomerSite", "Lists/Customers", [new ColumnSchema("Title", "Title", "Text")], Guid.NewGuid()) with { EntityName = "Customer" };

    [Fact]
    public async Task A_lookup_to_a_scaffolded_List_is_a_navigation_that_Include_follows_and_an_id_that_is_written()
    {
        var orders = Orders(new ColumnSchema("Sold_x0020_to", "Sold to", "Lookup") { LookupList = Customers.Schema.Id, Required = true });
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, Customers.Schema);
        gateway.AddList(Site, orders.Schema).Rows.Add(new SharePointRow(1, new Dictionary<string, object?>
        {
            ["Sold_x0020_to"] = new FieldLookupValue(7),
            ["SoldTo_Title"] = new Projected(7, "Contoso"),
        }));
        var code = CodeGenerator.Generate([orders, Customers], Options);
        var assembly = GeneratedAssembly.Compile(code.Files, """
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    Order order = (await context.Orders.Include(o => o.SoldTo).ToListAsync())[0];
                    Customer? customer = order.SoldTo;
                    int? id = order.SoldToId;
                    context.Orders.Add(new Order { SoldToId = 8 });
                    await context.SaveChangesAsync();
                    return (id, customer?.Id, customer?.Title);
                }
            }
            """);
        await using var context = ContextOn(gateway, assembly);

        await context.ValidateModelAsync();
        Assert.Equal(((int?)7, (int?)7, "Contoso"), await assembly.RunAsync(context));
        Assert.Contains("\"Sold_x0020_toId\":8", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
        Assert.Empty(code.Warnings);
    }

    [Fact]
    public async Task A_multi_value_lookup_to_a_scaffolded_List_is_a_collection_that_Include_follows_and_ids_that_are_written()
    {
        var orders = Orders(new ColumnSchema("Buyers", "Buyers", "LookupMulti") { LookupList = Customers.Schema.Id });
        var gateway = new FakeSharePointGateway();
        var customers = gateway.AddList(Site, Customers.Schema);
        customers.Rows.Add(new SharePointRow(7, new Dictionary<string, object?> { ["Title"] = "Contoso" }));
        customers.Rows.Add(new SharePointRow(8, new Dictionary<string, object?> { ["Title"] = "Fabrikam" }));
        gateway.AddList(Site, orders.Schema).Rows.Add(new SharePointRow(1, new Dictionary<string, object?>
        {
            ["Buyers"] = new FieldValueCollection(new[] { 8, 7 }.Select(id => new FieldLookupValue(id))),
        }));
        var code = CodeGenerator.Generate([orders, Customers], Options);
        var assembly = GeneratedAssembly.Compile(code.Files, """
            using System.Collections.Generic;
            using System.Linq;
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    Order order = (await context.Orders.Include(o => o.Buyers).ToListAsync())[0];
                    IReadOnlyList<Customer>? buyers = order.Buyers;
                    IReadOnlyList<int>? ids = order.BuyersIds;
                    context.Orders.Add(new Order { BuyersIds = new[] { 9, 10 } });
                    await context.SaveChangesAsync();
                    return string.Join(", ", buyers!.Zip(ids!, (buyer, id) => $"{id} {buyer.Title}"));
                }
            }
            """);
        await using var context = ContextOn(gateway, assembly);

        await context.ValidateModelAsync();
        Assert.Equal("8 Fabrikam, 7 Contoso", await assembly.RunAsync(context));
        Assert.Contains("\"BuyersId\":[9,10]", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
        Assert.Empty(code.Warnings);
    }

    [Fact]
    public async Task A_lookup_to_the_List_itself_and_two_lookups_to_one_List_are_navigations_of_their_own()
    {
        var id = Guid.NewGuid();
        ColumnSchema[] columns =
        [
            new("Previous", "Previous", "Lookup") { LookupList = id },
            new("Buyer", "Buyer", "Lookup") { LookupList = Customers.Schema.Id },
            new("Payer", "Payer", "Lookup") { LookupList = Customers.Schema.Id },
        ];
        var orders = Selected.List("CustomerSite", "Lists/Orders", columns, id) with { EntityName = "Order" };
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, Customers.Schema);
        gateway.AddList(Site, orders.Schema).Rows.AddRange(
        [
            new SharePointRow(2, new Dictionary<string, object?>
            {
                ["Previous"] = new FieldLookupValue(1), ["Buyer"] = new FieldLookupValue(7), ["Payer"] = new FieldLookupValue(8),
                ["Buyer_Title"] = new Projected(7, "Contoso"), ["Payer_Title"] = new Projected(8, "Fabrikam"),
            }),
            new SharePointRow(1, new Dictionary<string, object?> { ["Buyer"] = new FieldLookupValue(7) }),
        ]);
        var code = CodeGenerator.Generate([orders, Customers], Options);
        var assembly = GeneratedAssembly.Compile(code.Files, """
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    var order = (await context.Orders.Include(o => o.Buyer).Include(o => o.Payer).Include(o => o.Previous).ToListAsync())[0];
                    Order? previous = order.Previous;
                    return (order.PreviousId, previous?.Id, order.Buyer?.Title, order.Payer?.Title);
                }
            }
            """);
        await using var context = ContextOn(gateway, assembly);

        await context.ValidateModelAsync();
        Assert.Equal(((int?)1, (int?)1, "Contoso", "Fabrikam"), await assembly.RunAsync(context));
        Assert.Empty(code.Warnings);
    }

    [Fact]
    public void Navigations_and_ids_whose_names_are_taken_get_a_number_and_a_column_named_like_one_keeps_its_name()
    {
        ColumnSchema[] columns =
        [
            // Named like the Entity, which no property can be.
            new("Order", "Order", "Lookup") { LookupList = Customers.Schema.Id },
            new("Customer", "Customer", "Lookup") { LookupList = Customers.Schema.Id },
            new("CustomerId", "Customer id", "Integer"),
            new("customer_x0020_", "customer", "LookupMulti") { LookupList = Customers.Schema.Id },
        ];

        foreach (var order in new[] { columns, [.. Enumerable.Reverse(columns)] })
        {
            var code = CodeGenerator.Generate([Orders(order), Customers], Options);

            var assembly = GeneratedAssembly.Compile(code.Files);
            using var context = ContextOn(new FakeSharePointGateway(), assembly);
            var entity = context.Model.GetEntity(assembly.Type("Contoso.Portal.Order"));
            Assert.Equal(
                ["Customer Customer CustomerId2", "Order Order2 OrderId"],
                entity.Relationships.OfType<SingleLookupRelationship>().Select(r => $"{r.LookupColumn} {r.Navigation.Name} {r.IdProperty!.Name}").Order(StringComparer.Ordinal));
            var several = Assert.Single(entity.Relationships.OfType<MultiLookupRelationship>());
            Assert.Equal(("customer_x0020_", "Customer2", "CustomerIds"), (several.LookupColumn, several.Navigation.Name, several.IdProperty!.Name));
            Assert.Equal(("CustomerId", "CustomerId"), entity.Columns.Select(c => (c.ColumnName, c.Property.Name)).Single());
        }
    }

    [Fact]
    public void A_navigation_and_its_id_are_written_together_with_the_column_s_comment()
    {
        var code = CodeGenerator.Generate(
            [
                Orders(
                    new ColumnSchema("Sold_x0020_to", "Sold to", "Lookup") { LookupList = Customers.Schema.Id, Required = true },
                    new ColumnSchema("Buyers", "Buyers", "LookupMulti") { LookupList = Customers.Schema.Id }),
                Customers,
            ],
            Options);

        Assert.Contains(
            """
            using System.Collections.Generic;

            namespace Contoso.Portal;

            /// <summary>An item of the List <c>Lists/Orders</c>.</summary>
            public partial class Order
            {
                /// <summary>The item's id.</summary>
                public int Id { get; set; }

                /// <summary>Sold to: the item's id, which is what is saved.</summary>
                /// <remarks>Required.</remarks>
                public int? SoldToId { get; set; }

                /// <summary>Sold to: the item itself, which <c>Include</c> fills. SharePoint joins it.</summary>
                /// <remarks>Required.</remarks>
                public Customer? SoldTo { get; set; }

                /// <summary>Buyers: the items' ids, which are what is saved.</summary>
                public IReadOnlyList<int>? BuyersIds { get; set; }

                /// <summary>Buyers: the items themselves, which <c>Include</c> fills. They are fetched separately, since SharePoint cannot join through a lookup with several values. Filtering on any column of theirs but the id takes one more request.</summary>
                public IReadOnlyList<Customer>? Buyers { get; set; }
            }

            """.ReplaceLineEndings("\n"),
            code.Files[0].Content);
        Assert.Contains(
            """
                    model.Entity<Order>()
                        .ToList("Lists/Orders")
                        .InSiteRole("CustomerSite")
                        .HasOne(e => e.SoldTo).ViaLookup("Sold_x0020_to", e => e.SoldToId)
                        .HasMany(e => e.Buyers).ViaLookup("Buyers", e => e.BuyersIds);

            """.ReplaceLineEndings("\n"),
            code.Files[2].Content);
    }

    /// <summary>
    /// The scaffolding knows by itself which columns come with a join, since it does not use the library (ADR 0006). Here what it writes is held against the
    /// requests that the library plans.
    /// </summary>
    [Theory]
    [InlineData("Text", true)]
    [InlineData("Note", false)]
    [InlineData("Choice", false)]
    [InlineData("MultiChoice", false)]
    [InlineData("Number", true)]
    [InlineData("Currency", true)]
    [InlineData("Integer", false)]
    [InlineData("Boolean", false)]
    [InlineData("DateTime", true)]
    [InlineData("User", false)]
    [InlineData("UserMulti", false)]
    [InlineData("URL", false)]
    [InlineData("TaxonomyFieldType", false)]
    [InlineData("TaxonomyFieldTypeMulti", false)]
    [InlineData("Lookup", false)]
    [InlineData("LookupMulti", false)]
    [InlineData("Calculated", true, "Text")]
    [InlineData("Calculated", false, "Number")]
    public async Task The_comment_of_a_navigation_tells_of_the_request_that_Include_takes_for_what_a_join_does_not_bring(
        string columnType, bool comesWithJoin, string? resultType = null)
    {
        // The second is a navigation of the customer's own, if the type is a lookup's.
        foreach (var points in new[] { (Guid?)null, Customers.Schema.Id })
        {
            var value = new ColumnSchema("Value", "Value", columnType) { LookupList = columnType.StartsWith("Lookup") ? points : null, ResultType = resultType };
            var customers = Customers with { Schema = Customers.Schema with { Columns = [new("Title", "Title", "Text"), value] } };
            var orders = Orders(new ColumnSchema("Customer", "Customer", "Lookup") { LookupList = customers.Schema.Id });
            var gateway = new FakeSharePointGateway();
            gateway.AddList(Site, customers.Schema);
            gateway.AddList(Site, orders.Schema);
            var code = CodeGenerator.Generate([orders, customers], Options);
            var assembly = GeneratedAssembly.Compile(code.Files, """
                using System.Linq;
                using System.Threading.Tasks;
                using Contoso.Portal;
                using SharePoint.Lists;

                internal static class Program
                {
                    public static async Task<object> RunAsync(PortalContext context) =>
                        string.Join(", ", (await context.Orders.Include(o => o.Customer).ToQueryPlanAsync()).Steps.Select(step => step.Kind));
                }
                """);
            await using var context = ContextOn(gateway, assembly);

            Assert.Equal(comesWithJoin ? "Query" : "Query, FollowUpFetch", await assembly.RunAsync(context));
            Assert.Contains(
                "/// <summary>Customer: the item itself, which <c>Include</c> fills. SharePoint joins it" +
                (comesWithJoin ? ".</summary>" : ", but columns such as choices, people and lookups are fetched separately.</summary>"),
                code.Files[0].Content);
        }
    }

    /// <summary>As with what a join brings: the comments are held against the requests that the library plans, for every type of column that is scaffolded.</summary>
    [Theory]
    [InlineData("Text", "Value == \"New\"", false)]
    [InlineData("Text", "Value!.Contains(\"New\")", false)]
    [InlineData("Note", "Value!.Contains(\"New\")", true)]
    [InlineData("Choice", "Value == \"New\"", true)]
    [InlineData("MultiChoice", "Value!.Contains(\"New\")", true)]
    [InlineData("Number", "Value == 1", true)]
    [InlineData("Currency", "Value == 1", true)]
    [InlineData("Integer", "Value == 1", true)]
    [InlineData("Boolean", "Value == true", true)]
    [InlineData("ModStat", "ModerationStatus == 0", true)]
    [InlineData("DateTime", "Value == null", true)]
    [InlineData("User", "Value == 1", true)]
    [InlineData("UserMulti", "Value!.Contains(1)", true)]
    [InlineData("URL", "Value == null", true)]
    [InlineData("TaxonomyFieldType", "Value == null", true)]
    [InlineData("TaxonomyFieldTypeMulti", "Value!.Any()", true)]
    [InlineData("Lookup", "Value == null", true)]
    [InlineData("LookupMulti", "Value!.Any()", true)]
    [InlineData("Calculated", "Value == 1", true, "Number")]
    public async Task A_property_s_comment_tells_of_the_request_that_a_filter_on_it_takes_through_a_lookup(
        string columnType, string condition, bool takesOneMore, string? resultType = null)
    {
        var column = new ColumnSchema(columnType == "ModStat" ? ColumnSchema.ApprovalStatus : "Value", "Value", columnType) { ResultType = resultType };

        var (steps, customer) = await FilteredThroughLookupAsync(column, condition);

        Assert.Equal(takesOneMore ? "ReverseWalk, Query" : "Query", steps);
        Assert.Equal(takesOneMore ? "Value: through a lookup, filtering on this takes one more request." : "Value", SummaryOf(customer, condition.Split(' ', '!')[0]));
    }

    [Theory]
    [InlineData("Value == \"New\"", false)]
    [InlineData("Value != null", false)]
    [InlineData("Value!.Contains(\"New\")", true)]
    [InlineData("Value!.StartsWith(\"New\")", true)]
    public async Task The_comment_of_a_calculated_text_tells_that_only_a_filter_on_a_part_of_it_takes_one_more_request(string condition, bool takesOneMore)
    {
        var (steps, customer) = await FilteredThroughLookupAsync(new ColumnSchema("Value", "Value", "Calculated") { ResultType = "Text" }, condition);

        Assert.Equal(takesOneMore ? "ReverseWalk, Query" : "Query", steps);
        Assert.Equal(
            "Value: through a lookup, filtering on a part of this, with <c>Contains</c> or <c>StartsWith</c>, takes one more request.", SummaryOf(customer, "Value"));
    }

    [Theory]
    [InlineData("Lookup", "RegionId == 1", "Region: the item's id, which is what is saved; through a lookup, filtering on this takes one more request.")]
    [InlineData("LookupMulti", "RegionIds!.Contains(1)", "Region: the items' ids, which are what is saved; through a lookup, filtering on this takes one more request.")]
    public async Task The_ids_of_a_lookup_that_is_followed_itself_have_the_comment_too(string columnType, string condition, string summary)
    {
        // It leads to the List itself, so that the class that has it is one that a lookup leads to.
        var (steps, customer) = await FilteredThroughLookupAsync(new ColumnSchema("Region", "Region", columnType) { LookupList = Customers.Schema.Id }, condition);

        Assert.Equal("ReverseWalk, Query", steps);
        Assert.Equal(summary, SummaryOf(customer, condition.Split(' ', '!')[0]));
        Assert.DoesNotContain("through a lookup, ", SummaryOf(customer, "Region"), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Any()", false)]
    [InlineData("Any(c => c.Id == 1)", false)]
    [InlineData("Any(c => c.Title == \"New\")", true)]
    [InlineData("Any(c => c.Stage == \"New\")", true)]
    public async Task The_comment_of_a_lookup_with_several_values_tells_it_of_every_column_and_those_of_the_class_that_it_leads_to_do_not(string condition, bool takesOneMore)
    {
        var customers = Customers with { Schema = Customers.Schema with { Columns = [new("Title", "Title", "Text"), new("Stage", "Stage", "Choice")] } };
        var orders = Orders(new("Stage", "Stage", "Choice"), new("Buyers", "Buyers", "LookupMulti") { LookupList = customers.Schema.Id });
        var files = CodeGenerator.Generate([orders, customers], Options).Files;

        Assert.Equal(takesOneMore ? "ReverseWalk, Query" : "Query", await StepsOfAsync([orders, customers], files, $"o => o.Buyers!.{condition}"));
        Assert.EndsWith(" Filtering on any column of theirs but the id takes one more request.", SummaryOf(files[0], "Buyers"));
        Assert.Equal(["Stage", "Stage"], [SummaryOf(files[0], "Stage"), SummaryOf(files[1], "Stage")]);
    }

    /// <summary>What docs/scaffolding.md says of a line of text that somebody makes a choice after the Lists were scaffolded.</summary>
    [Fact]
    public async Task ValidateModelAsync_passes_where_a_text_became_a_choice_though_a_filter_through_a_lookup_takes_one_more_request_or_is_refused()
    {
        const string joined = "o => o.Customer!.City == \"Aarhus\" && o.Title == \"Chairs\"", either = "o => o.Customer!.City == \"Aarhus\" || o.Title == \"Chairs\"";
        var asText = Customers with { Schema = Customers.Schema with { Columns = [new("City", "City", "Text")] } };
        var asChoice = asText with { Schema = asText.Schema with { Columns = [new("City", "City", "Choice")] } };
        var orders = Orders(new("Title", "Title", "Text"), new("Customer", "Customer", "Lookup") { LookupList = asText.Schema.Id });
        var files = CodeGenerator.Generate([orders, asText], Options).Files;
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, orders.Schema);
        gateway.AddList(Site, asChoice.Schema);
        await using var context = ContextOn(gateway, GeneratedAssembly.Compile(files));

        await context.ValidateModelAsync();

        Assert.Equal("Query", await StepsOfAsync([orders, asText], files, joined));
        Assert.Equal("Query", await StepsOfAsync([orders, asText], files, either));
        Assert.Equal("ReverseWalk, Query", await StepsOfAsync([orders, asChoice], files, joined));
        await Assert.ThrowsAsync<NotSupportedException>(() => StepsOfAsync([orders, asChoice], files, either));
    }

    [Fact]
    public void A_lookup_to_a_List_that_is_not_scaffolded_is_a_field_value_and_the_warning_names_the_List_to_add()
    {
        var invoices = new SiteList(Guid.NewGuid(), "Lists/Old invoices");
        var files = new SiteList(Guid.NewGuid(), "Shared Documents") { IsDocumentLibrary = true };
        var elsewhere = Guid.NewGuid();
        ColumnSchema[] columns =
        [
            new("Customer", "Customer", "Lookup") { LookupList = Customers.Schema.Id },
            new("Invoice", "Invoice", "Lookup") { LookupList = invoices.Id },
            new("Files", "Files", "LookupMulti") { LookupList = files.Id },
            new("Elsewhere", "Elsewhere", "Lookup") { LookupList = elsewhere },
        ];
        var orders = Orders(columns) with { SiteLists = [invoices, files] };

        // A List on another Site has the same id, as in Sites made from one template.
        var code = CodeGenerator.Generate([orders, Customers, Selected.List("Hub", "Lists/Invoices", [], invoices.Id) with { EntityName = "HubInvoice" }], Options);

        var order = GeneratedAssembly.Compile(code.Files).Type("Contoso.Portal.Order");
        Assert.Equal(
            [("CustomerId", typeof(int?)), ("Invoice", typeof(LookupItemValue)), ("Files", typeof(IReadOnlyList<LookupItemValue>)), ("Elsewhere", typeof(LookupItemValue))],
            order.GetProperties().Where(p => p.Name is not ("Id" or "Customer")).Select(p => (p.Name, p.PropertyType)));
        Assert.Equal(
            [
                "Entity Order (List Lists/Orders in Site Role CustomerSite) cannot be added, nor updated without naming the properties to write, since the " +
                "library does not write Invoice (a lookup read as a field value), Files (a lookup read as a field value) and Elsewhere (a lookup read as a field value). " +
                "To do either, mark each as only read with HasReadOnlyColumn(e => e.Invoice), HasReadOnlyColumn(e => e.Files) and HasReadOnlyColumn(e => e.Elsewhere), or scaffold the List Invoice points at too.",
                "Order.Invoice is a field value and no navigation, since its List, Lists/Old invoices in Site Role CustomerSite, is not scaffolded: scaffold it too, with --list \"CustomerSite:Lists/Old invoices\".",
                "Order.Files is a field value and no navigation, since its List, Shared Documents in Site Role CustomerSite, is a document library, which cannot be scaffolded.",
                $"Order.Elsewhere is a field value and no navigation, since its List was not found on the Site in Site Role CustomerSite: it is on another Site, was deleted, or you have no access to it. All that is known of it is its id, {elsewhere}.",
            ],
            code.Warnings);
    }

    /// <summary>The steps of a query for the orders whose customer meets a condition, and the customer's file.</summary>
    /// <param name="column">A column of the customers, beside their title.</param>
    /// <param name="condition">The condition, as it goes on from the customer.</param>
    private static async Task<(string Steps, ScaffoldedFile Customer)> FilteredThroughLookupAsync(ColumnSchema column, string condition)
    {
        var customers = Customers with { Schema = Customers.Schema with { Columns = [new("Title", "Title", "Text"), column], RequiresApproval = column.IsApprovalStatus } };
        var orders = Orders(new ColumnSchema("Customer", "Customer", "Lookup") { LookupList = customers.Schema.Id });
        var files = CodeGenerator.Generate([orders, customers], Options).Files;
        return (await StepsOfAsync([orders, customers], files, $"o => o.Customer!.{condition}"), files[1]);
    }

    /// <summary>The steps of a query for orders that meet a condition.</summary>
    private static async Task<string> StepsOfAsync(IReadOnlyList<SelectedList> lists, IReadOnlyList<ScaffoldedFile> files, string condition)
    {
        var gateway = new FakeSharePointGateway();
        foreach (var list in lists)
        {
            gateway.AddList(Site, list.Schema);
        }

        var assembly = GeneratedAssembly.Compile(files, $$"""
            using System.Linq;
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context) =>
                    string.Join(", ", (await context.Orders.Where({{condition}}).ToQueryPlanAsync()).Steps.Select(step => step.Kind));
            }
            """);
        await using var context = ContextOn(gateway, assembly);
        return (string)await assembly.RunAsync(context);
    }

    /// <summary>The summary that a property has in a file.</summary>
    private static string SummaryOf(ScaffoldedFile file, string property)
    {
        var lines = file.Content.Split('\n');
        var summary = lines.Take(Array.FindIndex(lines, line => line.EndsWith($" {property} {{ get; set; }}", StringComparison.Ordinal))).Last(line => line.Contains("<summary>"));
        return summary.Trim().Replace("/// <summary>", "").Replace("</summary>", "");
    }

    private static SelectedList Orders(params ColumnSchema[] columns) =>
        Selected.List("CustomerSite", "Lists/Orders", columns, Guid.NewGuid()) with { EntityName = "Order" };

    private static ListContext ContextOn(FakeSharePointGateway gateway, GeneratedAssembly assembly) =>
        assembly.CreateContext(
            "Contoso.Portal.PortalContext",
            new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Site)).UseGateway(gateway));
}
