using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>What the generated code is worth: that it compiles, and that its model works through a real List Context.</summary>
public sealed class GeneratedModelTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/customer-1";

    private static readonly ScaffoldOptions Options = new("PortalContext", "Contoso.Portal");

    [Fact]
    public async Task A_scaffolded_List_validates_and_its_items_are_read()
    {
        ColumnSchema[] columns = [new("Title", "Title", "Text"), new("Amount", "Amount", "Number")];
        var orders = Selected.List("CustomerSite", "Lists/Orders", columns) with { EntityName = "Order" };
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, orders.Schema).Rows.Add(
            new SharePointRow(7, new Dictionary<string, object?> { ["Title"] = "Chairs", ["Amount"] = 12.5 }));

        var code = CodeGenerator.Generate([orders], Options);
        var assembly = GeneratedAssembly.Compile(code.Files, """
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    Order order = (await context.Orders.ToListAsync())[0];
                    int id = order.Id;
                    string? title = order.Title;
                    double? amount = order.Amount;
                    return (id, title, amount);
                }
            }
            """);
        await using var context = ContextOn(gateway, assembly);

        await context.ValidateModelAsync();
        Assert.Equal((7, "Chairs", (double?)12.5), await assembly.RunAsync(context));
        Assert.Empty(code.Warnings);
    }

    [Fact]
    public async Task Lists_with_the_same_URL_in_two_Site_Roles_are_two_Entities_of_one_List_Context()
    {
        const string hub = "https://contoso.sharepoint.com/sites/hub";
        var ofHub = Selected.List("Hub", "Lists/Orders", [new ColumnSchema("Title", "Title", "Text")]);
        var ofCustomer = ofHub with { SiteRole = "CustomerSite" };
        var gateway = new FakeSharePointGateway();
        gateway.AddList(hub, ofHub.Schema).Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Of the hub" }));
        gateway.AddList(Site, ofCustomer.Schema).Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Of the customer" }));

        var code = CodeGenerator.Generate([ofCustomer, ofHub], Options);
        var assembly = GeneratedAssembly.Compile(code.Files, """
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    Orders ofCustomer = (await context.Orders.ToListAsync())[0];
                    Orders2 ofHub = (await context.Orders2.ToListAsync())[0];
                    return (ofHub.Title, ofCustomer.Title);
                }
            }
            """);
        await using var context = assembly.CreateContext(
            "Contoso.Portal.PortalContext",
            new ListContextOptions().BindSiteRole("Hub", new Uri(hub)).BindSiteRole("CustomerSite", new Uri(Site)).UseGateway(gateway));

        await context.ValidateModelAsync();
        Assert.Equal(("Of the hub", "Of the customer"), await assembly.RunAsync(context));
    }

    [Fact]
    public async Task It_reads_the_Sites_it_was_scaffolded_from_unless_the_application_binds_another()
    {
        const string hub = "https://contoso.sharepoint.com/sites/hub";
        const string other = "https://contoso.sharepoint.com/sites/customer-2";
        var products = Selected.List("Hub", "Lists/Products", [new ColumnSchema("Title", "Title", "Text")]) with { Site = new Uri(hub) };
        var orders = Selected.List("CustomerSite", "Lists/Orders", products.Schema.Columns) with { Site = new Uri(Site) };
        var gateway = new FakeSharePointGateway();
        foreach (var (site, list) in new[] { (hub, products), (Site, orders), (other, orders) })
        {
            gateway.AddList(site, list.Schema).Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = $"On {site}" }));
        }

        const string program = """
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context) =>
                    ((await context.Products.ToListAsync())[0].Title, (await context.Orders.ToListAsync())[0].Title);
            }
            """;
        var assembly = GeneratedAssembly.Compile(CodeGenerator.Generate([products, orders], Options).Files, program);
        await using var asScaffolded = assembly.CreateContext("Contoso.Portal.PortalContext", new ListContextOptions().UseGateway(gateway));
        await using var elsewhere = ContextOn(gateway, assembly, other);

        Assert.Equal(($"On {hub}", $"On {Site}"), await assembly.RunAsync(asScaffolded));
        Assert.Equal(($"On {hub}", $"On {other}"), await assembly.RunAsync(elsewhere));
    }

    /// <summary>As docs/scaffolding.md says to read a person's name, since the generated property holds their id.</summary>
    [Fact]
    public async Task A_property_of_your_own_takes_a_column_over_from_the_generated_one()
    {
        var orders = Selected.List("CustomerSite", "Lists/Orders", [new ColumnSchema("Seller", "Seller", "User")]) with { EntityName = "Order" };
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, orders.Schema).Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Seller"] = new StubPersonValue(7, "Ann") }));

        var assembly = GeneratedAssembly.Compile(CodeGenerator.Generate([orders], Options).Files, """
            using System.Threading.Tasks;
            using PnP.Core.Model.SharePoint;
            using SharePoint.Lists;

            namespace Contoso.Portal
            {
                public partial class Order
                {
                    /// <summary>The seller, by name.</summary>
                    public IFieldUserValue? SellerUser { get; set; }
                }

                public partial class PortalContext
                {
                    partial void OnModelCreatingPartial(ListModelBuilder model) =>
                        model.Entity<Order>().Ignore(o => o.Seller).HasColumnName(o => o.SellerUser, "Seller");
                }
            }

            internal static class Program
            {
                public static async Task<object> RunAsync(Contoso.Portal.PortalContext context)
                {
                    var order = await context.Orders.SingleAsync();
                    context.Orders.Add(new Contoso.Portal.Order { SellerUser = order.SellerUser });
                    await context.SaveChangesAsync();
                    return (order.SellerUser?.LookupValue, order.Seller);
                }
            }
            """);
        await using var context = ContextOn(gateway, assembly);

        await context.ValidateModelAsync();
        Assert.Equal(("Ann", (int?)null), await assembly.RunAsync(context));
        Assert.Equal("""{"SellerId":7}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    /// <summary>Nothing changes for an application until its Lists are scaffolded again, whatever version of the library it takes.</summary>
    [Fact]
    public async Task The_files_that_0_1_1_wrote_with_PnP_Core_s_types_compile_and_work_as_before()
    {
        ScaffoldedFile[] files = [new("Product.cs", FieldValuesWrittenBy011.Entity), new("SalesContext.cs", FieldValuesWrittenBy011.Context)];
        var (furniture, office) = (Guid.NewGuid(), Guid.NewGuid());
        var gateway = new FakeSharePointGateway();
        var products = gateway.AddList("https://contoso.sharepoint.com/sites/hub", "Lists/Products")
            .Column("Title", FieldType.Text).Column("Link_x0020_", FieldType.URL).Column("Category", FieldType.Invalid, typeAsString: "TaxonomyFieldType")
            .Column("Topics", FieldType.Invalid, allowsMultipleValues: true, typeAsString: "TaxonomyFieldTypeMulti")
            .Column("Supplier", FieldType.Lookup).Column("Suppliers", FieldType.Lookup, allowsMultipleValues: true).Column("Seller", FieldType.User)
            .Row(1,
                ("Title", "Chairs"), ("Link_x0020_", new FieldUrlValue("https://contoso.com", "Contoso")), ("Category", new FieldTaxonomyValue(furniture, "Furniture")),
                ("Topics", new FieldValueCollection([new FieldTaxonomyValue(office, "Office")])), ("Supplier", new Projected(3, "Fabrikam")),
                ("Suppliers", new FieldValueCollection([new Projected(3, "Fabrikam"), new Projected(4, "Northwind")])))
            .Row(2,
                ("Title", "Samples"), ("Link_x0020_", new StubUrlValue(null, null)), ("Category", new StubTermValue(Guid.Empty, null)),
                ("Topics", new FieldValueCollection()), ("Supplier", new FieldLookupValue(-1)), ("Suppliers", new FieldValueCollection()), ("owshiddenversion", 1));
        products.Terms[furniture] = "Furniture";
        var assembly = GeneratedAssembly.Compile(files, """
            using System.Linq;
            using System.Threading.Tasks;
            using Contoso.Sales;
            using PnP.Core.Model.SharePoint;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(SalesContext context)
                {
                    var products = await context.Products.ToListAsync();
                    var chairs = products[0];
                    context.Products.Add(new Product { Link = new FieldUrlValue("https://contoso.com/lamps"), Category = chairs.Category }, p => new { p.Link, p.Category });
                    context.Products.Update(products[1], p => new { p.Link, p.Category });
                    await context.SaveChangesAsync();
                    return string.Join("\n", products.Select(p =>
                        $"{p.Link!.Url} {p.Category!.Label} {string.Join("+", p.Topics!.Values.OfType<IFieldTaxonomyValue>().Select(t => t.Label))} " +
                        $"{(p.Supplier!.LookupId > 0 ? p.Supplier.LookupValue : "nobody")} {string.Join("+", p.Suppliers!.Values.OfType<IFieldLookupValue>().Select(s => s.LookupValue))}"));
                }
            }
            """);
        await using var context = assembly.CreateContext("Contoso.Sales.SalesContext", new ListContextOptions().UseGateway(gateway));

        await context.ValidateModelAsync();
        Assert.Equal("https://contoso.com Furniture Office Fabrikam Fabrikam+Northwind\n   nobody ", await assembly.RunAsync(context));
        Assert.Equal(
            [
                $$$"""{"Link_x0020_":{"Url":"https://contoso.com/lamps","Description":"https://contoso.com/lamps"},"Category":{"Label":"Furniture","TermGuid":"{{{furniture}}}","WssId":-1}}""",
                """{"Link_x0020_":null,"Category":null}""",
            ],
            Assert.Single(gateway.WriteBatches).Requests.Select(request => request.Body));
    }

    private static ListContext ContextOn(FakeSharePointGateway gateway, GeneratedAssembly assembly, string site = Site) =>
        assembly.CreateContext(
            "Contoso.Portal.PortalContext",
            new ListContextOptions().BindSiteRole("CustomerSite", new Uri(site)).UseGateway(gateway));
}
