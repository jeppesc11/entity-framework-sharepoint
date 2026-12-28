using System.Linq.Expressions;
using System.Globalization;
using System.Xml.Linq;
using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Catalog;

namespace SharePoint.Lists.Tests;

public sealed class MultiValueLookupTests
{
    [Fact]
    public async Task Including_a_multi_value_lookup_plans_an_In_Memory_Join_by_id_never_a_Server_Join()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Products.Include(p => p.Categories).ToQueryPlanAsync();

        Assert.Equal(2, plan.Steps.Count);
        var query = plan.Steps[0];
        Assert.Equal(QueryPlanStepKind.Query, query.Kind);
        Assert.Empty(query.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ProductCategories" /><FieldRef Name="ProductSupplier" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            query.Caml);

        var join = plan.Steps[1];
        Assert.Equal(QueryPlanStepKind.InMemoryJoin, join.Kind);
        Assert.Empty(join.ServerJoins);
        Assert.Equal("Lists/Categories", join.List);
        Assert.Equal(new Uri(CustomerSiteUrl), join.Site);
        Assert.Equal("Categories", join.Navigation);
        Assert.Equal("ID", join.KeyField);
        Assert.Equal(500, join.ChunkSize);
        Assert.Null(join.Chunks);
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><In><FieldRef Name="ID" /><Values><!--at most 500 ID values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Notes" /><FieldRef Name="Rank" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            join.Caml);
        Assert.Contains("In-Memory Join of ProductCategory for Categories from List Lists/Categories", plan.ToString());
        Assert.DoesNotContain("Server Join", plan.ToString());
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Include_fills_each_collection_with_the_referenced_items_in_lookup_order_one_instance_per_item()
    {
        var (gateway, products, categories) = Fake();
        products
            .Row(1, ("Title", "P1"), ("ProductCategories", Lookups(12, 10)), ("ProductSupplier", Relations.NoLookup()))
            .Row(2, ("Title", "P2"), ("ProductCategories", Lookups(10)), ("ProductSupplier", Relations.NoLookup()))
            .Row(3, ("Title", "P3"), ("ProductCategories", Lookups()), ("ProductSupplier", Relations.NoLookup()));
        categories
            .Row(10, ("Title", "Tools"), ("Notes", "Hand tools"), ("Rank", 1d))
            .Row(11, ("Title", "Not referenced"), ("Notes", null), ("Rank", null))
            .Row(12, ("Title", "Garden"), ("Notes", null), ("Rank", 2d));
        await using var context = Context(gateway);

        var result = await context.Products.Include(p => p.Categories).ToListAsync();

        Assert.Equal(["Garden", "Tools"], result[0].Categories!.Select(c => c.Title));
        Assert.Equal([12, 10], result[0].CategoryIds);
        Assert.Equal("Hand tools", result[0].Categories![1].Notes);
        Assert.Equal(2d, result[0].Categories![0].Rank);
        Assert.Same(result[0].Categories![1], Assert.Single(result[1].Categories!));
        Assert.Empty(result[2].Categories!);
        Assert.Empty(result[2].CategoryIds!);

        Assert.Equal(2, gateway.CamlRequests.Count());
        var join = gateway.CamlRequests.Last();
        Assert.Equal(categories.Id, join.ListId);
        Assert.Equal([12, 10], KeysIn(join.ViewXml));
    }

    [Fact]
    public async Task Without_Include_the_ids_are_filled_and_the_collection_is_left_unloaded()
    {
        var (gateway, products, _) = Fake();
        products.Row(1, ("Title", "P1"), ("ProductCategories", Lookups(12, 10)), ("ProductSupplier", Relations.NoLookup()));
        await using var context = Context(gateway);

        var product = Assert.Single(await context.Products.ToListAsync());

        Assert.Equal([12, 10], product.CategoryIds);
        Assert.Null(product.Categories);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task Twelve_hundred_referenced_ids_are_fetched_in_three_chunks_of_at_most_500_and_the_logged_plan_reports_three_chunks()
    {
        var (gateway, products, categories) = Fake();
        for (var id = 1; id <= 600; id++)
        {
            products.Row(id, ("Title", $"P{id}"), ("ProductCategories", Lookups(id, id + 600)), ("ProductSupplier", Relations.NoLookup()));
        }

        for (var id = 1; id <= 1200; id++)
        {
            categories.Row(id, ("Title", $"C{id}"), ("Notes", null), ("Rank", null));
        }

        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));

        var result = await context.Products.Include(p => p.Categories).ToListAsync();

        Assert.All(result, product => Assert.Equal([$"C{product.Id}", $"C{product.Id + 600}"], product.Categories!.Select(c => c.Title)));
        var chunks = gateway.CamlRequests.Where(r => r.ListId == categories.Id).Select(r => KeysIn(r.ViewXml)).ToList();
        Assert.Equal(3, chunks.Count);
        Assert.All(chunks, chunk => Assert.InRange(chunk.Count, 1, 500));
        Assert.Equal(Enumerable.Range(1, 1200), chunks.SelectMany(c => c).Order());

        var logged = log.QueryPlan;
        Assert.Contains("In-Memory Join of ProductCategory for Categories from List Lists/Categories", logged);
        Assert.Contains("matching the ids in lookup column Product.ProductCategories to ID, in chunks of at most 500 keys: 3 chunks", logged);
    }

    [Fact]
    public async Task While_streaming_each_page_is_joined_before_it_is_yielded_and_an_item_referenced_again_is_not_fetched_again()
    {
        var (gateway, products, categories) = Fake();
        products.PageSize = 2;
        products
            .Row(1, ("Title", "P1"), ("ProductCategories", Lookups(10, 11)), ("ProductSupplier", Relations.NoLookup()))
            .Row(2, ("Title", "P2"), ("ProductCategories", Lookups(11)), ("ProductSupplier", Relations.NoLookup()))
            .Row(3, ("Title", "P3"), ("ProductCategories", Lookups(11, 12)), ("ProductSupplier", Relations.NoLookup()));
        foreach (var id in new[] { 10, 11, 12 })
        {
            categories.Row(id, ("Title", $"C{id}"), ("Notes", null), ("Rank", null));
        }

        await using var context = Context(gateway);

        var result = new List<Product>();
        await foreach (var product in context.Products.Include(p => p.Categories).AsAsyncEnumerable())
        {
            Assert.Equal(product.CategoryIds, product.Categories!.Select(c => c.Id));
            result.Add(product);
        }

        Assert.Same(result[0].Categories![1], result[2].Categories![0]);
        Assert.Equal(
            [[10, 11], [12]],
            gateway.CamlRequests.Where(r => r.ListId == categories.Id).Select(r => KeysIn(r.ViewXml)));
    }

    [Fact]
    public async Task No_request_is_sent_to_the_Referenced_List_when_no_row_references_an_item()
    {
        var (gateway, products, _) = Fake();
        products.Row(1, ("Title", "P1"), ("ProductCategories", Lookups()), ("ProductSupplier", Relations.NoLookup()));
        await using var context = Context(gateway);

        var product = Assert.Single(await context.Products.Include(p => p.Categories).ToListAsync());

        Assert.Empty(product.Categories!);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_referenced_item_the_In_Memory_Join_does_not_return_fails_naming_item_List_and_Relationship()
    {
        var (gateway, products, categories) = Fake();
        products.Row(1, ("Title", "P1"), ("ProductCategories", Lookups(10, 13)), ("ProductSupplier", Relations.NoLookup()));
        categories.Row(10, ("Title", "C10"), ("Notes", null), ("Rank", null));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Products.Include(p => p.Categories).ToListAsync());

        Assert.Contains("item 13", error.Message);
        Assert.Contains("Lists/Categories", error.Message);
        Assert.Contains("Product.Categories", error.Message);
    }

    [Fact]
    public async Task A_query_can_include_a_Server_Join_and_an_In_Memory_Join_together()
    {
        var (gateway, products, categories) = Fake();
        products.Row(1,
            ("Title", "P1"), ("ProductCategories", Lookups(10)), ("ProductSupplier", Relations.Lookup(5)),
            ("Supplier_Title", new Projected(5, "Acme")));
        categories.Row(10, ("Title", "C10"), ("Notes", null), ("Rank", null));
        await using var context = Context(gateway);
        var query = context.Products.Include(p => p.Categories).Include(p => p.Supplier);

        var plan = await query.ToQueryPlanAsync();
        var product = Assert.Single(await query.ToListAsync());

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        Assert.Equal(["Supplier"], plan.Steps[0].ServerJoins);
        Assert.DoesNotContain("ProductCategories\" RefType", plan.Steps[0].Caml);
        Assert.Equal("Acme", product.Supplier!.Title);
        Assert.Equal("C10", Assert.Single(product.Categories!).Title);
    }

    [Fact]
    public async Task The_In_Memory_Join_carries_the_incremental_results_flag_and_its_threshold_failure_names_its_List()
    {
        var (gateway, products, categories) = Fake();
        products.Row(1, ("Title", "P1"), ("ProductCategories", Lookups(10)), ("ProductSupplier", Relations.NoLookup()));
        categories.FailsOverThreshold = request => !request.AllowIncrementalResults;
        await using var context = Context(gateway);

        var plan = await context.Products.Include(p => p.Categories).ToQueryPlanAsync();
        var error = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => context.Products.WithoutIncrementalResults().Include(p => p.Categories).ToListAsync());

        Assert.All(plan.Steps, step => Assert.True(step.AllowIncrementalResults));
        Assert.Equal("Lists/Categories", error.List);
    }

    [Fact]
    public async Task A_collection_navigation_over_a_single_value_lookup_column_fails_before_the_query_is_sent()
    {
        var (gateway, products, _) = Fake();
        products.Columns.RemoveAll(c => c.InternalName == "ProductCategories");
        products.Column("ProductCategories", FieldType.Lookup);
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Products.ToListAsync());

        Assert.Contains("'Product.Categories'", error.Message);
        Assert.Contains("'ProductCategories'", error.Message);
        Assert.Contains("single-value Lookup", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    /// <summary>The schema is read once, so a column changed to hold one value is only seen in the rows.</summary>
    [Fact]
    public async Task A_row_whose_column_no_longer_holds_several_values_fails_naming_the_item_and_the_column()
    {
        var (gateway, products, _) = Fake();
        products.Row(1, ("Title", "P1"), ("ProductCategories", Relations.Lookup(3)));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Products.ToListAsync());

        Assert.Contains("Lookup column 'ProductCategories' of item 1 in List Lists/Products", error.Message);
        Assert.Contains("not a collection of lookup values", error.Message);
    }

    [Fact]
    public async Task A_single_navigation_over_a_multi_value_lookup_column_fails_before_the_query_is_sent()
    {
        var (gateway, products, _) = Fake();
        products.Columns.RemoveAll(c => c.InternalName == "ProductSupplier");
        products.Column("ProductSupplier", FieldType.Lookup, allowsMultipleValues: true);
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Products.ToListAsync());

        Assert.Contains("'Product.Supplier'", error.Message);
        Assert.Contains("multi-value lookup column", error.Message);
        Assert.Contains("HasMany", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    /// <summary>With no id property, only the Include reads the column. SharePoint has nothing to join by, so the Supplier would be missing without a word.</summary>
    [Fact]
    public async Task So_does_an_Include_over_a_lookup_without_an_id_property_and_a_query_that_does_not_read_the_column_runs()
    {
        var (gateway, products, _) = Fake();
        products.Columns.RemoveAll(c => c.InternalName == "ProductSupplier");
        products.Column("ProductSupplier", FieldType.Lookup, allowsMultipleValues: true);
        products.Row(1, ("Title", "Chair"));
        await using var context = new SuppliedProductsContext(
            new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Products.Include(p => p.Supplier).ToListAsync());

        Assert.Contains("'SuppliedProduct.Supplier'", error.Message);
        Assert.Contains("multi-value lookup column", error.Message);
        Assert.Contains("HasMany", error.Message);
        Assert.Empty(gateway.CamlRequests);
        Assert.Equal("Chair", Assert.Single(await context.Products.ToListAsync()).Title);
    }

    /// <summary>A product that knows its supplier only by the navigation.</summary>
    public sealed class SuppliedProduct
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Supplier? Supplier { get; set; }
    }

    private sealed class SuppliedProductsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<SuppliedProduct> Products { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Supplier>().ToList("Lists/Suppliers").InSiteRole("CustomerSite");
            model.Entity<SuppliedProduct>().ToList("Lists/Products").InSiteRole("CustomerSite").HasOne(p => p.Supplier).ViaLookup("ProductSupplier");
        }
    }

    [Fact]
    public async Task Validating_the_model_tells_single_from_multi_value_lookup_columns()
    {
        var (gateway, products, _) = Fake();
        await using (var valid = Context(gateway))
        {
            await valid.ValidateModelAsync();
        }

        products.Columns.Clear();
        products
            .Column("Title", FieldType.Text)
            .Column("ProductCategories", FieldType.Lookup)
            .Column("ProductSupplier", FieldType.Lookup, allowsMultipleValues: true);
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains("2 deviations", error.Message);
        Assert.Contains(
            $"Column 'ProductCategories' of List Lists/Products on Site {CustomerSiteUrl} is a single-value lookup column, " +
            "which cannot back the collection navigation of Lookup Relationship 'Product.Categories'",
            error.Message);
        Assert.Contains(
            $"Column 'ProductSupplier' of List Lists/Products on Site {CustomerSiteUrl} is a multi-value lookup column, " +
            "which cannot back the single navigation of Lookup Relationship 'Product.Supplier'",
            error.Message);
    }

    [Fact]
    public void A_collection_navigation_of_a_type_that_cannot_hold_a_List_fails_the_model_build()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new SetNavigationContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(new FakeSharePointGateway())));

        Assert.Contains("'SetBasket.Categories'", error.Message);
        Assert.Contains("HashSet", error.Message);
    }

    [Fact]
    public async Task An_ids_property_named_explicitly_is_filled()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Categories").Column("Title", FieldType.Text).Column("Notes", FieldType.Note).Column("Rank", FieldType.Number);
        gateway.AddList(CustomerSiteUrl, "Lists/Baskets")
            .Column("BasketCategories", FieldType.Lookup, allowsMultipleValues: true)
            .Row(1, ("BasketCategories", Lookups(3, 4)));
        await using var context = new ExplicitIdsContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));

        var basket = Assert.Single(await context.Baskets.ToListAsync());

        Assert.Equal([3, 4], basket.Picked);
    }

    [Fact]
    public async Task An_Entity_included_through_a_Server_Join_gets_the_ids_of_its_multi_value_lookup_from_the_follow_up_fetch()
    {
        var gateway = VendorsFake().Gateway;
        await using var context = Vendors(gateway);
        var query = context.Orders.Include(o => o.Vendor);

        var plan = await query.ToQueryPlanAsync();
        var order = Assert.Single(await query.ToListAsync());

        Assert.Equal(QueryPlanStepKind.FollowUpFetch, plan.Steps[1].Kind);
        Assert.Contains("""<FieldRef Name="VendorCategories" />""", plan.Steps[1].Caml);
        Assert.Equal("Acme", order.Vendor!.Title);
        Assert.Equal([3, 4], order.Vendor.CategoryIds);
        Assert.Null(order.Vendor.Categories);
    }

    [Fact]
    public async Task An_item_reached_through_a_Server_Join_and_an_In_Memory_Join_is_one_complete_instance()
    {
        var (gateway, categories) = ShelvesFake();
        await using var context = Shelves(gateway);

        var shelf = Assert.Single(await context.Shelves.Include(s => s.MainCategory).Include(s => s.Categories).ToListAsync());

        Assert.Same(shelf.MainCategory, shelf.Categories![1]);
        Assert.Equal("Main notes", shelf.MainCategory!.Notes);
        Assert.Equal("Other notes", shelf.Categories[0].Notes);
        // The follow-up fetch completes item 10 for the Server Join; the In-Memory Join fetches only the item not met yet.
        Assert.Equal(
            [[10], [11]],
            gateway.CamlRequests.Where(r => r.ListId == categories.Id).Select(r => KeysIn(r.ViewXml)));
    }

    [Fact]
    public async Task A_join_only_to_filter_leaves_the_In_Memory_Join_to_fetch_the_complete_item()
    {
        var (gateway, _) = ShelvesFake();
        await using var context = Shelves(gateway);

        var shelf = Assert.Single(await context.Shelves.Where(s => s.MainCategory!.Title == "Main").Include(s => s.Categories).ToListAsync());

        Assert.Null(shelf.MainCategory);
        Assert.Equal(["Other notes", "Main notes"], shelf.Categories!.Select(c => c.Notes));
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Categories) ShelvesFake()
    {
        var gateway = new FakeSharePointGateway();
        var categories = gateway.AddList(CustomerSiteUrl, "Lists/Categories")
            .Column("Title", FieldType.Text).Column("Notes", FieldType.Note).Column("Rank", FieldType.Number)
            .Row(10, ("Title", "Main"), ("Notes", "Main notes"), ("Rank", null))
            .Row(11, ("Title", "Other"), ("Notes", "Other notes"), ("Rank", null));
        gateway.AddList(CustomerSiteUrl, "Lists/Shelves")
            .Column("ShelfMain", FieldType.Lookup)
            .Column("ShelfCategories", FieldType.Lookup, allowsMultipleValues: true)
            .Row(1, ("ShelfMain", Relations.Lookup(10)), ("MainCategory_Title", new Projected(10, "Main")), ("ShelfCategories", Lookups(11, 10)));
        return (gateway, categories);
    }

    private static ShelvesContext Shelves(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));

    public sealed class Shelf
    {
        public int Id { get; set; }
        public ProductCategory? MainCategory { get; set; }
        public List<ProductCategory>? Categories { get; set; }
    }

    private sealed class ShelvesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Shelf> Shelves { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
            model.Entity<Shelf>().ToList("Lists/Shelves").InSiteRole("CustomerSite")
                .HasOne(s => s.MainCategory).ViaLookup("ShelfMain")
                .HasMany(s => s.Categories).ViaLookup("ShelfCategories");
        }
    }

    /// <summary>The ids are read with the vendor, which SharePoint projects no lookup of through a join, and lead on in the round after that.</summary>
    [Fact]
    public async Task ThenInclude_goes_on_to_a_multi_value_lookup_from_an_item_that_a_Server_Join_finds()
    {
        var (gateway, vendors, categories) = VendorsFake();
        await using var context = Vendors(gateway);
        var query = context.Orders.Include(o => o.Vendor).ThenInclude(v => v!.Categories);

        var plan = await query.ToQueryPlanAsync();
        var order = Assert.Single(await query.ToListAsync());

        Assert.Equal([null, "Vendor", "Vendor.Categories"], plan.Steps.Select(s => s.Navigation));
        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        Assert.Contains("matching the ids in lookup column Vendor.VendorCategories to ID", plan.Steps[2].ToString());
        Assert.Equal(["Tools", "Garden"], order.Vendor!.Categories!.Select(c => c.Title));
        Assert.Equal([[5], [3, 4]], gateway.CamlRequests.Skip(1).Select(r => KeysIn(r.ViewXml)));
        Assert.Equal([vendors.Id, categories.Id], gateway.CamlRequests.Skip(1).Select(r => r.ListId));
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Vendors, FakeSharePointGateway.FakeList Categories) VendorsFake()
    {
        var gateway = new FakeSharePointGateway();
        var categories = gateway.AddList(CustomerSiteUrl, "Lists/Categories")
            .Column("Title", FieldType.Text).Column("Notes", FieldType.Note).Column("Rank", FieldType.Number)
            .Row(3, ("Title", "Tools"))
            .Row(4, ("Title", "Garden"));
        var vendors = gateway.AddList(CustomerSiteUrl, "Lists/Vendors")
            .Column("Title", FieldType.Text)
            .Column("VendorCategories", FieldType.Lookup, allowsMultipleValues: true)
            .Row(5, ("VendorCategories", Lookups(3, 4)));
        gateway.AddList(CustomerSiteUrl, "Lists/PurchaseOrders")
            .Column("Title", FieldType.Text)
            .Column("OrderVendor", FieldType.Lookup)
            .Row(1, ("Title", "PO1"), ("OrderVendor", Relations.Lookup(5)), ("Vendor_Title", new Projected(5, "Acme")));
        return (gateway, vendors, categories);
    }

    private static VendorsContext Vendors(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));

    public sealed class Vendor
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public List<int>? CategoryIds { get; set; }
        public List<ProductCategory>? Categories { get; set; }
    }

    public sealed class PurchaseOrder
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Vendor? Vendor { get; set; }
    }

    private sealed class VendorsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<PurchaseOrder> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
            model.Entity<Vendor>().ToList("Lists/Vendors").InSiteRole("CustomerSite")
                .HasMany(v => v.Categories).ViaLookup("VendorCategories");
            model.Entity<PurchaseOrder>().ToList("Lists/PurchaseOrders").InSiteRole("CustomerSite")
                .HasOne(o => o.Vendor).ViaLookup("OrderVendor");
        }
    }

    public sealed class SetBasket
    {
        public int Id { get; set; }
        public HashSet<ProductCategory>? Categories { get; set; }
    }

    public sealed class Basket
    {
        public int Id { get; set; }
        public IReadOnlyList<int>? Picked { get; set; }
        public IReadOnlyList<ProductCategory>? Categories { get; set; }
    }

    private sealed class SetNavigationContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<SetBasket> Baskets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
            model.Entity<SetBasket>().ToList("Lists/Baskets").InSiteRole("CustomerSite")
                .HasMany(b => b.Categories).ViaLookup("BasketCategories");
        }
    }

    private sealed class ExplicitIdsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Basket> Baskets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
            model.Entity<Basket>().ToList("Lists/Baskets").InSiteRole("CustomerSite")
                .HasMany(b => b.Categories).ViaLookup("BasketCategories", b => b.Picked);
        }
    }

    /// <summary>The ids a keyed request's <c>In</c> asks for.</summary>
    private static List<int> KeysIn(string caml) =>
        XElement.Parse(caml).Descendants("In").Single().Element("Values")!.Elements("Value")
            .Select(v => int.Parse(v.Value, CultureInfo.InvariantCulture))
            .ToList();

    public static TheoryData<string, Expression<Func<Product, bool>>> FiltersThroughACollectionNavigation => new()
    {
        { "== null", p => p.Categories == null },
        { "Count", p => p.Categories!.Count > 0 },
        { "First", p => p.Categories!.First().Title == "Tools" },
        { "indexer", p => p.Categories![0].Title == "Tools" },
        { "All", p => p.Categories!.All(c => c.Title == "Tools") },
        { "Any after another operator", p => p.Categories!.Where(c => c.Rank > 1).Any() },
    };

    [Theory]
    [MemberData(nameof(FiltersThroughACollectionNavigation))]
    public async Task A_filter_through_a_multi_value_lookup_that_is_not_Any_throws_and_says_what_can_be_asked(
        string shape,
        Expression<Func<Product, bool>> predicate)
    {
        _ = shape;
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Products.Where(predicate).ToQueryPlanAsync());

        Assert.Contains("'Product.Categories'", error.Message);
        Assert.Contains("multi-value lookup column 'ProductCategories'", error.Message);
        Assert.Contains("with Categories.Any(), or one that meets a condition, as in Categories.Any(i => i.Id == id)", error.Message);
        Assert.DoesNotContain("not mapped", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_filter_through_a_multi_value_lookup_of_a_related_Entity_throws_and_says_what_to_ask_for_instead()
    {
        var gateway = VendorsFake().Gateway;
        await using var context = Vendors(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Where(o => o.Vendor!.Categories!.Any(c => c.Title == "Tools")).ToQueryPlanAsync());

        Assert.Contains("'Vendor.Categories'", error.Message);
        Assert.Contains("Vendor.CategoryIds.Contains(id), or query Vendor first", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_filter_on_the_referenced_items_finds_them_first_and_then_the_items_that_hold_one_of_their_ids()
    {
        var (gateway, products, categories) = Fake();
        categories.Row(10, ("Title", "Tools")).Row(12, ("Title", "Tools too"));
        products.Row(1, ("Title", "P1"), ("ProductCategories", Lookups(12, 10)), ("ProductSupplier", Relations.NoLookup()));
        await using var context = Context(gateway);
        var query = context.Products.Where(p => p.Title != "x" && p.Categories!.Any(c => c.Title!.StartsWith("Tools") && c.Rank > 1));

        var plan = await query.ToQueryPlanAsync();
        var product = Assert.Single(await query.ToListAsync());

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(s => s.Kind));
        Assert.Contains("1. Reverse Walk for Categories: query List Lists/Categories (ProductCategory)", plan.ToString());
        Assert.Contains("keeping items whose ProductCategories holds a key the Reverse Walk found, in chunks", plan.ToString());
        Assert.Equal(
            [
                """<View Scope="RecursiveAll"><Query><Where><And><BeginsWith><FieldRef Name="Title" /><Value Type="Text">Tools</Value></BeginsWith><Gt><FieldRef Name="Rank" /><Value Type="Number">1</Value></Gt></And></Where></Query><ViewFields><FieldRef Name="ID" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
                """<View Scope="Recursive"><Query><Where><And>""" +
                """<Or><Neq><FieldRef Name="Title" /><Value Type="Text">x</Value></Neq><IsNull><FieldRef Name="Title" /></IsNull></Or>""" +
                """<In><FieldRef Name="ProductCategories" LookupId="TRUE" /><Values><Value Type="Integer">10</Value><Value Type="Integer">12</Value></Values></In></And></Where></Query>""" +
                """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ProductCategories" /><FieldRef Name="ProductSupplier" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            ],
            gateway.CamlRequests.Select(r => r.ViewXml));
        Assert.Equal([12, 10], product.CategoryIds);
        Assert.Null(product.Categories); // Filtering on a navigation does not load it.
    }

    [Fact]
    public async Task Two_conditions_joined_by_Or_are_one_walk_for_an_item_that_meets_either()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Products.Where(p => p.Categories!.Any(c => c.Title == "a") || p.Categories!.Any(c => c.Rank == 2)).ToQueryPlanAsync();

        Assert.Contains("<Where><Or><Eq><FieldRef Name=\"Title\" />", plan.Steps[0].Caml);
        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(s => s.Kind));
    }

    /// <summary>A product without categories has none with another title, though what is read through a lookup of one item would be empty, and so not equal.</summary>
    [Fact]
    public async Task An_item_that_references_nothing_references_none_that_meets_a_condition()
    {
        var (gateway, _, categories) = Fake();
        categories.Row(10, ("Title", null));
        await using var context = Context(gateway);
        var query = context.Products.Where(p => p.Categories!.Any(c => c.Title != "a" || c.Rank == null));

        var plan = await query.ToQueryPlanAsync();
        await query.ToListAsync();
        categories.Rows.Clear();
        await query.ToListAsync();

        Assert.DoesNotContain("IsNull", plan.Steps[1].Caml);
        Assert.DoesNotContain("IsNull", gateway.CamlRequests.ElementAt(1).ViewXml);
        Assert.Equal(3, gateway.CamlRequests.Count()); // Where the walk finds no category, no product is asked for.
    }

    public static TheoryData<string, Expression<Func<Product, bool>>, string> FiltersThatTakeMoreThanOneWalk => new()
    {
        { "one item for each", p => p.Categories!.Any(c => c.Title == "a") && p.Categories!.Any(c => c.Rank == 2), "asks more than once for an item of 'Product.Categories'" },
        { "one item for each, inside an Or", p => (p.Categories!.Any(c => c.Title == "a") && p.Categories!.Any(c => c.Rank == 2)) || p.Categories!.Any(c => c.Rank == 3), "asks more than once for an item of 'Product.Categories'" },
        { "beside another column in an Or", p => p.Categories!.Any(c => c.Title == "a") || p.Title == "b", "must stand alone" },
        { "none that meets it", p => !p.Categories!.Any(c => c.Title == "a"), "!Categories.Any(i => ids.Contains(i.Id))" },
        { "compared with the item itself", p => p.Categories!.Any(c => c.Title == p.Title), "with a value" },
    };

    [Theory]
    [MemberData(nameof(FiltersThatTakeMoreThanOneWalk))]
    public async Task A_filter_on_the_referenced_items_that_one_walk_cannot_answer_throws_before_any_item_is_read(
        string shape, Expression<Func<Product, bool>> predicate, string says)
    {
        _ = shape;
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Products.Where(predicate).ToListAsync());

        Assert.Contains(says, error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    /// <summary>More ids than one request carries are asked for in several, and an item comes back for each that has one of its ids.</summary>
    [Theory]
    [InlineData("ids", 2)]
    [InlineData("walk", 3)]
    public async Task An_item_that_two_requests_find_is_returned_once_and_counts_once_towards_the_row_limit(string from, int requests)
    {
        var (gateway, products, categories) = Fake();
        for (var id = 1; id <= 600; id++)
        {
            categories.Row(id, ("Title", "a"));
        }

        // Both requests find the first three, and the second one more.
        foreach (var id in new[] { 1, 2, 3 })
        {
            products.Row(id, ("Title", $"P{id}"), ("ProductCategories", Lookups(id, id + 500)), ("ProductSupplier", Relations.NoLookup()));
        }

        products.Row(4, ("Title", "P4"), ("ProductCategories", Lookups(504)), ("ProductSupplier", Relations.NoLookup()));
        products.PageSize = 2;
        await using var context = Context(gateway);
        var ids = Enumerable.Range(1, 600).ToList();
        var query = from == "ids"
            ? context.Products.Where(p => p.CategoryIds!.Any(id => ids.Contains(id)))
            : context.Products.Where(p => p.Categories!.Any(c => c.Title == "a"));

        var all = await query.ToListAsync();
        var sent = gateway.CamlRequests.Where(r => r.PagingInfo is null).ToList();
        var four = await query.Take(4).ToListAsync();

        Assert.Equal([1, 2, 3, 4], all.Select(p => p.Id));
        Assert.Equal([1, 2, 3, 4], four.Select(p => p.Id));
        Assert.Equal(requests, sent.Count);
        Assert.Equal([500, 100], sent.TakeLast(2).Select(r => KeysIn(r.ViewXml).Count));
    }

    [Theory]
    [InlineData("ids")]
    [InlineData("walk")]
    public async Task More_ids_than_one_request_carries_cannot_be_ordered(string from)
    {
        var (gateway, _, categories) = Fake();
        for (var id = 1; id <= 501; id++)
        {
            categories.Row(id, ("Title", "a"));
        }

        await using var context = Context(gateway);
        var ids = Enumerable.Range(1, 501).ToList();
        var query = from == "ids"
            ? context.Products.Where(p => p.CategoryIds!.Any(id => ids.Contains(id)))
            : context.Products.Where(p => p.Categories!.Any(c => c.Title == "a"));

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => query.OrderBy(p => p.Title).ToListAsync());

        Assert.Contains("501", error.Message);
        Assert.Contains("more than the 500 one request carries", error.Message);
        Assert.Contains("remove OrderBy and order the items in memory", error.Message);
        Assert.DoesNotContain("ids.Contains", error.Message);
    }
}
