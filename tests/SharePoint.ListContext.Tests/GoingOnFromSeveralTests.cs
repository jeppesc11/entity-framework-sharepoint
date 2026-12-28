using System.Linq.Expressions;
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Offers;

namespace SharePoint.Lists.Tests;

/// <summary>Includes and Selects that go on from the items of a multi-value lookup by Relationships of theirs.</summary>
public sealed class GoingOnFromSeveralTests
{
    [Fact]
    public async Task ThenInclude_has_SharePoint_join_what_the_items_reference_in_the_request_that_fetches_them()
    {
        var (gateway, _, products, _) = Fake();
        await using var context = Context(gateway);
        var query = context.Offers.Include(o => o.Products).ThenInclude(p => p.Supplier);

        var plan = await query.ToQueryPlanAsync();
        var offers = await query.ToListAsync();

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        Assert.Equal(["Supplier"], plan.Steps[1].ServerJoins);
        Assert.Contains("In-Memory Join of Product for Products from List Lists/Products", plan.Steps[1].ToString());
        Assert.Contains("with Server Join over Supplier, matching the ids in lookup column Offer.OfferProducts to ID", plan.Steps[1].ToString());
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><In><FieldRef Name="ID" /><Values><Value Type="Counter">5</Value><Value Type="Counter">6</Value></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ProductCategories" />""" +
            """<FieldRef Name="Supplier_owshiddenversion" /><FieldRef Name="Supplier_Title" /><FieldRef Name="ProductSupplier" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Supplier"><Eq><FieldRef Name="ProductSupplier" RefType="Id" /><FieldRef List="Supplier" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Supplier_owshiddenversion" Type="Lookup" List="Supplier" ShowField="owshiddenversion" /><Field Name="Supplier_Title" Type="Lookup" List="Supplier" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            gateway.CamlRequests.Last().ViewXml);
        Assert.Equal(products.Id, gateway.CamlRequests.Last().ListId);
        Assert.Equal(["Acme"], offers[0].Products!.Select(p => p.Supplier?.Title));
        Assert.Equal([null, "Acme"], offers[1].Products!.Select(p => p.Supplier?.Title));
        Assert.Empty(offers[2].Products!);
        Assert.Same(offers[0].Products![0], offers[1].Products![1]);
    }

    [Fact]
    public async Task ThenInclude_goes_on_to_several_from_each_of_several()
    {
        var (gateway, _, products, categories) = Fake();
        await using var context = Context(gateway);
        var query = context.Offers.Include(o => o.Products).ThenInclude(p => p.Categories);

        var plan = await query.ToQueryPlanAsync();
        var offers = await query.ToListAsync();

        Assert.Equal([null, "Products", "Products.Categories"], plan.Steps.Select(s => s.Navigation));
        Assert.Equal([[5, 6], [11, 10]], gateway.CamlRequests.Skip(1).Select(KeysIn));
        Assert.Equal([products.Id, categories.Id], gateway.CamlRequests.Skip(1).Select(r => r.ListId));
        Assert.Equal(["Garden", "Tools"], offers[0].Products![0].Categories!.Select(c => c.Title));
        Assert.Empty(offers[1].Products![0].Categories!);
    }

    /// <summary>
    /// The query has met the saw as a main product, which leads nowhere here, when it comes to the products. It is fetched as one of these too, or its
    /// supplier would read as none.
    /// </summary>
    [Fact]
    public async Task An_item_met_by_another_navigation_leads_on_all_the_same()
    {
        var (gateway, _, products, _) = Fake();
        await using var context = Context(gateway);

        var on = await context.Offers.Include(o => o.MainProduct).Include(o => o.Products).ThenInclude(p => p.Supplier).ToListAsync();
        var keysOn = gateway.CamlRequests.Where(r => r.ListId == products.Id).Select(KeysIn).ToList();
        await context.Offers.Include(o => o.MainProduct).Include(o => o.Products).ToListAsync();
        var keysNot = gateway.CamlRequests.Where(r => r.ListId == products.Id).Select(KeysIn).Skip(keysOn.Count).ToList();

        Assert.Equal("Acme", on[1].MainProduct!.Supplier!.Title);
        Assert.Same(on[1].MainProduct, on[1].Products![1]);
        Assert.Contains([5, 6], keysOn);
        Assert.Equal([[5], [6]], keysNot); // The follow-up fetch of the main product reads all there is of it.
    }

    [Fact]
    public async Task An_item_that_a_later_page_leads_to_again_is_not_fetched_again()
    {
        var (gateway, offers, products, _) = Fake();
        offers.PageSize = 1;
        await using var context = Context(gateway);

        var seen = new List<Offer>();
        await foreach (var offer in context.Offers.Include(o => o.Products).ThenInclude(p => p.Supplier).AsAsyncEnumerable())
        {
            Assert.All(offer.Products!, p => Assert.Equal(p.Id == 5 ? "Acme" : null, p.Supplier?.Title));
            seen.Add(offer);
        }

        Assert.Equal([[5], [6]], gateway.CamlRequests.Where(r => r.ListId == products.Id).Select(KeysIn));
        Assert.Same(seen[0].Products![0], seen[1].Products![1]);
    }

    /// <summary>No property of an offer holds the products' ids, so only the Include asks for the column.</summary>
    [Fact]
    public async Task A_column_that_holds_one_value_fails_before_the_query_is_sent()
    {
        var (gateway, offers, _, _) = Fake();
        offers.Columns.RemoveAll(c => c.InternalName == "OfferProducts");
        offers.Column("OfferProducts", FieldType.Lookup);
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Offers.Include(o => o.Products).ToListAsync());

        Assert.Contains("'Offer.Products'", error.Message);
        Assert.Contains("single-value Lookup column", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_Select_reads_of_what_the_items_reference_only_what_it_names()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);
        var query = context.Offers.Select(o => new
        {
            o.Title,
            Suppliers = o.Products!.Select(p => p.Supplier!.Title).ToList(),
            Without = o.Products!.Count(p => p.Supplier == null),
            Categories = o.Products!.SelectMany(p => p.Categories!).Where(c => c.Rank > 1).Select(c => c.Title).ToList(),
            First = o.Products!.OrderByDescending(p => p.Title).FirstOrDefault()!.Supplier!.Title,
            Indexed = o.Products!.Count == 0 ? null : o.Products![0].Supplier!.Title,
            ByTitle = o.Products!.GroupBy(p => p.Title).Select(g => $"{g.Key}: {g.First().Supplier!.Title}").ToList(),
        });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([null, "Products", "Products.Categories"], plan.Steps.Select(s => s.Navigation));
        Assert.Equal(["Supplier"], plan.Steps[1].ServerJoins);
        Assert.Contains("ShowField=\"Title\"", plan.Steps[1].Caml);
        Assert.Equal((0, "Acme", "Acme"), (result[0].Without, result[0].First, result[0].Indexed));
        Assert.Equal((1, "Acme", null), (result[1].Without, result[1].First, result[1].Indexed));
        Assert.Equal((0, null, null), (result[2].Without, result[2].First, result[2].Indexed));
        Assert.Equal([["Acme"], [null, "Acme"], []], result.Select(r => r.Suppliers));
        Assert.Equal([["Garden"], ["Garden"], []], result.Select(r => r.Categories));
        Assert.Equal(["Rake: ", "Saw: Acme"], result[1].ByTitle);
    }

    [Fact]
    public async Task A_condition_that_a_variable_holds_may_have_another_in_it()
    {
        Expression<Func<ProductCategory, bool>> isHigh = c => c.Rank > 1;
        Expression<Func<Product, bool>> hasHigh = p => p.Categories!.AsQueryable().Any(isHigh);
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        var held = context.Offers.Select(o => o.Products!.AsQueryable().Where(hasHigh).Select(p => p.Title).ToList());
        var written = context.Offers.Select(o => o.Products!.Where(p => p.Categories!.Any(c => c.Rank > 1)).Select(p => p.Title).ToList());

        Assert.Equal([["Saw"], ["Saw"], []], await held.ToListAsync());
        Assert.Equal((await written.ToQueryPlanAsync()).Steps.Select(step => step.Caml), (await held.ToQueryPlanAsync()).Steps.Select(step => step.Caml));
    }

    [Fact]
    public async Task A_Select_reads_no_items_through_a_navigation_that_leads_nowhere()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        var result = await context.Offers.Select(o => new
        {
            o.MainProduct!.Categories,
            Titles = o.MainProduct.Categories!.Select(c => c.Title).ToList(),
            o.MainProduct.Categories!.Count,
        }).ToListAsync();

        Assert.Equal([[], ["Garden", "Tools"], []], result.Select(r => r.Titles));
        Assert.Equal([0, 2, 0], result.Select(r => r.Count));
        Assert.Equal([0, 2, 0], result.Select(r => r.Categories!.Count));
    }

    [Fact]
    public async Task Include_and_ThenInclude_are_kept_where_a_Select_returns_the_items()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);
        var included = context.Offers.Include(o => o.Products).ThenInclude(p => p.Supplier);

        var returned = await included.Select(o => new { o.Title, o.Products }).ToListAsync();
        var some = await included.Select(o => o.Products!.Where(p => p.Title == "Saw").ToList()).ToListAsync();
        var byId = await included.Select(o => o.Products!.ToDictionary(p => p.Id)).ToListAsync();
        var titles = await included.Select(o => o.Products!.Select(p => p.Title).ToList()).ToQueryPlanAsync();

        Assert.Equal("Acme", returned[0].Products![0].Supplier!.Title);
        Assert.Equal("Acme", Assert.Single(some[1]).Supplier!.Title);
        Assert.Equal("Acme", byId[1][5].Supplier!.Title);
        Assert.Empty(titles.Steps[1].ServerJoins);
    }

    /// <summary>
    /// It would read as null what was not fetched, and say that a product has no supplier. An application's own method gets the items as they are, with what
    /// Include loads.
    /// </summary>
    [Theory]
    [InlineData("two sources")]
    [InlineData("one of two")]
    [InlineData("from a dictionary")]
    public async Task Going_on_from_items_that_come_by_no_one_navigation_throws_before_any_item_is_read(string read)
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);
        Func<Task> run = read switch
        {
            "two sources" => () => context.Offers.Select(o => o.Products!.Append(o.MainProduct!).Select(p => p.Supplier!.Title).ToList()).ToListAsync(),
            "one of two" => () => context.Offers.Select(o => (o.MainProduct ?? o.Products![0]).Supplier == null).ToListAsync(),
            _ => () => context.Offers.Select(o => o.Products!.ToDictionary(p => p.Id).Values.Select(p => p.Supplier!.Title).ToList()).ToListAsync(),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(run);

        Assert.Contains("'Product.Supplier'", error.Message);
        Assert.Contains("cannot tell by which navigation", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Items_from_elsewhere_and_what_the_items_hold_themselves_are_read_as_they_are()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);
        var known = new List<Product> { new() { Title = "Spring", Supplier = new Supplier { Title = "Known" } } };

        var result = await context.Offers.Select(o => new
        {
            SupplierIds = o.Products!.Select(p => p.SupplierId).ToList(),
            Known = known.Where(k => k.Title == o.Title).Select(k => k.Supplier!.Title).ToList(),
            Names = Named(o.Products!),
        }).ToListAsync();

        Assert.Equal([9], result[0].SupplierIds);
        Assert.Equal(["Known"], result[0].Known);
        Assert.Equal("Saw", result[0].Names);
    }

    private static string Named(IEnumerable<Product> products) => string.Join(", ", products.Select(p => p.Title));

    /// <summary>The ids a keyed request asks for.</summary>
    private static List<int> KeysIn(Gateway.CamlQueryRequest request) =>
        XElement.Parse(request.ViewXml).Descendants("In").Single().Descendants("Value").Select(v => (int)v).ToList();
}
