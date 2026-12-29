using System.Globalization;
using System.Linq.Expressions;
using System.Xml.Linq;
using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What a <c>Select</c> reads by each navigation. Where several lead to one List, each brings what the selector reads by that one, and nothing that
/// it reads by another. The Lists give only the columns they are asked for, so what is read without being fetched comes out as <c>null</c>.
/// </summary>
public sealed class SelectByNavigationTests
{
    private const string OtherColumns = "a join brings only lines of text, numbers, amounts and dates";
    private const string SeveralValues = "SharePoint cannot join through a lookup with several values";

    /// <summary>1 Contoso is active and part of 3, 2 Fabrikam is closed and part of none, and 3 Group is active and part of itself.</summary>
    private static readonly (int Id, string Title, string Status, int? Parent)[] Buyers =
        [(1, "Contoso", "Active", 3), (2, "Fabrikam", "Closed", null), (3, "Group", "Active", 3)];

    /// <summary>Whom each deal is with, whom it is for, and who takes part.</summary>
    private static readonly (int Id, int Customer, int EndCustomer, int[] Partners)[] Deals = [(1, 1, 2, [2, 3]), (2, 2, 1, []), (3, 1, 1, [3, 1])];

    /// <summary>The partner has its parent, since both are returned. The parent has not got its own, though the condition finds that.</summary>
    [Fact]
    public async Task A_condition_that_a_variable_holds_reads_by_each_navigation_that_it_is_used_on()
    {
        Expression<Func<Buyer?, bool>> isOfGroup = b => b!.Parent!.Title == "Group";
        var (gateway, _, context) = Fake();
        await using var __ = context;
        var deals = gateway.ListAt("Lists/Deals");
        deals.Rows.Clear();
        deals.Row(4, ("Partners", Catalog.Lookups(1)));

        var result = await context.Deals.Select(d => new
        {
            OfParents = d.Partners!.Select(p => p.Parent).AsQueryable().Count(isOfGroup),
            OfPartners = d.Partners!.AsQueryable().Count(isOfGroup),
            d.Partners,
            Parents = d.Partners!.Select(p => p.Parent).ToList(),
        }).ToListAsync();

        Assert.Equal([(1, 1)], result.Select(r => (r.OfParents, r.OfPartners)));
    }

    [Fact]
    public async Task A_choice_read_by_one_of_two_lookups_to_a_List_is_fetched_for_that_one_alone()
    {
        var (gateway, log, context) = Fake();
        await using var _ = context;
        var query = context.Deals.Select(d => new { d.Customer!.Status, End = d.EndCustomer!.Title });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([("Active", "Fabrikam"), ("Closed", "Contoso"), ("Active", "Contoso")], result.Select(r => (r.Status, r.End)));
        Assert.Equal([null, "Customer"], plan.Steps.Select(s => s.Navigation));
        Assert.Equal(["ID", "owshiddenversion", "Status"], FieldsOf(plan.Steps[1].Caml));
        Assert.Equal(
            ["ID", "owshiddenversion", "Customer_owshiddenversion", "EndCustomer_owshiddenversion", "EndCustomer_Title", "Customer", "EndCustomer"],
            FieldsOf(plan.Steps[0].Caml));
        Assert.Equal([[1, 2]], KeysOf(gateway, "Lists/Buyers"));
        Assert.Equal(
            $"Ran a query on List Lists/Deals. Requests sent: 2. Items: 3. Joined by SharePoint: Customer, EndCustomer. Fetched separately: Customer.Status ({OtherColumns}).",
            Assert.Single(log.Queries));
    }

    /// <summary>The query reads the choice of the buyers it asks for, which takes no request, and only the title of those they are part of.</summary>
    [Fact]
    public async Task A_choice_read_of_the_querys_own_items_is_not_fetched_of_those_they_reference()
    {
        var (_, log, context) = Fake(pageSize: 1);
        await using var _1 = context;

        var result = await context.Buyers.Select(b => new { b.Status, Parent = b.Parent!.Title }).ToListAsync();

        Assert.Equal([("Active", "Group"), ("Closed", null), ("Active", "Group")], result.Select(r => (r.Status, r.Parent)));
        Assert.Equal("Ran a query on List Lists/Buyers. Requests sent: 3. Items: 3. Joined by SharePoint: Parent.", Assert.Single(log.Queries));
    }

    [Theory]
    [InlineData(null, new int[0])]
    [InlineData(1, new[] { 3 })]
    public async Task What_a_page_has_read_of_an_item_as_its_own_is_not_fetched_again_where_another_references_it(int? pageSize, int[] fetched)
    {
        var (gateway, _, context) = Fake(pageSize);
        await using var _1 = context;

        var result = await context.Buyers.Select(b => new { b.Status, ParentStatus = b.Parent!.Status }).ToListAsync();

        Assert.Equal([("Active", "Active"), ("Closed", null), ("Active", "Active")], result.Select(r => (r.Status, r.ParentStatus)));
        Assert.Equal(fetched, KeysOf(gateway, "Lists/Buyers").SelectMany(keys => keys));
    }

    [Fact]
    public async Task What_is_not_read_of_the_querys_own_items_is_fetched_of_those_they_reference()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var query = context.Buyers.Select(b => new { b.Title, ParentStatus = b.Parent!.Status });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal(["ID", "owshiddenversion", "Title", "Parent_owshiddenversion", "Parent"], FieldsOf(plan.Steps[0].Caml));
        Assert.Equal([("Contoso", "Active"), ("Fabrikam", null), ("Group", "Active")], result.Select(r => (r.Title, r.ParentStatus)));
        Assert.Equal([[3]], KeysOf(gateway, "Lists/Buyers"));
    }

    [Fact]
    public async Task The_items_of_a_lookup_with_several_values_are_fetched_with_the_columns_read_of_them_only()
    {
        var (gateway, log, context) = Fake();
        await using var _ = context;
        var query = context.Deals.Select(d => new
        {
            Titles = d.Partners!.OrderBy(p => p.Title).Select(p => p.Title).ToList(),
            End = d.EndCustomer!.Title,
        });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([["Fabrikam", "Group"], [], ["Contoso", "Group"]], result.Select(r => r.Titles));
        Assert.Equal(["Fabrikam", "Contoso", "Contoso"], result.Select(r => r.End));
        Assert.Equal(["ID", "owshiddenversion", "Title"], FieldsOf(plan.Steps[1].Caml));
        Assert.Equal([[2, 3, 1]], KeysOf(gateway, "Lists/Buyers"));
        Assert.Equal(
            $"Ran a query on List Lists/Deals. Requests sent: 2. Items: 3. Joined by SharePoint: EndCustomer. Fetched separately: Partners ({SeveralValues}).",
            Assert.Single(log.Queries));
    }

    [Fact]
    public async Task To_ask_whether_the_items_of_a_lookup_with_several_values_are_null_reads_no_more_of_them()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        var query = context.Deals.Select(d => d.Partners == null ? 0 : d.Partners.Count);

        var plan = await query.ToQueryPlanAsync();

        Assert.Equal(["ID", "owshiddenversion"], FieldsOf(plan.Steps[1].Caml));
        Assert.Equal([2, 0, 2], await query.ToListAsync());
    }

    [Fact]
    public async Task Each_operator_on_the_items_of_a_lookup_with_several_values_has_what_its_lambdas_read()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        var query = context.Deals.Select(d => new
        {
            Active = d.Partners!.Count(p => p.Status == "Active"),
            First = d.Partners!.OrderByDescending(p => p.Title).FirstOrDefault()!.Id,
            Parents = d.Partners!.Where(p => p.ParentId != null).Select(p => p.Parent!.Status).ToList(),
        });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.Take(1).ToListAsync();

        Assert.Equal(["ID", "owshiddenversion", "Title", "Status", "Parent_owshiddenversion", "Parent"], FieldsOf(plan.Steps[1].Caml));
        Assert.Equal((1, 3), (result[0].Active, result[0].First));
        Assert.Equal(["Active"], result[0].Parents);
    }

    /// <summary>The page has deals with the ids of the buyers. Nothing is read of those but how many there are, so any row would seem to do.</summary>
    [Fact]
    public async Task An_item_of_another_List_is_not_taken_for_one_of_the_pages_own_with_the_same_id()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;

        var result = await context.Deals.Select(d => d.Partners!.Count()).ToListAsync();

        Assert.Equal([2, 0, 2], result);
        Assert.Equal([[2, 3, 1]], KeysOf(gateway, "Lists/Buyers"));
    }

    /// <summary>The selector reads the main product, and returns the offer without it: the caller gets no product that lacks something, nor one that nobody asked for.</summary>
    [Theory]
    [InlineData("the title")]
    [InlineData("all but the supplier's id")]
    [InlineData("all but the categories' ids")]
    [InlineData("everything")]
    public async Task What_a_returned_Entity_leads_to_is_not_on_it_however_much_the_selector_reads_of_it(string read)
    {
        var (gateway, _, _, _) = Offers.Fake();
        await using var context = Offers.Context(gateway);
        var offers = context.Offers;

        var returned = read switch
        {
            "the title" => (await offers.Select(o => new { Offer = o, o.MainProduct!.Title }).ToListAsync())[1].Offer,
            "all but the supplier's id" => (await offers.Select(o => new { Offer = o, o.MainProduct!.Title, o.MainProduct.CategoryIds }).ToListAsync())[1].Offer,
            "all but the categories' ids" => (await offers.Select(o => new { Offer = o, o.MainProduct!.Title, o.MainProduct.SupplierId }).ToListAsync())[1].Offer,
            _ => (await offers.Select(o => new { Offer = o, o.MainProduct!.Title, o.MainProduct.SupplierId, o.MainProduct.CategoryIds }).ToListAsync())[1].Offer,
        };

        Assert.Equal(("Summer", 5), (returned.Title, returned.MainProductId));
        Assert.Null(returned.MainProduct);
        Assert.Null(returned.Products);
    }

    /// <summary>A method chooses among the partners, so they are read whole. Their parents are of the same class, but only those are returned.</summary>
    [Fact]
    public async Task Items_that_a_selector_only_goes_on_from_are_not_on_the_Entity_that_it_returns()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        Func<Buyer, bool> isActive = b => b.Status == "Active";

        var row = await context.Deals.Select(d => new { Deal = d, Parents = d.Partners!.Where(isActive).Select(p => p.Parent).ToList() }).FirstAsync();

        Assert.Equal(["Group"], row.Parents.Select(p => p!.Title));
        Assert.Null(row.Deal.Partners);
    }

    /// <summary>
    /// Of an Entity it returns, a query reads everything. Contoso is both the customer of one deal, which is returned, and the one that another is for, of
    /// which the title is read.
    /// </summary>
    [Theory]
    [InlineData(null)]
    [InlineData(1)]
    public async Task An_Entity_that_one_navigation_returns_is_whole_and_another_still_brings_only_what_is_read_by_it(int? pageSize)
    {
        var (gateway, log, context) = Fake(pageSize);
        await using var _ = context;

        var result = await context.Deals.Select(d => new { d.Customer, End = d.EndCustomer!.Title }).ToListAsync();

        Assert.Equal(["Contoso, Active, 3", "Fabrikam, Closed, ", "Contoso, Active, 3"], result.Select(r => $"{r.Customer!.Title}, {r.Customer.Status}, {r.Customer.ParentId}"));
        Assert.Equal(["Fabrikam", "Contoso", "Contoso"], result.Select(r => r.End));
        Assert.Same(result[0].Customer, result[2].Customer);
        Assert.False(context.ItemVersions.WasReadPartly(result[0].Customer!));
        Assert.Equal([1, 2], KeysOf(gateway, "Lists/Buyers").SelectMany(keys => keys));
        Assert.EndsWith(
            $"Joined by SharePoint: Customer, EndCustomer. Fetched separately: Customer.Status, Customer.ParentId ({OtherColumns}).",
            Assert.Single(log.Entries).Message);
    }

    /// <summary>
    /// Both navigations of a deal lead to Contoso, which the query returns. That is one instance, so what it is part of is one too, and has to have what is
    /// read of it by either.
    /// </summary>
    [Theory]
    [InlineData(null)]
    [InlineData(1)]
    public async Task What_two_navigations_go_on_to_from_the_same_instance_has_what_is_read_by_both(int? pageSize)
    {
        var (_, _, context) = Fake(pageSize);
        await using var _1 = context;

        var values = await context.Deals
            .Select(d => new { d.Customer, d.EndCustomer, One = d.Customer!.Parent!.Title, Other = d.EndCustomer!.Parent!.Status })
            .ToListAsync();
        var whole = await context.Deals
            .Select(d => new { d.Customer, d.EndCustomer, One = d.Customer!.Parent!.Title, Other = d.EndCustomer!.Parent })
            .ToListAsync();
        var further = await context.Deals
            .Select(d => new { d.Customer, d.EndCustomer, One = d.Customer!.Parent!.Seller!.Level, Other = d.EndCustomer!.Parent })
            .ToListAsync();

        Assert.Equal([("Group", null), (null, "Active"), ("Group", "Active")], values.Select(r => (r.One, r.Other)));
        Assert.Equal([("Group", null), (null, "Active"), ("Group", "Active")], whole.Select(r => (r.One, r.Other?.Status)));
        Assert.Equal([("Senior", null), (null, "Active"), ("Senior", "Active")], further.Select(r => (r.One, r.Other?.Status)));
        Assert.Same(whole[2].Customer, whole[2].EndCustomer);
    }

    /// <summary>Ada is returned, and so is Bo, whom she leads to: any of the staff may be one or the other. But whose manager Bo has, nobody asks.</summary>
    [Fact]
    public async Task The_id_that_is_read_through_a_navigation_is_read_of_the_querys_own_items_alone()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff.PageSize = 1;
        lists.Staff
            .Row(1, ("Title", "Ada"), ("StaffOffice", Relations.Lookup(21)), ("StaffManager", Relations.Lookup(2)), ("Manager_Title", new Projected(2, "Bo")))
            .Row(2, ("Title", "Bo"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.NoLookup()));
        await using var context = Chains.Context(gateway);
        var query = context.Staff.Select(s => new { Member = s, ManagerId = (int?)s.Manager!.Id, s.Manager });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal(["ID", "owshiddenversion", "StaffOffice"], FieldsOf(plan.Steps[1].Caml));
        Assert.Equal([2, null], result.Select(r => r.ManagerId));
        Assert.Same(result[0].Manager, result[1].Member);
    }

    [Fact]
    public async Task Two_navigations_that_go_on_from_different_instances_each_have_what_is_read_by_them()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        var query = context.Deals.Select(d => new { One = d.Customer!.Parent!.Title, Other = d.EndCustomer!.Parent!.Status });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([null, "EndCustomer.Parent"], plan.Steps.Select(s => s.Navigation));
        Assert.Equal([("Group", null), (null, "Active"), ("Group", "Active")], result.Select(r => (r.One, r.Other)));
    }

    /// <summary>
    /// What an application's own code reads, a query cannot tell, nor what an operator compares two items by. So it reads all there is of those they are
    /// given: with less, they would find nothing where there is something, and nobody would know.
    /// </summary>
    [Theory]
    [InlineData("a delegate", "2: Fabrikam (Closed), Group (Active)")]
    [InlineData("a delegate that chooses", "Fabrikam")]
    [InlineData("a comparer", "2")]
    [InlineData("items of two navigations side by side", "Fabrikam is Active, Group is Closed")]
    [InlineData("a property that is made of others", "Fabrikam (Closed), Group (Active)")]
    [InlineData("a property that is made of others, of what they reference", "Group (Active)")]
    [InlineData("an item among others", "True")]
    public async Task What_is_read_unseen_is_all_there(string read, string expected)
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        Func<Buyer, string> describe = b => $"{b.Title} ({b.Status})";
        Func<Buyer, bool> isClosed = b => b.Status == "Closed";
        var comparer = new ByStatus();
        var deals = context.Deals.Take(1);

        var found = read switch
        {
            "a delegate" => await deals.Select(d => $"{d.Partners!.Count()}: {string.Join(", ", d.Partners!.Select(describe))}").FirstAsync(),
            "a delegate that chooses" => await deals.Select(d => string.Join(", ", d.Partners!.Where(isClosed).Select(p => p.Title))).FirstAsync(),
            "a comparer" => await deals.Select(d => $"{d.Partners!.Distinct(comparer).Count()}").FirstAsync(),
            "items of two navigations side by side" =>
                await deals.Select(d => string.Join(", ", d.Partners!.Zip(d.Partners!.Reverse(), (one, other) => $"{one.Title} is {other.Status}"))).FirstAsync(),
            "a property that is made of others" => await deals.Select(d => string.Join(", ", d.Partners!.Select(p => p.Label))).FirstAsync(),
            "a property that is made of others, of what they reference" =>
                await deals.Select(d => string.Join(", ", d.Partners!.Where(p => p.Parent != null).Select(p => p.Parent!).Select(describe))).FirstAsync(),
            _ => await deals.Select(d => $"{d.Partners!.Contains(d.EndCustomer!)}").FirstAsync(),
        };

        Assert.Equal(expected, found);
    }

    /// <summary>As with a method that takes the item: what it goes on to is there if an Include loads it.</summary>
    [Fact]
    public async Task A_property_that_is_made_of_others_has_what_Include_loads()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;

        var found = await context.Deals.Include(d => d.Partners).ThenInclude(p => p.Parent).Select(d => d.Partners!.Select(p => p.PartOf).ToList()).FirstAsync();

        Assert.Equal(["nobody", "Group"], found);
    }

    [Fact]
    public async Task Different_items_are_told_apart_by_reference_without_reading_more_of_them()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var query = context.Deals.Select(d => d.Partners!.Select(p => p.Parent).Distinct().Count());

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([2, 0, 1], result); // Contoso and Group are both part of Group, and Fabrikam of nobody.
        Assert.Equal([null, "Partners"], plan.Steps.Select(s => s.Navigation));
        Assert.Equal([[2, 3, 1]], KeysOf(gateway, "Lists/Buyers"));
    }

    [Theory]
    [InlineData("a record")]
    [InlineData("a class with an Equals of its own")]
    public async Task Items_that_are_compared_by_what_they_hold_are_read_whole_to_be_told_apart(string of)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Labels").Column("Title", FieldType.Text).Column("Colour", FieldType.Choice);
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Stamps").Column("Title", FieldType.Text).Column("Colour", FieldType.Choice);
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Parcels")
            .Column("Labels", FieldType.Lookup, allowsMultipleValues: true).Column("Stamps", FieldType.Lookup, allowsMultipleValues: true);
        await using var context = new ParcelsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));

        var query = of == "a record" ? context.Parcels.Select(p => p.Labels!.Distinct().Count()) : context.Parcels.Select(p => p.Stamps!.ToHashSet().Count);

        Assert.Equal(["ID", "owshiddenversion", "Title", "Colour"], FieldsOf((await query.ToQueryPlanAsync()).Steps[1].Caml));
    }

    [Fact]
    public void Two_Selections_together_read_what_either_does()
    {
        using var context = Catalog.Context(Catalog.Fake().Gateway);
        var whole = Selection.Whole(context.Model.GetEntity(typeof(Product)));
        var (columns, id, ids) = (
            whole with { LookupIds = [], MultiLookupIds = [] },
            whole with { Columns = [], MultiLookupIds = [], NavigationIds = whole.LookupIds },
            whole with { Columns = [], LookupIds = [], Followed = whole.MultiLookupIds });

        foreach (var together in new[] { columns.With(id).With(ids), ids.With(id).With(columns), id.With(ids.With(columns)) })
        {
            Assert.True(together.IsWhole);
            Assert.Equal(whole.LookupIds, together.NavigationIds);
            Assert.Equal(whole.MultiLookupIds, together.Followed);
        }

        Assert.All([columns, id, ids], part => Assert.False(part.IsWhole));
    }

    /// <summary>The names of the fields a view reads.</summary>
    private static IEnumerable<string> FieldsOf(string caml) => XElement.Parse(caml).Element("ViewFields")!.Elements("FieldRef").Select(field => field.Attribute("Name")!.Value);

    /// <summary>The ids that each request to a List asked for by id.</summary>
    private static IEnumerable<IReadOnlyList<int>> KeysOf(FakeSharePointGateway gateway, string list) =>
        gateway.CamlRequests.Where(request => request.PagingInfo is null && gateway.ListWith(request.ListId).WebRelativeUrl == list)
            .Select(request => XElement.Parse(request.ViewXml).Descendants("In").Descendants("Value").Select(value => int.Parse(value.Value, CultureInfo.InvariantCulture)).ToList())
            .Where(keys => keys.Count > 0);

    private static (FakeSharePointGateway Gateway, RecordingLoggerProvider Log, DealsContext Context) Fake(int? pageSize = null)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Sellers").Column("Title", FieldType.Text).Column("Level", FieldType.Choice).Row(7, ("Level", "Senior"));
        var buyers = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Buyers")
            .Column("Title", FieldType.Text).Column("Status", FieldType.Choice).Column("Parent", FieldType.Lookup).Column("Seller", FieldType.Lookup);
        foreach (var (id, title, status, parent) in Buyers)
        {
            buyers.Row(id, [("Title", title), ("Status", status), ("Seller", LookupTo(7)), ("Parent", LookupTo(parent)), .. Joined("Parent", parent, levels: 2)]);
        }

        var deals = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Deals")
            .Column("Customer", FieldType.Lookup).Column("EndCustomer", FieldType.Lookup).Column("Partners", FieldType.Lookup, allowsMultipleValues: true);
        foreach (var (id, customer, end, partners) in Deals)
        {
            deals.Row(id,
            [
                ("Customer", LookupTo(customer)), ("EndCustomer", LookupTo(end)), ("Partners", Catalog.Lookups(partners)),
                .. Joined("Customer", customer, levels: 3), .. Joined("EndCustomer", end, levels: 3),
            ]);
        }

        (buyers.ServesLikeSharePoint, deals.ServesLikeSharePoint) = (true, true);
        (buyers.PageSize, deals.PageSize) = (pageSize, pageSize);
        var log = new RecordingLoggerProvider();
        var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Information));
        return (gateway, log, new DealsContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway).UseLoggerFactory(loggerFactory)));
    }

    private static IFieldLookupValue LookupTo(int? id) => id is { } there ? Relations.Lookup(there) : Relations.NoLookup();

    /// <summary>What joins project of a buyer, of its seller, who is no. 7 for all, of the one it is part of, and so on.</summary>
    private static IEnumerable<(string, object?)> Joined(string alias, int? id, int levels)
    {
        if (levels == 0 || id is not { } there)
        {
            return [];
        }

        var buyer = Buyers.Single(b => b.Id == there);
        return
        [
            ($"{alias}_ID", new Projected(there, $"{there}")), ($"{alias}_Title", new Projected(there, buyer.Title)), ($"{alias}_Seller_ID", new Projected(7, "7")),
            .. Joined($"{alias}_Parent", buyer.Parent, levels - 1),
        ];
    }

    public sealed class Buyer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Status { get; set; }
        public int? ParentId { get; set; }
        public Buyer? Parent { get; set; }
        public Seller? Seller { get; set; }
        public string Label => $"{Title} ({Status})";
        public string PartOf => Parent?.Title ?? "nobody";
    }

    public sealed class Seller
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Level { get; set; }
    }

    public sealed class Deal
    {
        public int Id { get; set; }
        public Buyer? Customer { get; set; }
        public Buyer? EndCustomer { get; set; }
        public IReadOnlyList<Buyer>? Partners { get; set; }
    }

    public sealed record Label
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Colour { get; set; }
    }

    public sealed class Stamp
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Colour { get; set; }

        public override bool Equals(object? obj) => obj is Stamp other && (Title, Colour) == (other.Title, other.Colour);

        public override int GetHashCode() => (Title, Colour).GetHashCode();
    }

    public sealed class Parcel
    {
        public int Id { get; set; }
        public IReadOnlyList<Label>? Labels { get; set; }
        public IReadOnlyList<Stamp>? Stamps { get; set; }
    }

    private sealed class ByStatus : IEqualityComparer<Buyer>
    {
        public bool Equals(Buyer? x, Buyer? y) => x?.Status == y?.Status;

        public int GetHashCode(Buyer buyer) => 0;
    }

    private sealed class DealsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Deal> Deals { get; set; } = null!;
        public ListSet<Buyer> Buyers { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Seller>().ToList("Lists/Sellers").InSiteRole("CustomerSite");
            model.Entity<Buyer>().ToList("Lists/Buyers").InSiteRole("CustomerSite").Ignore(b => b.Label).Ignore(b => b.PartOf)
                .HasOne(b => b.Parent).ViaLookup("Parent")
                .HasOne(b => b.Seller).ViaLookup("Seller");
            model.Entity<Deal>().ToList("Lists/Deals").InSiteRole("CustomerSite")
                .HasOne(d => d.Customer).ViaLookup("Customer")
                .HasOne(d => d.EndCustomer).ViaLookup("EndCustomer")
                .HasMany(d => d.Partners).ViaLookup("Partners");
        }
    }

    private sealed class ParcelsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Parcel> Parcels { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Label>().ToList("Lists/Labels").InSiteRole("CustomerSite");
            model.Entity<Stamp>().ToList("Lists/Stamps").InSiteRole("CustomerSite");
            model.Entity<Parcel>().ToList("Lists/Parcels").InSiteRole("CustomerSite")
                .HasMany(p => p.Labels).ViaLookup("Labels")
                .HasMany(p => p.Stamps).ViaLookup("Stamps");
        }
    }
}
