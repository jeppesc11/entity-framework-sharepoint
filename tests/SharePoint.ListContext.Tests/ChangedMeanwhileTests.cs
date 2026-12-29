using System.Xml.Linq;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>Items that somebody changes between two requests of a query. What each query returns of any item is of one version of it. Random queries try it too (<c>RandomChangesTests</c>).</summary>
public sealed class ChangedMeanwhileTests
{
    [Fact]
    public async Task An_included_item_that_is_changed_after_its_join_is_read_again_whole_and_an_update_of_it_is_refused()
    {
        var (gateway, orders, accounts) = Fake();
        ChangeOnce(gateway, accounts, () => accounts.ChangeElsewhere(7, ("Title", "Contoso Ltd"), ("Notes", "New")));
        await using var context = Accounts.Context(gateway);

        var account = Assert.Single(await context.Orders.Include(o => o.Account).ToListAsync()).Account!;

        Assert.Equal(("Contoso Ltd", "New"), (account.Title, account.Notes));
        Assert.Equal([orders.Id, accounts.Id, accounts.Id], gateway.CamlRequests.Select(request => request.ListId));
        context.Accounts.Update(account, a => a.Notes);
        Assert.True(Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes).IsVersionConflict);
    }

    [Fact]
    public async Task So_it_is_for_a_Select()
    {
        var (gateway, _, accounts) = Fake();
        ChangeOnce(gateway, accounts, () => accounts.ChangeElsewhere(7, ("Title", "Contoso Ltd"), ("Notes", "New")));
        await using var context = Accounts.Context(gateway);

        Assert.Equal(("Contoso Ltd", "New"), Assert.Single(await context.Orders.Select(o => ValueTuple.Create(o.Account!.Title, o.Account.Notes)).ToListAsync()));
    }

    [Fact]
    public async Task One_that_is_deleted_after_it_was_changed_fails_the_query()
    {
        var (gateway, _, accounts) = Fake();
        gateway.OnCamlQuery = request =>
        {
            if (request.ListId == accounts.Id && accounts.Rows.Count > 0)
            {
                accounts.ChangeElsewhere(7, ("Notes", "New"));
                gateway.OnCamlQuery = _ => accounts.Rows.Clear();
            }
        };
        await using var context = Accounts.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Include(o => o.Account).ToListAsync());

        Assert.Contains("found no item 7", error.Message);
    }

    /// <summary>The region came with the join. If the account has another by now, both have to be read anew.</summary>
    [Theory]
    [InlineData(2, 3)]
    [InlineData(3, 5)]
    public async Task The_query_starts_over_only_if_the_item_leads_elsewhere(int region, int requests)
    {
        var (gateway, orders, accounts) = Fake(region: 2);
        ChangeOnce(gateway, accounts, () =>
        {
            accounts.ChangeElsewhere(7, ("Title", "Contoso Ltd"), ("AccountRegion", Relations.Lookup(region)));
            orders.Rows.Clear();
            AddOrder(orders, "Contoso Ltd", version: 2, region);
        });
        await using var context = Accounts.Context(gateway);

        var account = Assert.Single(await context.Orders.Include(o => o.Account).ThenInclude(a => a!.Region).ToListAsync()).Account!;

        Assert.Equal(("Contoso Ltd", region, region), (account.Title, account.RegionId, account.Region!.Id));
        Assert.Equal(requests, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task One_that_leads_elsewhere_each_time_fails_the_query_after_five_and_one_that_was_given_to_the_caller_at_once()
    {
        var (gateway, orders, accounts) = Fake(region: 2);
        var next = 2;
        gateway.OnCamlQuery = request =>
        {
            if (request.ListId == accounts.Id && XElement.Parse(request.ViewXml).Element("ViewFields")!.Elements().Any(field => (string)field.Attribute("Name")! == "Title"))
            {
                accounts.ChangeElsewhere(7, ("AccountRegion", Relations.Lookup(++next)));
            }
            else if (request.ListId == accounts.Id)
            {
                accounts.ChangeElsewhere(7, ("Notes", "New"));
            }
        };
        await using var context = Accounts.Context(gateway);
        var query = context.Orders.Include(o => o.Account).ThenInclude(a => a!.Region);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => query.ToListAsync());

        Assert.Contains("Item 7 of List Lists/Accounts on Site", error.Message);
        Assert.EndsWith("Run the query again.", error.Message);
        Assert.Equal(5, gateway.CamlRequests.Count(request => request.ListId == orders.Id));

        // The first order leads to no account, so the caller has it before the second is read.
        orders.Rows.Insert(0, new(1, new Dictionary<string, object?> { ["Title"] = "O1", ["OrderAccount"] = Relations.NoLookup() }));
        orders.PageSize = 1;
        var given = new List<int>();
        await Assert.ThrowsAsync<InvalidOperationException>(async () =>
        {
            await foreach (var order in query.AsAsyncEnumerable())
            {
                given.Add(order.Id);
            }
        });
        Assert.Equal([1], given);
        Assert.Equal(7, gateway.CamlRequests.Count(request => request.ListId == orders.Id));
    }

    /// <summary>An order past the limit is refused whatever the other pages hold.</summary>
    [Fact]
    public async Task An_ordered_query_that_finds_too_many_related_items_reads_no_page_after_that()
    {
        var (gateway, _, accounts) = Accounts.Fake();
        foreach (var id in Enumerable.Range(1, 5000))
        {
            accounts.Row(id, ("Title", $"A{id}"), ("Tier", "Gold"));
        }

        accounts.PageSize = 1000;
        await using var context = Accounts.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Where(o => o.Account!.Tier == AccountTier.Gold).OrderBy(o => o.Title).ToListAsync());

        Assert.Contains("it found at least 2000 keys in List Lists/Accounts", error.Message);
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    /// <summary>Order 2, whose account 7 has nothing but text in it, or a region too.</summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Orders, FakeSharePointGateway.FakeList Accounts) Fake(int? region = null)
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        accounts.Row(7, ("Title", "Contoso"), ("Notes", "Old"), ("Tier", "Gold"), ("AccountRegion", region is { } id ? Relations.Lookup(id) : Relations.NoLookup()), ("owshiddenversion", 1));
        AddOrder(orders, "Contoso", version: 1, region);
        return (gateway, orders, accounts);
    }

    private static void AddOrder(FakeSharePointGateway.FakeList orders, string account, int version, int? region) =>
        orders.Row(2,
            ("Title", "O2"), ("OrderAccount", Relations.Lookup(7)), ("Account_owshiddenversion", new Projected(7, $"{version}")), ("Account_Title", new Projected(7, account)),
            ("Account_Region_ID", region is { } id ? new Projected(id, $"{id}") : null), ("Account_Region_owshiddenversion", region is { } same ? new Projected(same, "1") : null),
            ("Account_Region_Title", region is { } last ? new Projected(last, $"R{last}") : null));

    /// <summary>Changes something right before the first request on a List is answered.</summary>
    private static void ChangeOnce(FakeSharePointGateway gateway, FakeSharePointGateway.FakeList list, Action change) =>
        gateway.OnCamlQuery = request =>
        {
            if (request.ListId == list.Id)
            {
                gateway.OnCamlQuery = null;
                change();
            }
        };
}
