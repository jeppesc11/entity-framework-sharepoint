namespace SharePoint.Lists.Tests;

/// <summary>
/// Item Versions: every query reads <c>owshiddenversion</c> for the Entities it materializes, and the List
/// Context remembers it per instance, for the Update and Remove that send it back.
/// </summary>
public sealed class ItemVersionTests
{
    [Fact]
    public async Task A_query_reads_owshiddenversion_and_the_List_Context_remembers_each_items_version()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", "A"), ("Budget", 1.0), ("Deadline", DateTime.UtcNow), ("Approved", true), ("owshiddenversion", 3));
        list.Row(2, ("Title", "B"), ("Budget", 1.0), ("Deadline", DateTime.UtcNow), ("Approved", true), ("owshiddenversion", 1));
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.ToListAsync();

        Assert.StartsWith(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""",
            Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal([3, 1], requests.Select(r => context.TryGetVersion(r, out var version) ? version : -1));
    }

    [Theory]
    [InlineData(3)]
    [InlineData(3L)]
    [InlineData(3d)]
    [InlineData("3")]
    public void A_version_is_the_same_whichever_type_it_is_returned_as(object returned) =>
        Assert.Equal(new ItemVersion(3), ItemVersions.Of(new Dictionary<string, object?> { ["owshiddenversion"] = returned }));

    [Fact]
    public async Task An_item_read_without_a_version_has_none()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", "A"), ("Budget", 1.0), ("Deadline", DateTime.UtcNow), ("Approved", true), ("owshiddenversion", null));
        await using var context = Projects.Context(gateway);

        var request = Assert.Single(await context.ProjectRequests.ToListAsync());

        Assert.False(context.TryGetVersion(request, out _));
        Assert.False(context.TryGetVersion(new ProjectRequest { Id = 1 }, out _));
    }

    [Fact]
    public async Task Items_an_In_Memory_Join_reads_on_another_Site_have_their_versions_too()
    {
        var (gateway, engagements, clients, _) = Engagements.Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", null), ("owshiddenversion", 2));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", 1d), ("owshiddenversion", 7));
        await using var context = Engagements.Context(gateway);

        var engagement = Assert.Single(await context.Engagements.Include(e => e.Client).ToListAsync());

        Assert.All(gateway.CamlRequests, r => Assert.Contains("""<FieldRef Name="ID" /><FieldRef Name="owshiddenversion" />""", r.ViewXml));
        Assert.Equal(2, VersionOf(context, engagement));
        Assert.Equal(7, VersionOf(context, engagement.Client!));
    }

    [Fact]
    public async Task A_Server_Join_projects_the_joined_items_version_with_its_columns()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", Relations.NoLookup()), ("RelationCustomer", Relations.Lookup(3)), ("owshiddenversion", 1),
            ("Customer_owshiddenversion", new Projected(3, "5")), ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", null));
        relations.Row(2,
            ("Title", "R2"), ("RelationUser", Relations.NoLookup()), ("RelationCustomer", Relations.NoLookup()), ("owshiddenversion", 1),
            ("Customer_owshiddenversion", null), ("Customer_Title", null), ("Customer_City", null));
        await using var context = Relations.Context(gateway);

        var result = await context.Relations.Include(r => r.Customer).ToListAsync();

        var caml = Assert.Single(gateway.CamlRequests).ViewXml;
        Assert.Contains("""<FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" />""", caml);
        Assert.Contains("""<Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" />""", caml);
        Assert.Equal(5, VersionOf(context, result[0].Customer!));
        Assert.Null(result[1].Customer);
    }

    [Fact]
    public async Task A_join_made_only_to_filter_projects_no_version()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        var plan = await context.Relations.Where(r => r.Customer!.Title == "Contoso").ToQueryPlanAsync();

        Assert.DoesNotContain("Customer_owshiddenversion", Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task A_follow_up_fetch_does_not_replace_the_version_read_with_the_projected_columns()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        orders.Row(1,
            ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("owshiddenversion", 1), ("Account_owshiddenversion", new Projected(7, "5")),
            ("Account_Title", new Projected(7, "Contoso")), ("Account_Revenue", new Projected(7, "")), ("Account_Since", new Projected(7, "")),
            ("Account_Balance", new Projected(7, "")));

        // Changed between the two requests: what the query's filter could see is version 5, so that is the version an Update must send, though all columns are read anew by then.
        accounts.Row(7,
            ("Title", "Contoso Ltd"), ("Notes", null), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()),
            ("owshiddenversion", 9));
        await using var context = Accounts.Context(gateway);

        var order = Assert.Single(await context.Orders.Include(o => o.Account).ToListAsync());

        Assert.Equal(3, gateway.CamlRequests.Count());
        Assert.Equal("Contoso Ltd", order.Account!.Title);
        Assert.Equal(5, VersionOf(context, order.Account));
    }

    private static int? VersionOf(ListContext context, object instance) =>
        context.TryGetVersion(instance, out var version) ? version : null;
}
