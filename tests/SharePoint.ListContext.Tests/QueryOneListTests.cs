namespace SharePoint.Lists.Tests;

public sealed class QueryOneListTests
{
    [Fact]
    public async Task ToListAsync_returns_typed_Entities_holding_the_row_values()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(7,
            ("Title", "New intranet"),
            ("Budget", 1500d),
            ("Cost", 1234.5d),
            ("Deadline", new DateTime(2027, 3, 1, 12, 0, 0, DateTimeKind.Utc)),
            ("Approved", true));
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.ToListAsync();

        var request = Assert.Single(requests);
        Assert.Equal(7, request.Id);
        Assert.Equal("New intranet", request.Title);
        Assert.Equal(1500, request.Budget);
        Assert.Equal(1234.5m, request.Cost);
        Assert.Equal(new DateTime(2027, 3, 1, 12, 0, 0, DateTimeKind.Utc), request.Deadline);
        Assert.True(request.Approved);
    }

    [Fact]
    public async Task ToListAsync_costs_one_resolve_one_schema_load_and_one_CAML_query()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", "A"), ("Budget", 1d), ("Cost", 1d), ("Deadline", DateTime.UtcNow), ("Approved", false));
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.ToListAsync();

        var resolve = Assert.Single(gateway.ResolveRequests);
        Assert.Equal(new Uri(Projects.CustomerSiteUrl), resolve.Site);
        Assert.Equal("Lists/ProjectRequests", Assert.Single(resolve.Lists).Value);
        Assert.Single(gateway.SchemaRequests);
        var caml = Assert.Single(gateway.CamlRequests);
        Assert.Equal(list.Id, caml.ListId);
        Assert.Equal(3, gateway.Requests.Count);
    }

    [Fact]
    public async Task The_CAML_query_names_the_key_and_every_mapped_column_in_ViewFields()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.ToListAsync();

        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Budget" /><FieldRef Name="Cost" /><FieldRef Name="Deadline" /><FieldRef Name="Approved" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task An_empty_value_for_a_non_nullable_property_fails_naming_the_item_and_property()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(42, ("Title", "A"), ("Budget", null), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", false));
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.ToListAsync());

        Assert.Contains("item 42", error.Message);
        Assert.Contains("ProjectRequest.Budget", error.Message);
    }

    [Fact]
    public async Task A_fractional_Number_for_an_int_property_fails_instead_of_rounding()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(5, ("Title", "A"), ("Budget", 1500.7d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", false));
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.ToListAsync());

        Assert.Contains("item 5", error.Message);
        Assert.Contains("ProjectRequest.Budget", error.Message);
    }

    [Fact]
    public async Task ToListAsync_follows_paging_until_the_gateway_reports_no_further_page()
    {
        var (gateway, list) = Projects.Fake();
        list.PageSize = 2;
        for (var id = 1; id <= 5; id++)
        {
            list.Row(id, ("Title", $"R{id}"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", false));
        }

        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.ToListAsync();

        Assert.Equal([1, 2, 3, 4, 5], requests.Select(r => r.Id));
        Assert.Equal([null, "2", "4"], gateway.CamlRequests.Select(r => r.PagingInfo));
    }

    [Fact]
    public async Task An_empty_value_for_a_nullable_property_is_null()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", null), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", false));
        await using var context = Projects.Context(gateway);

        var request = Assert.Single(await context.ProjectRequests.ToListAsync());

        Assert.Null(request.Title);
        Assert.Null(request.Cost);
    }

    [Fact]
    public async Task A_mapped_column_missing_from_the_List_schema_fails_naming_Entity_property_List_and_Site()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProjectRequests")
            .Column("Title", PnP.Core.Model.SharePoint.FieldType.Text)
            .Column("Budget", PnP.Core.Model.SharePoint.FieldType.Number)
            .Column("Cost", PnP.Core.Model.SharePoint.FieldType.Currency)
            .Column("Deadline", PnP.Core.Model.SharePoint.FieldType.DateTime);
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.ToListAsync());

        Assert.Contains("ProjectRequest.Approved", error.Message);
        Assert.Contains("'Approved'", error.Message);
        Assert.Contains("Lists/ProjectRequests", error.Message);
        Assert.Contains(Projects.CustomerSiteUrl, error.Message);
        Assert.Empty(gateway.CamlRequests);
    }
}
