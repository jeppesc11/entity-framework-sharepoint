using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

public sealed class TerminalOperatorTests
{
    [Fact]
    public async Task FindAsync_reads_the_item_with_the_id_and_remembers_its_version_so_it_can_be_updated()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(7, ("Title", "Website"), ("Budget", 10), ("Deadline", DateTime.UtcNow), ("Approved", true), ("owshiddenversion", 3));
        await using var context = Projects.Context(gateway);

        var request = await context.ProjectRequests.FindAsync(7);

        Assert.Equal((7, "Website"), (request?.Id, request?.Title));
        var view = Assert.Single(gateway.CamlRequests).ViewXml;
        Assert.StartsWith("""<View Scope="Recursive"><Query><Where><Eq><FieldRef Name="ID" /><Value Type="Counter">7</Value></Eq></Where></Query>""", view);
        Assert.EndsWith("""<RowLimit Paged="TRUE">1</RowLimit></View>""", view);
        context.ProjectRequests.Update(request!);
        await context.SaveChangesAsync();
        Assert.Equal(new ItemVersion(3), Assert.IsType<WriteRequest.Update>(Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests))).Version);
    }

    [Fact]
    public async Task FindAsync_returns_null_when_no_item_has_the_id()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.Null(await context.ProjectRequests.FindAsync(7));
    }

    [Fact]
    public async Task FindAsync_reads_the_item_again_each_time_since_nothing_is_tracked()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(7, ("Title", "Website"), ("Budget", 10), ("Deadline", DateTime.UtcNow), ("Approved", true), ("owshiddenversion", 3));
        await using var context = Projects.Context(gateway);
        var before = await context.ProjectRequests.FindAsync(7);
        list.ChangeElsewhere(7, ("Title", "Intranet"));

        var after = await context.ProjectRequests.FindAsync(7);

        Assert.Equal(("Website", "Intranet"), (before?.Title, after?.Title));
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task FirstOrDefaultAsync_requests_a_row_limit_of_1_and_returns_null_on_no_rows()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var request = await context.ProjectRequests.OrderBy(r => r.Title).FirstOrDefaultAsync();

        Assert.Null(request);
        var view = Assert.Single(gateway.CamlRequests).ViewXml;
        Assert.StartsWith("""<View Scope="Recursive"><Query><OrderBy><FieldRef Name="Title" /></OrderBy></Query>""", view);
        Assert.EndsWith("""<RowLimit Paged="TRUE">1</RowLimit></View>""", view);
    }

    [Fact]
    public async Task FirstOrDefaultAsync_returns_the_first_Entity_SharePoint_returns()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 3);
        list.PageSize = 1;
        await using var context = Projects.Context(gateway);

        var request = await context.ProjectRequests.FirstOrDefaultAsync();

        Assert.Equal(1, request?.Id);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task FirstAsync_returns_the_first_Entity_with_a_row_limit_of_1()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 3);
        await using var context = Projects.Context(gateway);

        var request = await context.ProjectRequests.FirstAsync();

        Assert.Equal(1, request.Id);
        Assert.Contains("<RowLimit Paged=\"TRUE\">1</RowLimit>", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task FirstAsync_on_no_rows_throws_naming_the_Entity_List_and_Site()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.FirstAsync());

        Assert.Contains("ProjectRequest", error.Message);
        Assert.Contains("Lists/ProjectRequests", error.Message);
        Assert.Contains(Projects.CustomerSiteUrl, error.Message);
    }

    [Fact]
    public async Task SingleOrDefaultAsync_requests_a_row_limit_of_2_and_returns_null_on_no_rows()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var request = await context.ProjectRequests.SingleOrDefaultAsync();

        Assert.Null(request);
        Assert.Contains("<RowLimit Paged=\"TRUE\">2</RowLimit>", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task SingleOrDefaultAsync_returns_the_only_Entity()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 1);
        await using var context = Projects.Context(gateway);

        var request = await context.ProjectRequests.SingleOrDefaultAsync();

        Assert.Equal(1, request?.Id);
    }

    [Fact]
    public async Task SingleOrDefaultAsync_on_more_than_one_row_throws_naming_the_Entity_List_and_Site()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 5);
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.SingleOrDefaultAsync());

        Assert.Contains("more than one", error.Message);
        Assert.Contains("ProjectRequest", error.Message);
        Assert.Contains("Lists/ProjectRequests", error.Message);
        Assert.Contains(Projects.CustomerSiteUrl, error.Message);
    }

    [Fact]
    public async Task SingleAsync_returns_the_only_Entity_and_throws_on_none_or_several()
    {
        var (gateway, list) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.SingleAsync());
        OrderingAndRowLimitTests.AddRows(list, 1);
        Assert.Equal(1, (await context.ProjectRequests.SingleAsync()).Id);
        OrderingAndRowLimitTests.AddRows(list, 1);
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.SingleAsync());
        Assert.All(gateway.CamlRequests, r => Assert.Contains("<RowLimit Paged=\"TRUE\">2</RowLimit>", r.ViewXml));
    }

    [Fact]
    public async Task AnyAsync_requests_a_row_limit_of_1_and_tells_whether_a_row_exists()
    {
        var (gateway, list) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.False(await context.ProjectRequests.AnyAsync());
        OrderingAndRowLimitTests.AddRows(list, 3);
        Assert.True(await context.ProjectRequests.AnyAsync());
        Assert.All(gateway.CamlRequests, r => Assert.Contains("<RowLimit Paged=\"TRUE\">1</RowLimit>", r.ViewXml));
    }

    /// <summary>The answer does not depend on that, and it may be what cannot be read.</summary>
    [Fact]
    public async Task AnyAsync_does_without_what_the_query_includes_or_selects()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("Title", null), ("RelationCustomer", Relations.Lookup(3)));
        await using var context = Relations.Context(gateway);

        Assert.True(await context.Relations.Include(r => r.Customer).AnyAsync());
        Assert.True(await context.Relations.Select(r => r.Title!.Length).AnyAsync());

        Assert.Equal(
            Enumerable.Repeat("""<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /></ViewFields><RowLimit Paged="TRUE">1</RowLimit></View>""", 2),
            gateway.CamlRequests.Select(r => r.ViewXml));
    }

    [Fact]
    public async Task A_terminal_operator_keeps_a_smaller_Take()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Take(1).SingleOrDefaultAsync();

        Assert.Contains("<RowLimit Paged=\"TRUE\">1</RowLimit>", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task A_terminal_operator_after_Take_zero_sends_no_request()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 1);
        await using var context = Projects.Context(gateway);

        Assert.Null(await context.ProjectRequests.Take(0).FirstOrDefaultAsync());
        Assert.False(await context.ProjectRequests.Take(0).AnyAsync());
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Every_terminal_operator_with_a_predicate_translates_it_like_Where_instead_of_filtering_in_memory()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 1);
        await using var context = Projects.Context(gateway);
        var requests = context.ProjectRequests;

        // A predicate no CAML can express must fail translation, never be evaluated against fetched rows.
        await AssertUntranslatable(() => requests.FirstOrDefaultAsync(r => r.Title!.GetHashCode() == 1));
        await AssertUntranslatable(() => requests.FirstAsync(r => r.Title!.GetHashCode() == 1));
        await AssertUntranslatable(() => requests.SingleOrDefaultAsync(r => r.Title!.GetHashCode() == 1));
        await AssertUntranslatable(() => requests.SingleAsync(r => r.Title!.GetHashCode() == 1));
        await AssertUntranslatable(() => requests.AnyAsync(r => r.Title!.GetHashCode() == 1));
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_predicate_after_Take_throws_because_SharePoint_applies_the_row_limit_last()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var terminal = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.ProjectRequests.Take(5).FirstOrDefaultAsync(r => r.Approved));
        var where = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.ProjectRequests.Take(5).Where(r => r.Approved).ToListAsync());

        Assert.All([terminal, where], error =>
        {
            Assert.Contains("'Where' after 'Take'", error.Message);
            Assert.Contains("ProjectRequest", error.Message);
        });
        Assert.Empty(gateway.CamlRequests);
    }

    private static async Task AssertUntranslatable(Func<Task> query)
    {
        var error = await Assert.ThrowsAsync<NotSupportedException>(query);
        Assert.Contains("ProjectRequest", error.Message);
    }
}
