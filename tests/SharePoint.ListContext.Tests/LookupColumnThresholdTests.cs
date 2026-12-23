using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Wide;

namespace SharePoint.Lists.Tests;

/// <summary>
/// SharePoint refuses a query for which it has to look up more than twelve columns. The fake here refuses
/// such requests too (<see cref="SharePointLookups"/>), and returns only the fields a request names.
/// </summary>
public sealed class LookupColumnThresholdTests
{
    [Fact]
    public async Task Any_number_of_lookups_are_read_for_their_ids_in_one_request()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Hubs.ToQueryPlanAsync();
        var result = await context.Hubs.ToListAsync();

        Assert.Equal(1, plan.ExpectedRequests);
        Assert.DoesNotContain("threshold", plan.ToString());
        Assert.Equal(["H1", "H2"], result.Select(h => h.Title));
        Assert.Equal(Enumerable.Range(1, 14).Select(i => (int?)i), LookupIds(result[0]));
        Assert.Equal(Enumerable.Range(101, 14).Select(i => (int?)i), LookupIds(result[1]));
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_query_reading_what_fourteen_lookups_show_fetches_two_of_them_by_the_ids_of_its_items_and_fills_every_one()
    {
        var (gateway, hubs, _) = Fake();
        await using var context = Context(gateway);

        var result = await context.ShownHubs.ToListAsync();

        Assert.Equal(["H1", "H2"], result.Select(h => h.Title));
        Assert.Equal(Enumerable.Range(1, 14), result[0].Lookups.Select(l => l!.LookupId));
        Assert.Equal(Enumerable.Range(101, 14), result[1].Lookups.Select(l => l!.LookupId));
        Assert.Equal(2, gateway.CamlRequests.Count());
        Assert.All(gateway.CamlRequests, r => Assert.Equal(hubs.Id, r.ListId));
    }

    [Fact]
    public async Task The_Query_Plan_shows_which_lookups_are_fetched_apart_and_the_query_without_them()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.ShownHubs.ToQueryPlanAsync();

        var step = Assert.Single(plan.Steps);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="HubL01" /><FieldRef Name="HubL02" /><FieldRef Name="HubL03" /><FieldRef Name="HubL04" /><FieldRef Name="HubL05" /><FieldRef Name="HubL06" /><FieldRef Name="HubL07" /><FieldRef Name="HubL08" /><FieldRef Name="HubL09" /><FieldRef Name="HubL10" /><FieldRef Name="HubL11" /><FieldRef Name="HubL12" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Contains(
            "SharePoint would look up as many as 14 columns for the step, more than its limit of 12, so HubL13, HubL14 are fetched by ID once its items are known",
            plan.ToString());
        Assert.Null(plan.ExpectedRequests);
    }

    [Fact]
    public async Task Each_page_has_its_lookups_past_the_threshold_fetched_by_the_ids_of_its_items()
    {
        var (gateway, hubs, _) = Fake();
        hubs.PageSize = 1;
        await using var context = Context(gateway);

        var result = await context.ShownHubs.ToListAsync();

        Assert.Equal([14, 114], result.Select(h => h.HubL14!.LookupId));
        // One fetch by id per page, for that page's item alone (the fake pages it too, as it ignores the filter).
        var byId = gateway.CamlRequests.Select(r => r.ViewXml).Where(v => v.Contains("<In>")).Distinct().ToList();
        Assert.Equal(2, byId.Count);
        Assert.Contains("""<In><FieldRef Name="ID" /><Values><Value Type="Counter">1</Value></Values></In>""", byId[0]);
        Assert.Contains("""<In><FieldRef Name="ID" /><Values><Value Type="Counter">2</Value></Values></In>""", byId[1]);
    }

    [Fact]
    public async Task An_included_item_whose_follow_up_fetch_reads_fourteen_lookups_gets_every_one()
    {
        var (gateway, _, refs) = Fake();
        refs.Row(7, ("Title", "R7"), ("RefHub", Relations.Lookup(2)), ("Hub_Title", new Projected(2, "H2")));
        await using var context = Context(gateway);

        var reference = Assert.Single(await context.HubRefs.Include(r => r.Hub).ToListAsync());

        Assert.Equal("H2", reference.Hub!.Title);
        Assert.Equal(Enumerable.Range(101, 14).Select(i => (int?)i), LookupIds(reference.Hub));
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task Any_number_of_lookups_can_be_compared_by_their_ids()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        await context.Hubs
            .Where(h => h.L01Id == 1 && h.L02Id != 2 && h.L03Id > 3 && h.L04Id != null && h.L05Id == null && h.L06Id == 6 && h.L07Id == 7 &&
                        h.L08Id == 8 && h.L09Id == 9 && h.L10Id == 10 && h.L11Id == 11 && h.L12Id == 12 && h.L13Id == 13)
            .Select(h => h.Title)
            .ToListAsync();

        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task What_is_fetched_apart_stays_within_the_threshold_too()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        // The filter has the query read the ids of thirteen, so what they show takes two requests more.
        var result = await context.ShownHubs
            .Where(h => h.Title == "H1" || h.HubL01 == null || h.HubL02 == null || h.HubL03 == null || h.HubL04 == null || h.HubL05 == null || h.HubL06 == null ||
                        h.HubL07 == null || h.HubL08 == null || h.HubL09 == null || h.HubL10 == null || h.HubL11 == null || h.HubL12 == null || h.HubL13 == null)
            .ToListAsync();

        Assert.Equal(3, gateway.CamlRequests.Count());
        Assert.Equal(Enumerable.Range(1, 14), result[0].Lookups.Select(l => l!.LookupId));
    }

    [Fact]
    public async Task An_ordering_by_what_a_lookup_shows_counts_also_where_the_query_does_not_read_it()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var query = context.ShownHubs.OrderBy(h => h.HubL14)
            .Select(h => new { h.HubL01, h.HubL02, h.HubL03, h.HubL04, h.HubL05, h.HubL06, h.HubL07, h.HubL08, h.HubL09, h.HubL10, h.HubL11, h.HubL12 });

        var plan = await query.ToQueryPlanAsync();
        await query.ToListAsync();

        Assert.Contains("SharePoint would look up as many as 13 columns for the step, more than its limit of 12, so HubL12 is fetched by ID", plan.ToString());
    }

    [Fact]
    public async Task Each_join_counts_also_the_second_that_follows_one_lookup()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var query = context.ShownHubs.Include(h => h.First).Include(h => h.FirstToo);

        var plan = await query.ToQueryPlanAsync();
        await query.ToListAsync();

        Assert.Contains("SharePoint would look up as many as 15 columns for the step, more than its limit of 12, so HubL12, HubL13, HubL14 are fetched", plan.ToString());
    }

    [Fact]
    public async Task A_join_that_goes_on_from_a_joined_List_counts_twice_since_SharePoint_may_look_up_its_column_once_more()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var query = context.ShownHubs.Include(h => h.First).ThenInclude(s => s!.Wheel).Include(h => h.FirstToo).ThenInclude(s => s!.Wheel);

        var plan = await query.ToQueryPlanAsync();
        await query.ToListAsync();

        // Four joins, one more for the column that two of them follow, and what thirteen more lookups show.
        Assert.Equal(["First", "First.Wheel", "FirstToo", "FirstToo.Wheel"], plan.Steps[0].ServerJoins);
        Assert.Contains(
            "as many as 18 columns for the step, more than its limit of 12, so HubL09, HubL10, HubL11, HubL12, HubL13, HubL14 are fetched by ID", plan.ToString());
    }

    [Fact]
    public async Task Joins_that_may_be_too_many_are_left_to_SharePoint_whose_refusal_says_what_to_do()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var query = context.HubRefs
            .Include(r => r.Hub).ThenInclude(h => h!.L01).Include(r => r.Hub).ThenInclude(h => h!.L02).Include(r => r.Hub).ThenInclude(h => h!.L03)
            .Include(r => r.Hub).ThenInclude(h => h!.L04).Include(r => r.Hub).ThenInclude(h => h!.L05).Include(r => r.Hub).ThenInclude(h => h!.L06);

        Assert.DoesNotContain("threshold", (await query.ToQueryPlanAsync()).ToString());
        var error = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync());

        Assert.Contains("List Lists/HubRefs on Site https://contoso.sharepoint.com/sites/customer-1", error.Message);
        Assert.EndsWith("It may look up the lookup that a ThenInclude follows twice. Include fewer navigations in one query.", error.Message);
    }

    [Fact]
    public async Task A_query_joining_through_more_lookups_than_the_threshold_fails_at_plan_time_naming_the_List_Site_and_columns()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var twelve = context.Hubs.Include(h => h.L01).Include(h => h.L02).Include(h => h.L03).Include(h => h.L04).Include(h => h.L05).Include(h => h.L06)
            .Include(h => h.L07).Include(h => h.L08).Include(h => h.L09).Include(h => h.L10).Include(h => h.L11).Include(h => h.L12);
        await twelve.ToListAsync();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => twelve.Include(h => h.L13).ToQueryPlanAsync());

        Assert.Contains("List Lists/Hubs on Site https://contoso.sharepoint.com/sites/customer-1", error.Message);
        Assert.Contains("look up 13 columns (HubL01, HubL02,", error.Message);
        Assert.Contains("HubL13)", error.Message);
        Assert.Contains("more than 12", error.Message);
        Assert.Contains("joins through, orders by or compares with null 13 of them", error.Message);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task Joins_that_go_on_from_a_joined_List_are_named_by_the_alias_of_that_List()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.HubRefs
            .Include(r => r.Hub).ThenInclude(h => h!.L01).Include(r => r.Hub).ThenInclude(h => h!.L02).Include(r => r.Hub).ThenInclude(h => h!.L03)
            .Include(r => r.Hub).ThenInclude(h => h!.L04).Include(r => r.Hub).ThenInclude(h => h!.L05).Include(r => r.Hub).ThenInclude(h => h!.L06)
            .Include(r => r.Hub).ThenInclude(h => h!.L07).Include(r => r.Hub).ThenInclude(h => h!.L08).Include(r => r.Hub).ThenInclude(h => h!.L09)
            .Include(r => r.Hub).ThenInclude(h => h!.L10).Include(r => r.Hub).ThenInclude(h => h!.L11).Include(r => r.Hub).ThenInclude(h => h!.L12)
            .ToQueryPlanAsync());

        Assert.Contains("look up 13 columns (RefHub, Hub.HubL01, Hub.HubL02,", error.Message);
    }

    [Fact]
    public async Task A_refusal_the_plan_did_not_foresee_names_the_List_and_Site_instead_of_suggesting_incremental_results()
    {
        // As if the List had a column SharePoint looks up and the library does not know as one.
        var (gateway, hubs, _) = Fake();
        hubs.LookupColumnThreshold = 11;
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.ShownHubs.ToListAsync());

        Assert.Contains("List Lists/Hubs on Site https://contoso.sharepoint.com/sites/customer-1", error.Message);
        Assert.Contains("lookup column threshold", error.Message);
        Assert.Contains("please report this with the List's column types", error.Message);
        Assert.DoesNotContain("AllowIncrementalResults", error.Message);
    }

    private static IEnumerable<int?> LookupIds(Hub hub) =>
        typeof(Hub).GetProperties().Where(p => p.Name.StartsWith('L') && p.Name.EndsWith("Id")).OrderBy(p => p.Name).Select(p => (int?)p.GetValue(hub));
}
