using System.Xml.Linq;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>A filter on more than 500 ids is sent as a query per 500: several times faster than one query with them all.</summary>
public sealed class ManyIdsTests
{
    private static readonly int[] Ids = Enumerable.Range(1, 1200).Reverse().ToArray();

    [Fact]
    public async Task Each_query_has_at_most_500_ids_lowest_first_so_the_items_come_in_the_order_one_query_gives()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Where(r => Ids.Contains(r.Id)).ToListAsync();

        Assert.Equal([500, 500, 200], gateway.CamlRequests.Select(r => IdsIn(r.ViewXml).Count));
        Assert.Equal(Enumerable.Range(1, 1200), gateway.CamlRequests.SelectMany(r => IdsIn(r.ViewXml)));
        Assert.All(gateway.CamlRequests, r => Assert.Single(XElement.Parse(r.ViewXml).Descendants("In")));
    }

    [Fact]
    public async Task An_id_given_twice_is_asked_for_once_so_no_item_comes_back_twice()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var twice = Ids.Concat(Ids).ToList();

        await context.ProjectRequests.Where(r => twice.Contains(r.Id)).ToListAsync();

        Assert.Equal(Enumerable.Range(1, 1200), gateway.CamlRequests.SelectMany(r => IdsIn(r.ViewXml)));
    }

    [Fact]
    public async Task Every_query_carries_the_other_conditions()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Where(r => r.Budget > 5).Where(r => Ids.Contains(r.Id) && r.Title == "A").ToListAsync();

        Assert.Equal(3, gateway.CamlRequests.Count());
        Assert.All(gateway.CamlRequests, r => Assert.Equal(["Budget", "ID", "Title"], WhereFields(r.ViewXml).Order()));
    }

    [Fact]
    public async Task A_row_limit_spans_the_queries_and_the_rest_are_not_sent_once_it_is_met()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 3);
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.Where(r => Ids.Contains(r.Id)).Take(3).ToListAsync();

        Assert.Equal(3, requests.Count);
        Assert.Single(gateway.CamlRequests);
    }

    [Theory]
    [InlineData("ordered")]
    [InlineData("alternative")]
    [InlineData("few")]
    public async Task One_query_is_sent_when_SharePoint_must_see_all_the_ids_at_once_or_they_fit(string query)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var few = Ids.Take(500).ToList();

        await (query switch
        {
            "ordered" => context.ProjectRequests.Where(r => Ids.Contains(r.Id)).OrderBy(r => r.Title),
            "alternative" => context.ProjectRequests.Where(r => Ids.Contains(r.Id) || r.Title == "A"),
            _ => context.ProjectRequests.Where(r => few.Contains(r.Id)),
        }).ToListAsync();

        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task The_Query_Plan_tells_how_many_requests_the_ids_take()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.Where(r => Ids.Contains(r.Id)).ToQueryPlanAsync();

        Assert.Equal(3, plan.ExpectedRequests);
        Assert.Contains("in 3 requests, each with at most 500 of the 1200 ids", plan.ToString());
        Assert.Equal(500, IdsIn(Assert.Single(plan.Steps).Caml).Count);
    }

    /// <summary>What the guide to querying says of its times for many items by id: the gain is that of one query, whoever sends it.</summary>
    [Fact]
    public async Task PnP_Core_sends_the_same_queries_when_they_are_written_by_hand()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = sharePoint.CreateListContext();
        await context.Notes.Where(note => Ids.Contains(note.Id)).ToListAsync();

        using var site = await sharePoint.CreatePnPContextAsync();
        var notes = await site.Web.Lists.GetByIdAsync(ReusedConnectionTests.NotesId);
        foreach (var some in Ids.Order().Chunk(500))
        {
            var values = string.Concat(some.Select(id => $"""<Value Type="Counter">{id}</Value>"""));
            await notes.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
            {
                ViewXml =
                    $"""<View Scope="Recursive"><Query><Where><In><FieldRef Name="ID" /><Values>{values}</Values></In></Where></Query>""" +
                    """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Amount" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
                AllowIncrementalResults = true,
                DatesInUtc = true,
            });
        }

        var queries = sharePoint.SentAs.Select(sent => sent.Body).Where(body => body.Contains("ViewXml", StringComparison.Ordinal)).ToList();
        Assert.Equal(6, queries.Count);
        Assert.All(queries.Take(3).Zip(queries.Skip(3)), pair => Assert.Equal(pair.First, pair.Second));
    }

    private static List<int> IdsIn(string viewXml) =>
        XElement.Parse(viewXml).Descendants("In").Descendants("Value").Select(v => int.Parse(v.Value)).ToList();

    private static IEnumerable<string> WhereFields(string viewXml) =>
        XElement.Parse(viewXml).Descendants("Where").Descendants("FieldRef").Select(f => f.Attribute("Name")!.Value);
}
