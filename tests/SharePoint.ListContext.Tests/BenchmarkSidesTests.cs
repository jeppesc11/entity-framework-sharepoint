using System.Net;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Benchmarks;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What each side of the benchmark sends, with PnP.Core over a stubbed connection. Every List has the columns of all, and every query finds the same item, so this says that the
/// comparisons run and how many requests they take, and not whether SharePoint finds what is asked for.
/// </summary>
public sealed class BenchmarkSidesTests
{
    private const string Related = """{"_ObjectType_":"SP.FieldLookupValue","LookupId":1,"LookupValue":"A"}""";

    /// <summary>What the joins of both sides are called: the first three are the library's and by hand, the others only by hand or only the library's.</summary>
    private static readonly string[] Joins = ["Customer", "Order", "Task", "OrderTask", "OrderTask_Order", "OrderTask_Order_Customer", "Regular", "Single"];

    private static readonly (string Column, string Value)[] Joined = [("ID", "1"), ("owshiddenversion", "3"), ("Title", "A"), ("customerNo", "C-1"), ("customerName", "Contoso")];

    [Fact]
    public async Task For_a_query_of_one_page_the_library_sends_as_many_requests_as_a_context_that_is_kept()
    {
        await using var sharePoint = Serving();
        using var kept = await ByHand.OpenAsync(PnP(sharePoint), HttpSharePoint.Site);
        var sides = Benchmark.SidesOf(PnP(sharePoint), kept, Lists<BenchmarkContext>(sharePoint));

        var measured = await sides.Query(Benchmark.EveryCustomer.Name, Benchmark.EveryCustomer.Raw, Benchmark.EveryCustomer.ListContext).MeasureAsync(3);

        Assert.Equal([(Sides.New, 5, 5), (Sides.Kept, 1, 1), (Sides.Library, 1, 1)], measured.Select(side => (side.Side, side.Requests, side.MostRequests)));
        Assert.All(measured, side => Assert.Equal("1 | A | C-1 | Contoso", Assert.Single(side.Runs[^1].Rows)));
    }

    [Fact]
    public async Task Every_comparison_on_the_Site_of_its_own_runs_and_gives_the_same_rows()
    {
        await using var sharePoint = Serving();
        using var kept = await ByHand.OpenAsync(PnP(sharePoint), HttpSharePoint.Site);

        var requests = new List<(string Name, IEnumerable<int> Requests)>();
        foreach (var comparison in OwnComparisons.On(PnP(sharePoint), kept, Lists<OwnContext>(sharePoint)))
        {
            var runs = new List<Run>();
            foreach (var side in comparison.Sides)
            {
                runs.Add(await side.RunAsync(1));
            }

            Assert.All(runs.Take(3), run => Assert.Equal(runs[0].Rows, run.Rows));
            Assert.NotEmpty(runs[0].Rows);
            Assert.All(runs[0].Rows, row => Assert.DoesNotContain(" | -", row, StringComparison.Ordinal)); // Which is how an empty value is written.
            requests.Add((comparison.Name, runs.Skip(1).Select(run => run.Requests)));
        }

        // By hand on the context that is kept, the library, and for items by id a request for each. The one item that a query finds stands for all.
        Assert.Collection(requests,
            query => Assert.Equal([2, 2], query.Requests),
            query => Assert.Equal([2, 2], query.Requests),
            query => Assert.Equal([2, 2], query.Requests),
            query => Assert.Equal([1, 1], query.Requests),
            ids => Assert.Equal([1, 1, 10], ids.Requests),
            ids => Assert.Equal([1, 1, 100], ids.Requests),
            ids => Assert.Equal([1, 1, 500], ids.Requests),
            ids => Assert.Equal([2, 2, 1000], ids.Requests),
            adds => Assert.Equal([1, 1], adds.Requests),
            adds => Assert.Equal([10, 10], adds.Requests),
            updates => Assert.Equal([2, 2], updates.Requests),
            updates => Assert.Equal([2, 2], updates.Requests));
    }

    /// <summary>What the README of the benchmarks says of them.</summary>
    [Fact]
    public async Task UpdateBatchAsync_checks_no_version_and_the_library_does()
    {
        System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.InvariantCulture;
        await using var sharePoint = Serving();
        using var kept = await ByHand.OpenAsync(PnP(sharePoint), HttpSharePoint.Site);
        sharePoint.Items += "," + sharePoint.Items.Replace("\"Id\":1", "\"Id\":2", StringComparison.Ordinal); // PnP.Core sends one alone, and not in a batch.
        var update = OwnComparisons.On(PnP(sharePoint), kept, Lists<OwnContext>(sharePoint))[^1];

        List<string> versions = [];
        foreach (var side in update.Sides)
        {
            sharePoint.Batched.Clear();
            await side.RunAsync(1);
            versions.AddRange(sharePoint.Batched.Where(request => request.Method != "GET").Select(request => $"{request.Method} {string.Join(",", request.IfMatch)}"));
        }

        Assert.Equal(["POST *", "POST *", "POST *", "POST *", "PATCH \"3\"", "PATCH \"3\""], versions);
    }

    [Fact]
    public async Task What_the_process_for_a_first_query_writes_is_read_again()
    {
        await using var sharePoint = Serving();
        var output = new StringWriter();
        await output.WriteLineAsync("warn: SharePoint.Lists.Query[1]");

        await FirstQuery.RunAsync(Sides.Library, PnP(sharePoint), Lists<BenchmarkContext>(sharePoint), HttpSharePoint.Site, output);

        var run = FirstQuery.Read(output.ToString());
        Assert.Equal("1 | A | C-1 | Contoso", Assert.Single(run.Rows));
        Assert.True(run.Requests > 1, "A new process has nothing open.");
        Assert.True(run.Time > TimeSpan.Zero);
    }

    [Fact]
    public async Task The_chaos_check_finds_what_its_snapshot_has()
    {
        await using var sharePoint = Serving();
        var lists = Lists<BenchmarkContext>(sharePoint);
        var file = Path.GetTempFileName();
        try
        {
            await Chaos.SnapshotAsync(lists, file);
            Assert.Equal(0, await Chaos.RunAsync(lists, file, rounds: 1, parallel: 2));

            sharePoint.Items = sharePoint.Items.Replace("Contoso", "Fabrikam", StringComparison.Ordinal);
            Assert.Equal(1, await Chaos.RunAsync(lists, file, rounds: 1, parallel: 2));
        }
        finally
        {
            File.Delete(file);
        }
    }

    private static IPnPContextFactory PnP(HttpSharePoint sharePoint) => sharePoint.Services.GetRequiredService<IPnPContextFactory>();

    private static IListContextFactory<T> Lists<T>(HttpSharePoint sharePoint) where T : ListContext => sharePoint.Services.GetRequiredService<IListContextFactory<T>>();

    private static HttpSharePoint Serving()
    {
        var sharePoint = HttpSharePoint.ForListContexts(services =>
        {
            services.AddListContext<BenchmarkContext>(options => options.BindSiteRole("Project", HttpSharePoint.Site));
            services.AddListContext<OwnContext>();
            services.ConfigureHttpClientDefaults(http => http.AddHttpMessageHandler(() => new RequestCounter()));
        });
        string[] wide = [.. WideItem.Columns.Skip(2)];
        HttpSharePoint.Field[] columns =
        [
            new("Title", FieldType.Text), new("customerNo", FieldType.Text), new("customerName", FieldType.Text),
            new("CustomerLookUp", FieldType.Lookup), new("OrderDetailLookUp", FieldType.Lookup), new("OrderTaskLookUp", FieldType.Lookup),
            new("Segment", FieldType.Choice), new("RegularBuyer", FieldType.Lookup), new("SingleBuyer", FieldType.Lookup), new("BasketArticles", FieldType.Lookup, "LookupMulti"),
            new("Amount", FieldType.Number), new("Number", FieldType.Number), new("Side", FieldType.Text), new("Stage", FieldType.Choice) { Choices = ["Low", "Medium", "High"] },
            .. wide.Select(name => new HttpSharePoint.Field(name, KindOf(name))),
        ];
        var ids = new Dictionary<string, Guid>();
        var joined = Joins.SelectMany(join => Joined.Select(column =>
            $$"""
            "{{join}}_{{column.Column}}":{"_ObjectType_":"SP.FieldLookupValue","LookupId":1,"LookupValue":"{{column.Value}}"}
            """));
        sharePoint.Items =
            $$"""
            {"_ObjectType_":"SP.ListItem","Id":1,"Title":"A","customerNo":"C-1","customerName":"Contoso","Segment":"Low","Amount":1,"Number":1,"Side":"x","Stage":"Low","owshiddenversion":3,
            "CustomerLookUp":{{Related}},"OrderDetailLookUp":{{Related}},"OrderTaskLookUp":{{Related}},"RegularBuyer":{{Related}},"SingleBuyer":{{Related}},"BasketArticles":[{{Related}}],{{string.Join(",", [.. joined, .. wide.Select(name => $"\"{name}\":{ValueOf(name)}")])}}}
            """;
        sharePoint.Answer = request => request.Method switch
        {
            "GET" => (HttpStatusCode.OK, ListAt(request.Url)),
            "POST" => (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":2}"""),
            _ => (HttpStatusCode.NoContent, ""),
        };
        sharePoint.AnswerAlone = path =>
            path.EndsWith("/ValidateUpdateListItem", StringComparison.Ordinal) ? (HttpStatusCode.OK, """{"value":[]}""")
            : path.Contains("/Lists(guid'", StringComparison.Ordinal) ? (HttpStatusCode.OK, sharePoint.Lists[Guid.Parse(path.Split("'")[1])])
            : path.Contains("/getlist(", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, ListAt(path))
            : null;
        return sharePoint;

        string ListAt(string url)
        {
            var name = url.Split("/Lists/")[1].Split('\'', '%')[0];
            lock (ids)
            {
                ids.TryAdd(name, Guid.NewGuid());
                var list = HttpSharePoint.ListOf(ids[name], columns);
                sharePoint.Lists[ids[name]] = list;
                return list;
            }
        }
    }

    private static string ValueOf(string column) => KindOf(column) switch
    {
        FieldType.Number => "2.5",
        FieldType.DateTime => "\"/Date(2026,0,1,12,0,0,0)/\"",
        _ => $"\"{column}\"",
    };

    private static FieldType KindOf(string column) => column switch
    {
        _ when column.StartsWith("Text", StringComparison.Ordinal) => FieldType.Text,
        _ when column.StartsWith("Number", StringComparison.Ordinal) => FieldType.Number,
        _ when column.StartsWith("Date", StringComparison.Ordinal) => FieldType.DateTime,
        _ => FieldType.Choice,
    };
}
