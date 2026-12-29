using System.Collections.Concurrent;
using System.Diagnostics;
using System.Net;
using Microsoft.Extensions.Logging;
using PnP.Core;

namespace SharePoint.Lists.Tests;

/// <summary>The activity that each query is in a trace: what it tells, and which requests belong to it.</summary>
public sealed class QueryTraceTests
{
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    [Fact]
    public async Task A_query_is_one_activity_that_tells_its_List_and_Site_and_what_it_took()
    {
        using var trace = new RecordedTrace();
        await using var context = Notes.Context(WithTwoNotes().Gateway);

        await context.Notes.ToListAsync();

        var query = Assert.Single(trace.Ended);
        Assert.Equal(("query Lists/Notes", ActivityKind.Client, ActivityStatusCode.Unset), (query.DisplayName, query.Kind, query.Status));
        Assert.Same(trace.Caller, query.Parent);
        AssertTells(
            query,
            ("db.system.name", "sharepoint"),
            ("db.operation.name", "query"),
            ("db.collection.name", "Lists/Notes"),
            ("db.namespace", Notes.CustomerSiteUrl),
            ("sharepoint.outcome", "Ran"),
            ("sharepoint.requests", "1"),
            ("db.response.returned_rows", "2"),
            ("sharepoint.throttled_ms", "0"));
    }

    [Fact]
    public async Task Every_page_belongs_to_the_query_and_what_the_caller_does_between_two_items_belongs_to_the_caller()
    {
        using var trace = new RecordedTrace();
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.NextPages = [sharePoint.Items, sharePoint.Items];
        var sent = RequestsOf(sharePoint);
        await using var context = sharePoint.CreateListContext();

        var between = new List<Activity?>();
        await foreach (var _ in context.Notes.AsAsyncEnumerable())
        {
            await Task.Yield();
            between.Add(Activity.Current);
        }

        Assert.Equal([trace.Caller, trace.Caller, trace.Caller], between);
        Assert.Same(trace.Caller, Activity.Current);
        var query = Assert.Single(trace.Ended);
        Assert.Equal(3, sent.Count(request => request.Url == Query));
        Assert.Contains(sent, request => request.Url == "_api/Web"); // The one that opens the Site is the query's too.
        Assert.All(sent, request => Assert.Same(query, request.Activity));
        Assert.Equal(("3", "3"), (Tag(query, "sharepoint.requests"), Tag(query, "db.response.returned_rows")));
    }

    [Fact]
    public async Task Two_queries_at_the_same_time_have_their_own_requests_each()
    {
        using var trace = new RecordedTrace();
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var first = await TimeLimitTests.OpenAsync(sharePoint);
        await using var second = await TimeLimitTests.OpenAsync(sharePoint);
        var opened = trace.Ended.Count;
        var sent = RequestsOf(sharePoint);
        var both = new TaskCompletionSource();
        sharePoint.NextPages = [sharePoint.Items];
        sharePoint.AnswersAfter = _ =>
        {
            if (sent.Count == 2)
            {
                both.TrySetResult();
            }

            return both.Task;
        };

        await Task.WhenAll(first.Notes.ToListAsync(), second.Notes.ToListAsync());

        var queries = trace.Ended.Skip(opened).ToList();
        Assert.Equal(2, queries.Count);
        Assert.All(queries, query => Assert.Equal(2, sent.Count(request => request.Activity == query)));
        Assert.Equal(4, sent.Count);
    }

    /// <summary>Both wait for it, but it is sent once.</summary>
    [Fact]
    public async Task What_opens_the_Site_for_two_queries_belongs_to_the_first()
    {
        using var trace = new RecordedTrace();
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var sent = RequestsOf(sharePoint);
        await using var context = sharePoint.CreateListContext();

        await Task.WhenAll(context.Notes.ToListAsync(), context.Comments.ToListAsync());

        Assert.Equal(2, trace.Ended.Count);
        Assert.Equal("query Lists/Notes", Assert.Single(sent, request => request.Url == "_api/Web").Activity?.DisplayName);
    }

    [Fact]
    public async Task One_that_SharePoint_refuses_is_an_error_with_the_type_of_the_exception_SharePoints_status_and_request_id()
    {
        using var trace = new RecordedTrace();
        var (gateway, list) = WithTwoNotes();
        list.RefusesQuery = _ => new SharePointRestServiceException(
            ErrorType.SharePointRestServiceError,
            500,
            HttpSharePoint.Error("-1, Microsoft.SharePoint.SPException", "Cannot look for 'Secret'."),
            new() { ["SPRequestGuid"] = HttpSharePoint.RequestId });
        await using var context = Notes.Context(gateway);

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.Notes.Where(n => n.Title == "Secret").ToListAsync());

        var query = Assert.Single(trace.Ended);
        Assert.Equal((ActivityStatusCode.Error, null), (query.Status, query.StatusDescription));
        Assert.Equal(
            ("Failed", "PnP.Core.SharePointRestServiceException", "500", HttpSharePoint.RequestId, "1"),
            (Tag(query, "sharepoint.outcome"), Tag(query, "error.type"), Tag(query, "db.response.status_code"), Tag(query, "sharepoint.request_id"), Tag(query, "sharepoint.requests")));
        AssertHasNoSecret(query);
    }

    /// <summary>One whose Site does not open, and one that the library refuses once it knows the columns.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task One_that_sends_nothing_itself_ends_as_an_error_too(bool isClosed)
    {
        using var trace = new RecordedTrace();
        var (gateway, list) = WithTwoNotes();
        gateway.FailNextConnect = isClosed;
        list.Columns.RemoveAll(column => column.InternalName == "Amount");
        await using var context = Notes.Context(gateway);

        var error = await Assert.ThrowsAnyAsync<Exception>(() => context.Notes.ToListAsync());

        var query = Assert.Single(trace.Ended);
        Assert.Equal((ActivityStatusCode.Error, error.GetType().FullName, "0"), (query.Status, Tag(query, "error.type"), Tag(query, "sharepoint.requests")));
    }

    [Fact]
    public async Task One_that_is_cancelled_ends_then_and_is_no_error()
    {
        using var trace = new RecordedTrace();
        using var leaves = new CancellationTokenSource();
        await using var context = Notes.Context(WithTwoNotes().Gateway);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        {
            await foreach (var _ in context.Notes.AsAsyncEnumerable().WithCancellation(leaves.Token))
            {
                await leaves.CancelAsync();
            }
        });

        AssertEndedEarly(Assert.Single(trace.Ended), "Cancelled");
    }

    [Fact]
    public async Task One_that_is_left_half_way_ends_then_and_is_no_error()
    {
        using var trace = new RecordedTrace();
        await using var context = Notes.Context(WithTwoNotes().Gateway);

        await foreach (var _ in context.Notes.AsAsyncEnumerable())
        {
            Assert.Empty(trace.Ended);
            break;
        }

        AssertEndedEarly(Assert.Single(trace.Ended), "Left");
        Assert.Same(trace.Caller, Activity.Current);
    }

    [Fact]
    public async Task The_line_of_the_log_belongs_to_the_query_too()
    {
        using var trace = new RecordedTrace();
        using var log = new ActivityOfLines();
        await using var context = Notes.Context(WithTwoNotes().Gateway, log);

        await context.Notes.ToListAsync();

        var query = Assert.Single(trace.Ended);
        Assert.NotEmpty(log.Activities);
        Assert.All(log.Activities, activity => Assert.Same(query, activity));
    }

    /// <summary>
    /// One is refused, and the other comes to the gate a second later. Each has the time that it waited itself, and neither that of both, which is longer than it took.
    /// </summary>
    [Fact]
    public async Task When_SharePoint_throttles_each_of_two_queries_has_the_time_that_it_waited_itself()
    {
        using var trace = new RecordedTrace();
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var first = await TimeLimitTests.OpenAsync(sharePoint);
        await using var second = await TimeLimitTests.OpenAsync(sharePoint);
        var opened = trace.Ended.Count;
        var asked = 0;
        sharePoint.Refuses = _ => Interlocked.Increment(ref asked) == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(TimeLimitTests.Seconds(3))) : null;

        var isRefused = TimeAsync(first);
        await ThrottledTests.HeldAsync(sharePoint);
        await Task.Delay(TimeSpan.FromSeconds(1));
        var took = (await Task.WhenAll(isRefused, TimeAsync(second))).Order().ToList();
        await first.Notes.ToListAsync();

        // The one that has waited for less may still end first.
        var waited = trace.Ended.Skip(opened).Select(query => int.Parse(Tag(query, "sharepoint.throttled_ms")!, null)).Order().ToList();
        Assert.Equal(3, waited.Count);
        Assert.Equal(0, waited[0]);
        Assert.InRange(waited[1], 1, took[0]);
        Assert.InRange(waited[2], (TimeLimitTests.Seconds(3) * 1000) - 100, took[1]);

        static async Task<int> TimeAsync(NotesContext context)
        {
            var begun = Stopwatch.GetTimestamp();
            await context.Notes.ToListAsync();
            return (int)Stopwatch.GetElapsedTime(begun).TotalMilliseconds;
        }
    }

    [Fact]
    public async Task One_that_is_cancelled_while_it_waits_has_the_time_until_then()
    {
        using var trace = new RecordedTrace();
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(60));
        using var leaves = new CancellationTokenSource();

        var query = context.Notes.ToListAsync(leaves.Token);
        await ThrottledTests.HeldAsync(sharePoint);
        await Task.Delay(TimeSpan.FromMilliseconds(300));
        await leaves.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => query);

        Assert.InRange(int.Parse(Tag(trace.Ended[^1], "sharepoint.throttled_ms")!, null), 200, 10_000);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) WithTwoNotes()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "Secret"), ("Amount", 1d)).Row(2, ("Title", "B"), ("Amount", 2d));
        return (gateway, list);
    }

    /// <summary>Each request that SharePoint gets from now on, and the activity that it is sent in, which is the one that .NET makes that of the request part of.</summary>
    private static ConcurrentQueue<(string Url, Activity? Activity)> RequestsOf(HttpSharePoint sharePoint)
    {
        var sent = new ConcurrentQueue<(string, Activity?)>();
        sharePoint.Arrives = url =>
        {
            sent.Enqueue((url, Activity.Current));
            return Arrival.Whole;
        };
        return sent;
    }

    private static string? Tag(Activity activity, string name) => RecordedTrace.TagsOf(activity).GetValueOrDefault(name);

    private static void AssertTells(Activity activity, params (string Name, string Value)[] tags) =>
        Assert.Equal(tags.OrderBy(tag => tag.Name, StringComparer.Ordinal), RecordedTrace.TagsOf(activity).Select(tag => (tag.Key, tag.Value)).OrderBy(tag => tag.Key, StringComparer.Ordinal));

    private static void AssertEndedEarly(Activity query, string outcome) =>
        Assert.Equal(
            (outcome, "1", null, ActivityStatusCode.Unset),
            (Tag(query, "sharepoint.outcome"), Tag(query, "db.response.returned_rows"), Tag(query, "error.type"), query.Status));

    private static void AssertHasNoSecret(Activity activity) =>
        Assert.All(RecordedTrace.TagsOf(activity).Values.Append(activity.DisplayName), text => Assert.DoesNotContain("Secret", text, StringComparison.OrdinalIgnoreCase));

    /// <summary>The activity that each line of the log is written in, by which a logger puts it in the trace.</summary>
    private sealed class ActivityOfLines : ILoggerFactory, ILogger
    {
        public List<Activity?> Activities { get; } = [];

        public ILogger CreateLogger(string categoryName) => this;

        public void AddProvider(ILoggerProvider provider)
        {
        }

        public IDisposable? BeginScope<TState>(TState state)
            where TState : notnull => null;

        public bool IsEnabled(LogLevel logLevel) => true;

        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter) =>
            Activities.Add(Activity.Current);

        public void Dispose()
        {
        }
    }
}
