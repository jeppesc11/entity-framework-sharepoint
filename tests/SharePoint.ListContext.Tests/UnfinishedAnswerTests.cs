using System.Globalization;
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Answers of which only a part arrives, with PnP.Core over a stubbed connection. PnP.Core 1.18 and 1.19 read most answers outside their own time limit. If the
/// connection went silent halfway through one, a query never ended, nor did any other that needs the same answer. Now the library's own requests end at the
/// limit. What the application sends itself, over the same HTTP client, is left as it is.
/// </summary>
public sealed class UnfinishedAnswerTests
{
    private const string Batch = "_api/$batch";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>Far more than the limit in these tests. What is still under way then would never have ended.</summary>
    private static readonly TimeSpan ForEver = TimeSpan.FromSeconds(60);

    [Fact]
    public async Task A_List_Context_that_waited_for_an_answer_that_stalls_asks_again_and_gets_its_items()
    {
        await using var sharePoint = WithAShortLimit();
        await using var first = sharePoint.CreateListContext();
        await using var second = sharePoint.CreateListContext();
        var asked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        sharePoint.Arrives = url => url == Batch && asked.TrySetResult() ? Arrival.Stalls : Arrival.Whole;

        var asks = first.Notes.ToListAsync();
        await asked.Task.WaitAsync(ForEver);
        var waits = second.Notes.ToListAsync();

        await FailsAtTheLimitAsync(asks);
        Assert.Equal("A", Assert.Single(await waits.WaitAsync(ForEver)).Title);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public async Task A_query_fails_at_the_limit_when_the_answer_with_one_of_its_pages_stalls_and_its_List_Context_can_query_again(int page)
    {
        await using var sharePoint = WithAShortLimit();
        sharePoint.NextPages = ["""{"_ObjectType_":"SP.ListItem","Id":2,"Title":"B"}"""];
        await using var context = sharePoint.CreateListContext();
        var asked = 0;
        sharePoint.Arrives = url => url == Query && ++asked == page ? Arrival.Stalls : Arrival.Whole;

        await FailsAtTheLimitAsync(context.Notes.ToListAsync());

        Assert.Equal(["A", "B"], (await context.Notes.ToListAsync().WaitAsync(ForEver)).Select(note => note.Title));
    }

    [Fact]
    public async Task Looking_up_users_fails_at_the_limit_when_the_answer_stalls_and_the_List_Context_can_query_afterwards()
    {
        await using var sharePoint = WithAShortLimit();
        await using var context = sharePoint.CreateListContext();
        var asked = 0;
        sharePoint.Arrives = url => url == Batch && ++asked == 1 ? Arrival.Stalls : Arrival.Whole;

        await FailsAtTheLimitAsync(context.EnsureUsersAsync("CustomerSite", ["ann@contoso.com", "bo@contoso.com"]));

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync().WaitAsync(ForEver)).Title);
    }

    /// <summary>
    /// SharePoint refuses for throttling before it does anything, and the status that says so has arrived. After any other answer the save may have been carried out.
    /// </summary>
    [Theory]
    [InlineData(Arrival.Stalls, null, ChangeOutcome.Unknown)]
    [InlineData(Arrival.Stalls, HttpStatusCode.InternalServerError, ChangeOutcome.Unknown)]
    [InlineData(Arrival.Stalls, HttpStatusCode.TooManyRequests, ChangeOutcome.Failed)]
    [InlineData(Arrival.BreaksOff, null, ChangeOutcome.Unknown)]
    [InlineData(Arrival.BreaksOff, HttpStatusCode.InternalServerError, ChangeOutcome.Unknown)]
    public async Task A_save_whose_answer_does_not_arrive_whole_is_sent_once_and_has_an_Unknown_Outcome_unless_SharePoint_was_throttling(
        Arrival arrival, HttpStatusCode? refusal, ChangeOutcome outcome)
    {
        await using var sharePoint = WithAShortLimit();
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        sharePoint.RefusesBatches = refusal;
        sharePoint.Arrives = _ => arrival;
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync().WaitAsync(ForEver));

        Assert.Equal(outcome, Assert.Single(error.Changes).Outcome);
        Assert.Equal([Batch], sharePoint.Sent);
    }

    /// <summary>
    /// SharePoint refuses some of the changes to one item that it gets at the very same moment, and says to try again (verified on a tenant). What the library then
    /// sends once more may get no answer either.
    /// </summary>
    [Fact]
    public async Task A_change_that_SharePoint_says_to_try_again_and_then_takes_too_long_for_has_an_Unknown_Outcome_and_the_error_says_why()
    {
        await using var sharePoint = WithAShortLimit();
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        sharePoint.Answer = _ =>
        {
            sharePoint.Takes = _ => ForEver;
            return (HttpStatusCode.InternalServerError, PnPCoreGatewayTests.TryAgain);
        };
        context.Notes.Update(new Note { Id = 1, Title = "B" }, note => note.Title, overwrite: true);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync().WaitAsync(ForEver));

        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(error.Changes).Outcome);
        Assert.Equal([Batch, Batch], sharePoint.Sent);
        Assert.Contains("a time limit ended the request after", Assert.IsType<TimeoutException>(error.InnerException).Message);
    }

    /// <summary>As PnP.Core does with a request that gets no answer at all. Nothing that a query sends changes anything.</summary>
    [Theory]
    [InlineData("_api/Web")]
    [InlineData("_api/Site")]
    [InlineData(Batch)]
    [InlineData("_api/web/lists")]
    [InlineData(Query)]
    public async Task Each_request_of_a_query_is_sent_again_when_its_answer_breaks_off(string url)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var clock = new FakeTimeProvider(DateTimeOffset.UtcNow);
        await using var first = sharePoint.CreateListContext(options => options.UseClock(clock));
        await using var second = sharePoint.CreateListContext(options => options.UseClock(clock)); // It loads the List by itself, over a connection of its own.
        var asked = 0;
        sharePoint.Arrives = asks => asks == url && ++asked % 2 == 1 ? Arrival.BreaksOff : Arrival.Whole;

        Assert.Equal("A", Assert.Single(await first.Notes.ToListAsync()).Title);
        Assert.Equal("A", Assert.Single(await second.Notes.ToListAsync()).Title);
        clock.Advance(ListContextOptions.DefaultSchemaLifetime); // The List's columns are read again.
        Assert.Equal("A", Assert.Single(await first.Notes.ToListAsync()).Title);

        Assert.True(asked > 1);
    }

    [Fact]
    public async Task A_file_that_the_application_streams_is_handed_over_before_all_of_it_has_come()
    {
        const string download = "_layouts/15/download.aspx";
        await using var sharePoint = HttpSharePoint.ForListContexts();
        sharePoint.AnswerAlone = url =>
            url.EndsWith(download, StringComparison.Ordinal) ? (HttpStatusCode.OK, "The beginning, and the end.")
            : url.Contains("getFileByServerRelativePath", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, $$"""{"UniqueId":"{{Guid.NewGuid()}}"}""")
            : null;
        sharePoint.Arrives = url => url == download ? Arrival.Stalls : Arrival.Whole;
        using var context = await sharePoint.CreatePnPContextAsync();
        var file = await context.Web.GetFileByServerRelativeUrlAsync($"{HttpSharePoint.Site.AbsolutePath}/Shared Documents/Film.mp4", f => f.UniqueId);

        await using var content = await file.GetContentAsync(streamContent: true).WaitAsync(ForEver);

        var beginning = new byte["The beginning".Length];
        await content.ReadExactlyAsync(beginning).AsTask().WaitAsync(ForEver);
        Assert.Equal("The beginning"u8, beginning);
    }

    /// <summary>Sent again, as PnP.Core does with a request whose connection is lost before the answer begins, they could be created twice.</summary>
    [Fact]
    public async Task New_items_that_the_application_adds_in_a_batch_of_its_own_are_sent_once_when_the_answer_breaks_off()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        using var context = await sharePoint.CreatePnPContextAsync();
        var notes = await context.Web.Lists.GetByTitleAsync("Notes");
        await notes.Items.AddBatchAsync(new Dictionary<string, object> { ["Title"] = "B" });
        await notes.Items.AddBatchAsync(new Dictionary<string, object> { ["Title"] = "C" });
        sharePoint.Sent.Clear();
        sharePoint.Arrives = _ => Arrival.BreaksOff;

        await Assert.ThrowsAsync<IOException>(() => context.ExecuteAsync());

        Assert.Equal([Batch], sharePoint.Sent);
        Assert.Equal(["POST", "POST"], sharePoint.Batched.Select(request => request.Method));
    }

    /// <summary>Such as a log that writes to a List in the background. .NET has it go on in the flow that it was started in, here the one that signs in for a query.</summary>
    [Fact]
    public async Task What_the_application_starts_while_the_library_sends_a_request_is_its_own_too_when_it_goes_on_after_it()
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture; // The test calls PnP.Core itself, which sends a batch to a wrong address in Thai.
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        using var context = await sharePoint.CreatePnPContextAsync();
        var notes = await context.Web.Lists.GetByTitleAsync("Notes");
        await notes.Items.AddBatchAsync(new Dictionary<string, object> { ["Title"] = "B" });
        var queried = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task? adds = null;
        sharePoint.User = () =>
        {
            adds ??= Task.Run(async () =>
            {
                await queried.Task;
                await context.ExecuteAsync();
            });
            return "app";
        };
        await using var listContext = sharePoint.CreateListContext();
        await listContext.Notes.ToListAsync();

        sharePoint.Sent.Clear();
        sharePoint.Arrives = _ => Arrival.BreaksOff;
        queried.SetResult();
        await Assert.ThrowsAsync<IOException>(() => adds!);

        Assert.Equal([Batch], sharePoint.Sent);
    }

    /// <summary>The README and the guides to querying and to signing in say so, and that a request that hangs would never end with -1.</summary>
    [Theory]
    [InlineData(null, 100)]
    [InlineData(600, 600)]
    [InlineData(-1, null)]
    public async Task The_limit_is_100_seconds_unless_the_application_sets_another_and_with_minus_1_there_is_none(int? timeout, int? seconds)
    {
        await using var services = new ServiceCollection().AddLogging()
            .AddPnPCore(options => options.HttpRequests.Timeout = timeout ?? options.HttpRequests.Timeout)
            .Services.BuildServiceProvider();

        Assert.Equal(
            seconds is { } limit ? TimeSpan.FromSeconds(limit) : Timeout.InfiniteTimeSpan,
            services.GetRequiredService<SharePointRestClient>().Client.Timeout);
    }

    /// <summary>The guide to querying says so.</summary>
    [Fact]
    public void A_request_is_tried_at_most_10_times_more_unless_the_application_sets_another_number() =>
        Assert.Equal(10, new PnPCoreOptions().HttpRequests.SharePointRest.MaxRetries);

    private static HttpSharePoint WithAShortLimit() => TimeLimitTests.WithALimitOf(TimeLimitTests.Seconds(2));

    private static async Task FailsAtTheLimitAsync(Task request)
    {
        var error = await Assert.ThrowsAsync<TimeoutException>(() => request.WaitAsync(ForEver));
        Assert.Contains($"PnP.Core's own limit is {TimeLimitTests.Seconds(2)} seconds", error.Message);
    }
}
