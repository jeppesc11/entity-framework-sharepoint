using System.Net;
using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Which answers to a save count as a refusal, and which do not tell whether SharePoint carried it out, with PnP.Core over a stubbed connection. An Add that is sent again after one of
/// the latter may make a second item, so its outcome is Unknown (ADR 0005).
/// </summary>
public sealed class AnswersInDoubtTests
{
    private const string Batch = "_api/$batch";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    [Theory]
    [InlineData(HttpStatusCode.RequestTimeout, "408 Request Timeout")]
    [InlineData(HttpStatusCode.InternalServerError, "HttpResponseCode: 500")]
    [InlineData(HttpStatusCode.ServiceUnavailable, "503 Service Unavailable")]
    [InlineData(HttpStatusCode.GatewayTimeout, "504 Gateway Timeout")]
    public async Task A_batch_that_is_carried_out_and_then_answered_without_Retry_After_is_sent_once_and_its_changes_are_Unknown(HttpStatusCode status, string said)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await WithOneChangeOfEachKindAsync(sharePoint);
        var sent = 0;
        sharePoint.LosesResponse = () => ++sent == 1 ? (status, null) : null;

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeKind.Add, ChangeKind.Update, ChangeKind.Update, ChangeKind.Recycle, ChangeKind.Delete], error.Changes.Select(change => change.Kind));
        Assert.All(error.Changes, change => Assert.Equal(ChangeOutcome.Unknown, change.Outcome));
        Assert.Equal(["POST", "PATCH", "PATCH", "POST", "DELETE"], sharePoint.Batched.Select(request => request.Method));
        Assert.Contains(said, $"{error}");
    }

    /// <summary>
    /// A handler of the application's own is around PnP.Core's and the library's, and a <c>500</c> comes through to it as an answer like any other. .NET's standard one sends again four times
    /// so, but that one is taken off (<see cref="ResilienceHandlerTests"/>).
    /// </summary>
    [Theory]
    [InlineData(HttpStatusCode.InternalServerError)]
    [InlineData(HttpStatusCode.GatewayTimeout)]
    public async Task A_batch_that_a_handler_of_the_applications_own_sends_again_is_sent_once_and_its_changes_are_Unknown(HttpStatusCode status)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(
            services => services.ConfigureHttpClientDefaults(http => http.AddHttpMessageHandler(() => new SendsAgain()))));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var sent = 0;
        sharePoint.LosesResponse = () => ++sent == 1 ? (status, null) : null;
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(error.Changes).Outcome);
        Assert.Equal([Batch], sharePoint.Sent);
    }

    /// <summary>What came of each change is read from the first line of each answer, and an item's text may look like one. A line break in it is escaped.</summary>
    [Theory]
    [InlineData("HTTP/1.1 200 OK")]
    [InlineData("A\r\nHTTP/1.1 200 OK")]
    public async Task A_title_that_looks_like_an_answer_is_not_taken_for_that_of_a_change_that_was_never_answered(string title)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await WithOneChangeOfEachKindAsync(sharePoint);
        sharePoint.Answer = request => request.Method == "POST"
            ? (HttpStatusCode.Created, $$"""{"odata.etag":"\"1\"","Id":5,"Title":{{JsonSerializer.Serialize(title)}}}""")
            : (HttpStatusCode.NoContent, "");
        sharePoint.AnswersAtMost = 2;

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([.. Enumerable.Repeat(ChangeOutcome.Succeeded, 2), .. Enumerable.Repeat(ChangeOutcome.Unknown, 3)], error.Changes.Select(change => change.Outcome));
    }

    /// <summary>The first answer says that nothing was done. That is not true of what is sent after it.</summary>
    [Fact]
    public async Task A_batch_that_is_refused_first_and_answered_with_a_503_without_Retry_After_when_it_is_sent_again_is_Unknown_and_not_sent_a_third_time()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, null) : null;
        sharePoint.LosesResponse = () => (HttpStatusCode.ServiceUnavailable, null);
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(error.Changes).Outcome);
        Assert.Equal([Batch, Batch], sharePoint.Sent);
    }

    /// <summary>SharePoint throttles the application then, and has done nothing. PnP.Core waits for a time of its own after a 429 that does not say how long.</summary>
    [Theory]
    [InlineData(HttpStatusCode.TooManyRequests, null)]
    [InlineData(HttpStatusCode.TooManyRequests, 0)]
    [InlineData(HttpStatusCode.ServiceUnavailable, 0)]
    public async Task A_batch_that_SharePoint_refuses_is_sent_again_and_saved(HttpStatusCode refusal, int? seconds)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (refusal, seconds is { } wait ? TimeSpan.FromSeconds(wait) : null) : null;
        context.Notes.AddRange([new Note { Title = "B" }, new Note { Title = "C" }]);

        Assert.Equal(2, await context.SaveChangesAsync());

        Assert.Equal([Batch, Batch], sharePoint.Sent);
    }

    [Theory]
    [InlineData(HttpStatusCode.RequestTimeout, true)]
    [InlineData(HttpStatusCode.RequestTimeout, false)]
    [InlineData(HttpStatusCode.GatewayTimeout, true)]
    [InlineData(HttpStatusCode.GatewayTimeout, false)]
    public async Task Of_two_Adds_in_a_batch_the_one_answered_with_408_or_504_is_Unknown_and_the_next_save_sends_nothing(HttpStatusCode status, bool givesAReason)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var made = sharePoint.Answer;
        sharePoint.Answer = request => request.Body.Contains("Slow", StringComparison.Ordinal) ? (status, givesAReason ? HttpSharePoint.Error("-1", "Too slow.") : "") : made(request);
        Note slow = new() { Title = "Slow" }, other = new() { Title = "Other" };
        context.Notes.AddRange([slow, other]);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.Unknown, ChangeOutcome.Succeeded], error.Changes.Select(change => change.Outcome));
        Assert.Equal((0, 2), (slow.Id, other.Id));
        Assert.Contains($"{(int)status}", error.InnerException!.Message);
        Assert.Contains("1 Pending Changes have an Unknown Outcome", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
        Assert.Equal([Batch], sharePoint.Sent);
    }

    /// <summary>
    /// An Add would make a second item, and a recycle would fail for an item that is gone. The others can do no harm if they are sent again. SharePoint gives a 500 for ordinary refusals too.
    /// </summary>
    [Theory]
    [InlineData(HttpStatusCode.RequestTimeout, ChangeOutcome.Unknown)]
    [InlineData(HttpStatusCode.GatewayTimeout, ChangeOutcome.Unknown)]
    [InlineData(HttpStatusCode.TooManyRequests, ChangeOutcome.Failed)]
    [InlineData(HttpStatusCode.InternalServerError, ChangeOutcome.Failed)]
    [InlineData(HttpStatusCode.ServiceUnavailable, ChangeOutcome.Failed)]
    public async Task A_change_answered_with_408_or_504_is_Unknown_if_it_is_an_Add_or_a_Recycle_and_any_other_answer_is_a_refusal(HttpStatusCode status, ChangeOutcome ofBoth)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await WithOneChangeOfEachKindAsync(sharePoint);
        sharePoint.Answer = _ => (status, "");

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ofBoth, ChangeOutcome.Failed, ChangeOutcome.Failed, ofBoth, ChangeOutcome.Failed], error.Changes.Select(change => change.Outcome));
        Assert.All(error.Changes, change => Assert.Equal(change.Outcome == ChangeOutcome.Failed ? (int)status : null, change.Error?.StatusCode));
    }

    /// <summary>The guide to saving says so: a web application, whose requests have a List Context each, saves as before.</summary>
    [Fact]
    public async Task A_change_with_an_Unknown_Outcome_stops_the_saves_of_its_own_List_Context_and_of_no_other()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(100);
        await using var one = await TimeLimitTests.OpenAsync(sharePoint);
        await using var other = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.RefusesBatches = HttpStatusCode.GatewayTimeout;
        one.Notes.Add(new Note { Title = "Lost" });
        var lost = await Assert.ThrowsAsync<SaveChangesException>(() => one.SaveChangesAsync());
        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(lost.Changes).Outcome);
        sharePoint.RefusesBatches = null;
        sharePoint.Answer = _ => (HttpStatusCode.Created, """{"Id":5,"owshiddenversion":1}""");

        other.Notes.Add(new Note { Title = "Of another" });
        Assert.Equal(1, await other.SaveChangesAsync());
        one.Notes.Add(new Note { Title = "Later" });
        await Assert.ThrowsAsync<InvalidOperationException>(() => one.SaveChangesAsync());
    }

    /// <summary>The guide to saving says so. SharePoint refuses the version that is sent again, since the item has moved on from it.</summary>
    [Fact]
    public async Task An_Update_that_was_made_though_it_was_answered_with_504_is_a_Version_Conflict_when_the_next_save_sends_it_again()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":1,"Title":"A","owshiddenversion":3}""";
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        context.Notes.Update(Assert.Single(await context.Notes.ToListAsync()), note => note.Title);
        var version = 3; // The one that the item has in SharePoint.
        sharePoint.Answer = request =>
        {
            if (Assert.Single(request.IfMatch) != $"\"{version}\"")
            {
                return (HttpStatusCode.PreconditionFailed, HttpSharePoint.Error("-1, Microsoft.SharePoint.Client.ClientServiceException", "The versions do not match."));
            }

            version++;
            return (HttpStatusCode.GatewayTimeout, "");
        };

        var first = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        var second = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal((ChangeOutcome.Failed, false), Assert.Single(first.Changes.Select(change => (change.Outcome, change.IsVersionConflict))));
        Assert.Equal((ChangeOutcome.Failed, true), Assert.Single(second.Changes.Select(change => (change.Outcome, change.IsVersionConflict))));
    }

    /// <summary>To ask twice changes nothing.</summary>
    [Theory]
    [InlineData(null)]
    [InlineData(0)]
    public async Task A_query_that_is_answered_with_503_is_sent_again_with_Retry_After_or_without(int? seconds)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.ServiceUnavailable, seconds is { } wait ? TimeSpan.FromSeconds(wait) : null) : null;

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);

        Assert.Equal([Query, Query], sharePoint.Sent);
    }

    /// <summary>A List Context with an Add, an Update, an Update that overwrites, a Recycle and a permanent delete registered, in this order.</summary>
    internal static async Task<NotesContext> WithOneChangeOfEachKindAsync(HttpSharePoint sharePoint)
    {
        sharePoint.Items = string.Join(",", Enumerable.Range(1, 4).Select(id => $$"""{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":{{id}},"Title":"A","owshiddenversion":3}"""));
        var context = sharePoint.CreateListContext();
        var notes = await context.Notes.ToListAsync();
        context.Notes.Add(new Note { Title = "New" });
        context.Notes.Update(notes[0], note => note.Title);
        context.Notes.Update(notes[1], note => note.Title, overwrite: true);
        context.Notes.Remove(notes[2]);
        context.Notes.Remove(notes[3], permanently: true);
        sharePoint.Batched.Clear();
        return context;
    }

    /// <summary>Sends a request again, up to three times, whatever it failed with.</summary>
    private sealed class SendsAgain : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            for (var left = 3; ; left--)
            {
                try
                {
                    var response = await base.SendAsync(request, cancellationToken);
                    if (response.IsSuccessStatusCode || left == 0)
                    {
                        return response;
                    }
                }
                catch (Exception) when (left > 0)
                {
                    // Sent again.
                }
            }
        }
    }
}
