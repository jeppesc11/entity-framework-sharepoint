using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using PnP.Core;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What the log says of a query that went wrong, with PnP.Core over a stubbed connection. PnP.Core has SharePoint's status and the id of the request in some of its exceptions, and the
/// library has exceptions of its own around them.
/// </summary>
public sealed class QueryEndOverHttpTests
{
    private const string Id = HttpSharePoint.RequestId;

    private readonly RecordingLoggerProvider _log = new();

    [Fact]
    public async Task A_query_that_SharePoint_refuses_tells_the_status_and_the_request_id()
    {
        await using var sharePoint = WithALimitOf(seconds: 100);
        await using var context = await OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.InternalServerError, null);

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.Notes.ToListAsync());

        AssertFailed($"SharePointRestServiceException. Requests sent: 1. SharePoint answered with status 500, request id {Id}.");
    }

    /// <summary>The status of a success would only say that nothing is wrong.</summary>
    [Fact]
    public async Task A_query_that_CSOM_refuses_with_the_status_of_a_success_tells_the_request_id_alone_and_no_value_that_it_quotes()
    {
        await using var sharePoint = WithALimitOf(seconds: 100);
        await using var context = await OpenAsync(sharePoint);
        sharePoint.RefusesQueriesWith = "Cannot look for 'Secret'.";

        var error = await Assert.ThrowsAsync<CsomServiceException>(() => context.Notes.Where(n => n.Title == "Secret").ToListAsync());

        Assert.Contains("Secret", error.ToString());
        AssertFailed($"CsomServiceException. Requests sent: 1. SharePoint answered with request id {Id}.");
    }

    [Fact]
    public async Task A_query_whose_Site_cannot_be_opened_tells_what_SharePoint_answered_to_that()
    {
        await using var sharePoint = WithALimitOf(seconds: 100);
        await using var context = sharePoint.CreateListContext();
        sharePoint.Refuses = _ => (HttpStatusCode.Forbidden, null);

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.Notes.ToListAsync());

        AssertFailed($"SharePointRestServiceException. Requests sent: 0. SharePoint answered with status 403, request id {Id}.");
    }

    [Fact]
    public async Task A_query_that_runs_into_the_time_limit_has_no_answer_to_tell_of()
    {
        await using var sharePoint = WithALimitOf(TimeLimitTests.Seconds(1));
        await using var context = await OpenAsync(sharePoint);
        sharePoint.Takes = _ => TimeLimitTests.ForEver;

        await Assert.ThrowsAsync<TimeoutException>(() => context.Notes.ToListAsync());

        AssertFailed("TimeoutException. Requests sent: 1.");
    }

    /// <summary>What PnP.Core throws then is inside the library's exception.</summary>
    [Fact]
    public async Task A_query_that_SharePoint_throttles_until_it_is_given_up_tells_the_last_status()
    {
        await using var sharePoint = WithALimitOf(seconds: 100);
        await using var context = await OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.Zero);

        await Assert.ThrowsAsync<ThrottledException>(() => context.Notes.ToListAsync());

        AssertFailed("ThrottledException. Requests sent: 1. SharePoint answered with status 429.");
    }

    [Fact]
    public async Task The_time_has_the_wait_at_the_Throttle_Gate_in_it()
    {
        await using var sharePoint = WithALimitOf(seconds: 100);
        await using var context = await OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(1)) : null;

        await context.Notes.ToListAsync();

        var line = Assert.Single(Lines).Message;
        Assert.InRange(int.Parse(line.Split(" in ")[1].Split(' ')[0]), 990, 30_000);
    }

    private IEnumerable<(LogLevel Level, string Category, string Message, EventId EventId)> Lines => _log.Entries.Where(entry => entry.Category == "SharePoint.Lists.Query");

    private void AssertFailed(string how)
    {
        Assert.Equal(LogLevel.Error, Assert.Single(Lines).Level);
        Assert.Equal($"A query on List Lists/Notes failed: {how}", Assert.Single(_log.Queries));
    }

    private HttpSharePoint WithALimitOf(int seconds) =>
        TimeLimitTests.WithALimitOf(seconds, services => services.AddLogging(logging => logging.AddProvider(_log)));

    /// <summary>A List Context that has opened the Site, so that a query sends nothing but itself.</summary>
    private async Task<NotesContext> OpenAsync(HttpSharePoint sharePoint)
    {
        var context = await TimeLimitTests.OpenAsync(sharePoint);
        _log.Entries.Clear();
        return context;
    }
}
