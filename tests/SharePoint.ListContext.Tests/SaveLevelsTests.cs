using System.Net;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What an application that logs no Debug learns of a save: a line with how it ended, and each change that did not succeed, by its item. No line has a value: every one here is secret, and so
/// is what SharePoint and the exceptions say.
/// </summary>
public sealed partial class SaveLevelsTests : IAsyncDisposable
{
    private const string Id = HttpSharePoint.RequestId;
    private const string To = $"to Site {Notes.CustomerSiteUrl}";

    private readonly RecordingLoggerProvider _log = new();
    private readonly ILoggerFactory _loggerFactory;
    private readonly FakeSharePointGateway _gateway;
    private readonly FakeSharePointGateway.FakeList _list;
    private readonly NotesContext _context;

    public SaveLevelsTests()
    {
        _loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(_log).SetMinimumLevel(LogLevel.Debug));
        (_gateway, _list) = Notes.Fake();
        _context = Notes.Context(_gateway, _loggerFactory);
    }

    public async ValueTask DisposeAsync()
    {
        Assert.All(_log.Entries, entry => Assert.DoesNotContain("Secret", entry.Message));
        await _context.DisposeAsync();
        _loggerFactory.Dispose();
    }

    [Fact]
    public async Task A_save_that_succeeds_writes_one_line_at_Information_level()
    {
        await RegisterAsync();

        await _context.SaveChangesAsync();

        Assert.Equal([(LogLevel.Information, Ended("ended", succeeded: 3))], Written());
    }

    [Fact]
    public async Task A_batch_whose_connection_is_lost_is_an_Error_with_each_of_its_changes()
    {
        await RegisterAsync();
        _gateway.OnWriteBatch = _ => throw new HttpRequestException("Secret");

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync());

        Assert.Equal(
            [
                (LogLevel.Error, Lines(
                    $"3 of 3 changes in write batch 1 of 1 {To} have an Unknown Outcome, since no answer tells whether SharePoint carried them out. They are not sent again:",
                    "Add of Note to List Lists/Notes: Unknown, HttpRequestException",
                    "Update of Note item 5 to List Lists/Notes: Unknown, HttpRequestException",
                    "Recycle of Note item 6 to List Lists/Notes: Unknown, HttpRequestException")),
                (LogLevel.Information, Ended("ended", unknown: 3)),
            ],
            Written());
    }

    [Fact]
    public async Task If_only_some_changes_of_a_batch_have_no_answer_the_Error_names_only_those_and_those_that_were_refused_are_a_Warning()
    {
        await RegisterAsync();
        _context.Notes.AddRange([new Note { Title = "Secret" }, new Note { Title = "Secret" }, new Note { Title = "Secret" }]);
        _gateway.AnswerWith = responses =>
        [
            new WriteResponse.TimedOut(new SharePointError(504, null, "Secret") { RequestId = Id }),
            new WriteResponse.Lost(new TimeoutException("Secret")),
            new WriteResponse.Failed(new SharePointError(500, "-1, Microsoft.SharePoint.SPException", "Secret") { RequestId = Id }),
            responses[3],
            new WriteResponse.Unidentified(new SharePointAnswer(201, null, Id)),
        ];

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync());

        Assert.Equal(
            [
                (LogLevel.Error, Lines(
                    $"4 of 6 changes in write batch 1 of 1 {To} have an Unknown Outcome, since no answer tells whether SharePoint carried them out. They are not sent again:",
                    $"Add of Note to List Lists/Notes: Unknown, 504, request id {Id}",
                    "Update of Note item 5 to List Lists/Notes: Unknown, TimeoutException",
                    $"Add of Note to List Lists/Notes: Unknown, no id in the response, 201, request id {Id}",
                    "Add of Note to List Lists/Notes: Unknown, no response")),
                (LogLevel.Warning, Lines(
                    $"SharePoint refused 1 of 6 changes in write batch 1 of 1 {To}:",
                    $"Recycle of Note item 6 to List Lists/Notes: Failed, 500 -1, Microsoft.SharePoint.SPException, request id {Id}")),
                (LogLevel.Information, Ended("ended", succeeded: 1, failed: 1, unknown: 4)),
            ],
            Written());
    }

    /// <summary>An application has to expect one, so it is only counted.</summary>
    [Fact]
    public async Task A_Version_Conflict_is_no_Warning()
    {
        await RegisterAsync();
        _list.RefusesChange = _ => new SharePointError(412, null, "Secret");
        _list.RefusesAdd = _ => new SharePointError(403, null, "Secret");

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync());

        Assert.Equal(
            [
                (LogLevel.Warning, Lines($"SharePoint refused 1 of 3 changes in write batch 1 of 1 {To}:", "Add of Note to List Lists/Notes: Failed, 403")),
                (LogLevel.Information, Ended("ended", succeeded: 1, failed: 2, conflicts: 1)),
            ],
            Written());
    }

    /// <summary>No item was read for it, so nobody was faster, and an application that only looks for Version Conflicts would not hear of it.</summary>
    [Fact]
    public async Task An_Add_that_is_refused_with_a_Save_Conflict_is_a_Warning()
    {
        await RegisterAsync();
        var conflict = new SharePointError(409, "-2130575305, Microsoft.SharePoint.SPException", "Secret");
        (_list.RefusesAdd, _list.RefusesChange) = (_ => conflict, _ => conflict);

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync());

        Assert.Equal(
            [
                (LogLevel.Warning, Lines(
                    $"SharePoint refused 1 of 3 changes in write batch 1 of 1 {To}:",
                    "Add of Note to List Lists/Notes: Failed, 409 -2130575305, Microsoft.SharePoint.SPException")),
                (LogLevel.Information, Ended("ended", succeeded: 1, failed: 2, conflicts: 1)),
            ],
            Written());
    }

    [Fact]
    public async Task Changes_that_SharePoint_refuses_since_it_throttles_are_a_Warning()
    {
        _context.Notes.Add(new Note { Title = "Secret" });
        _gateway.AnswerWith = _ => [new WriteResponse.Throttled(new SharePointError(429, null, "Secret") { RequestId = Id }, new InvalidOperationException("Secret"))];

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync());

        Assert.Equal(
            (LogLevel.Warning, Lines($"SharePoint refused 1 of 1 changes in write batch 1 of 1 {To}:", $"Add of Note to List Lists/Notes: Failed, 429, request id {Id}")),
            Written()[0]);
    }

    [Fact]
    public async Task The_changes_of_a_batch_that_never_left_and_of_those_after_it_are_a_Warning_each()
    {
        _context.Notes.AddRange(Enumerable.Range(1, 101).Select(_ => new Note { Title = "Secret" }));
        _gateway.OnWriteBatch = _ => throw new WriteBatchNotSentException(new InvalidOperationException("Secret"));

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync());

        var written = Written();
        Assert.Equal([LogLevel.Warning, LogLevel.Warning, LogLevel.Information], written.Select(line => line.Level));
        Assert.StartsWith($"100 changes were not sent {To}, since write batch 1 of 2 never left (InvalidOperationException):", written[0].Message, StringComparison.Ordinal);
        Assert.Equal(100, written[0].Message.Split(Environment.NewLine).Count(line => line == "Add of Note to List Lists/Notes: NotSent"));
        Assert.Equal(
            Lines($"1 changes were not sent {To}, since write batch 1 of 2 stopped the Site's save (InvalidOperationException):", "Add of Note to List Lists/Notes: NotSent"),
            written[1].Message);
        Assert.Equal(Ended("ended", notSent: 101), written[2].Message);
    }

    [Fact]
    public async Task If_a_Site_cannot_be_opened_the_changes_are_a_Warning_with_what_SharePoint_answered()
    {
        _context.Notes.Add(new Note { Title = "Secret" });
        _context.Notes.Remove(new Note { Id = 7 });
        _gateway.RefusesToOpen = _ => new PnP.Core.SharePointRestServiceException(PnP.Core.ErrorType.SharePointRestServiceError, 403, "Secret", new() { ["SPRequestGuid"] = Id });

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync());

        Assert.Equal(
            [
                (LogLevel.Warning, Lines(
                    $"2 changes were not sent to any Site, since one could not be asked for what the save needs (SharePointRestServiceException, 403, request id {Id}):",
                    "Add of Note to List Lists/Notes: NotSent",
                    "Recycle of Note item 7 to List Lists/Notes: NotSent")),
                (LogLevel.Information, Ended("ended", notSent: 2)),
            ],
            Written());
    }

    [Fact]
    public async Task A_save_that_is_cancelled_before_it_begins_writes_only_its_line()
    {
        _context.Notes.Add(new Note { Title = "Secret" });

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => _context.SaveChangesAsync(new CancellationToken(canceled: true)));

        Assert.Equal([(LogLevel.Information, Ended("was cancelled", notSent: 1))], Written());
    }

    [Fact]
    public async Task A_save_that_is_cancelled_half_way_warns_of_what_SharePoint_refused_and_not_of_what_was_not_sent()
    {
        _context.Notes.AddRange(Enumerable.Range(1, 101).Select(_ => new Note { Title = "Secret" }));
        using var cancellation = new CancellationTokenSource();
        var asked = 0;
        _list.RefusesAdd = _ => ++asked == 1 ? new SharePointError(400, null, "Secret") : null;
        _gateway.OnWriteBatch = _ => cancellation.Cancel();

        await Assert.ThrowsAsync<SaveChangesException>(() => _context.SaveChangesAsync(cancellation.Token));

        Assert.Equal(
            [
                (LogLevel.Warning, Lines($"SharePoint refused 1 of 100 changes in write batch 1 of 2 {To}:", "Add of Note to List Lists/Notes: Failed, 400")),
                (LogLevel.Information, Ended("was cancelled", succeeded: 99, failed: 1, notSent: 1)),
            ],
            Written());
    }

    /// <summary>The exception says why, and names what is wrong.</summary>
    [Fact]
    public async Task A_save_that_the_library_refuses_writes_no_line()
    {
        _context.Notes.Add(new Note { Id = 5, Title = "Secret" });

        await Assert.ThrowsAsync<InvalidChangeException>(() => _context.SaveChangesAsync());

        Assert.Empty(Written());
    }

    [Theory]
    [InlineData(HttpStatusCode.GatewayTimeout, "WriteOutcomeUnknownException, 504")]
    [InlineData(HttpStatusCode.InternalServerError, "SharePointRestServiceException, 500 -1, Microsoft.SharePoint.Client.InvalidClientQueryException")]
    public async Task The_Error_of_a_batch_answered_as_a_whole_with_what_does_not_tell_has_the_answer(HttpStatusCode status, string answer)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint, options => options.UseLoggerFactory(_loggerFactory));
        sharePoint.RefusesBatches = status;
        context.Notes.Add(new Note { Title = "Secret" });

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.EndsWith($"Add of Note to List Lists/Notes: Unknown, {answer}, request id {Id}", Written()[0].Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true, "WriteOutcomeUnknownException, 200")]
    [InlineData(false, "HttpRequestException")]
    public async Task The_Error_of_a_batch_whose_answer_is_not_whole_has_the_id_of_the_request(bool isComplete, string reason)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint, options => options.UseLoggerFactory(_loggerFactory));
        sharePoint.LeavesOut = request => isComplete && request.Body.Contains("Secret 2", StringComparison.Ordinal);
        sharePoint.Arrives = _ => isComplete ? Arrival.Whole : Arrival.BreaksOff;
        context.Notes.AddRange([new Note { Title = "Secret 1" }, new Note { Title = "Secret 2" }]);

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.EndsWith($"Add of Note to List Lists/Notes: Unknown, {reason}, request id {Id}", Written()[0].Message, StringComparison.Ordinal);
    }

    /// <summary>The id is that of the request that was lost, which has none. That of the refusal before it would have Microsoft's support look at another.</summary>
    [Fact]
    public async Task The_Error_of_a_batch_that_is_refused_first_and_then_lost_does_not_have_the_id_of_the_refusal()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint, options => options.UseLoggerFactory(_loggerFactory));
        var asked = 0;
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, null);
        sharePoint.AnswersAfter = _ => ++asked == 1 ? Task.CompletedTask : Task.FromException(new HttpRequestException("Secret"));
        context.Notes.Add(new Note { Title = "Secret" });

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(2, asked);
        Assert.EndsWith("Add of Note to List Lists/Notes: Unknown, HttpRequestException", Written()[0].Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task The_Error_of_changes_that_a_response_breaks_off_before_has_the_id_of_the_request()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint, options => options.UseLoggerFactory(_loggerFactory));
        sharePoint.AnswersAtMost = 1;
        context.Notes.AddRange([new Note { Title = "Secret 1" }, new Note { Title = "Secret 2" }]);

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.EndsWith(
            Lines(
                $"Add of Note to List Lists/Notes: Unknown, no id in the response, 201, request id {Id}",
                $"Add of Note to List Lists/Notes: Unknown, WriteOutcomeUnknownException, 200, request id {Id}"),
            Written()[0].Message,
            StringComparison.Ordinal);
    }

    /// <summary>An Add, an Update of note 5 and a Remove of note 6.</summary>
    private async Task RegisterAsync()
    {
        _list.Row(5, ("Title", "Secret"), ("owshiddenversion", 1)).Row(6, ("Title", "Secret"), ("owshiddenversion", 1));
        var notes = await _context.Notes.ToListAsync();
        _context.Notes.Add(new Note { Title = "Secret" });
        _context.Notes.Update(notes[0], note => note.Title);
        _context.Notes.Remove(notes[1]);
    }

    private List<(LogLevel Level, string Message)> Written() =>
        [.. _log.Entries.Where(entry => entry is { Category: "SharePoint.Lists.Save", Level: not LogLevel.Debug }).Select(entry => (entry.Level, Time().Replace(entry.Message, "")))];

    private static string Ended(string how, int succeeded = 0, int failed = 0, int conflicts = 0, int notSent = 0, int unknown = 0) =>
        $"A save of List Context NotesContext {how}. Succeeded: {succeeded}. Failed: {failed}, of which Version Conflicts: {conflicts}. NotSent: {notSent}. Unknown: {unknown}.";

    private static string Lines(params string[] lines) => string.Join(Environment.NewLine, lines);

    [GeneratedRegex(@" after \d+ ms")]
    private static partial Regex Time();
}
