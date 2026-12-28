using System.Diagnostics;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Time.Testing;
using PnP.Core;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>What the log says of how a query went, once it has ended: the level, and what there is to know of it. What SharePoint joined is in <see cref="QueryLoggingTests"/>.</summary>
public sealed class QueryEndLoggingTests
{
    private const string RequestId = HttpSharePoint.RequestId;
    private const string Notes = "on List Lists/Notes on Site https://contoso.sharepoint.com/sites/customer-1";

    private readonly FakeTimeProvider _clock = new();
    private readonly RecordingLoggerProvider _log = new();
    private readonly FakeSharePointGateway _gateway;
    private readonly FakeSharePointGateway.FakeList _list;

    /// <summary>SharePoint has two notes, and takes 84 ms to answer a query.</summary>
    public QueryEndLoggingTests()
    {
        (_gateway, _list) = Tests.Notes.Fake();
        _list.Row(1, ("Title", "A"), ("Amount", 1d)).Row(2, ("Title", "B"), ("Amount", 2d));
        _gateway.OnCamlQuery = _ => _clock.Advance(TimeSpan.FromMilliseconds(84));
    }

    [Fact]
    public async Task A_query_that_ran_tells_its_List_and_Site_how_long_it_took_and_how_many_requests_and_items()
    {
        await using var context = Context();

        await context.Notes.ToListAsync();

        AssertLogged(LogLevel.Information, 8, $"Ran a query {Notes} in 84 ms. Requests sent: 1. Items: 2.");
    }

    [Fact]
    public async Task A_query_that_finds_nothing_ran_as_well_as_any_other()
    {
        _list.Rows.Clear();
        await using var context = Context();

        await context.Notes.ToListAsync();

        AssertLogged(LogLevel.Information, 8, $"Ran a query {Notes} in 84 ms. Requests sent: 1. Items: 0.");
    }

    /// <summary>SharePoint has answered it. That there has to be an item is asked by the caller, who gets an exception.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task FirstAsync_ran_too_whether_it_finds_an_item_or_throws_since_there_is_none(bool isThere)
    {
        if (!isThere)
        {
            _list.Rows.Clear();
        }

        await using var context = Context();

        Assert.Equal(isThere ? null : typeof(InvalidOperationException), (await Record.ExceptionAsync(() => context.Notes.FirstAsync()))?.GetType());

        AssertLogged(LogLevel.Information, 8, $"Ran a query {Notes} in 84 ms. Requests sent: 1. Items: {(isThere ? 1 : 0)}.");
    }

    [Fact]
    public async Task A_query_on_two_Sites_names_the_List_and_Site_it_starts_from_and_counts_what_it_took_on_both()
    {
        var (gateway, engagements, clients, _) = Engagements.Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-1"), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("Revenue", null));
        gateway.OnCamlQuery = _gateway.OnCamlQuery;
        await using var context = Engagements.Context(gateway, Options());

        await context.Engagements.Include(e => e.Client).ToListAsync();

        AssertLogged(
            LogLevel.Information,
            8,
            $"Ran a query on List Lists/Engagements on Site {Engagements.CustomerSiteUrl} in 168 ms. Requests sent: 2. Items: 1. " +
            "Fetched separately: Client (SharePoint joins only across lookups).");
    }

    [Fact]
    public async Task The_time_is_what_the_caller_waits_so_also_for_the_Site_to_open()
    {
        var opens = new TaskCompletionSource();
        _gateway.OpensAfter = opens.Task;
        await using var context = Context();

        var query = context.Notes.ToListAsync();
        _clock.Advance(TimeSpan.FromSeconds(2));
        opens.SetResult();
        await query;

        AssertLogged(LogLevel.Information, 8, $"Ran a query {Notes} in 2084 ms. Requests sent: 1. Items: 2.");
    }

    [Fact]
    public async Task What_the_caller_does_between_two_items_takes_no_time_of_the_querys()
    {
        _list.PageSize = 1;
        await using var context = Context();

        await foreach (var _ in context.Notes.AsAsyncEnumerable())
        {
            _clock.Advance(TimeSpan.FromMinutes(1));
        }

        AssertLogged(LogLevel.Information, 8, $"Ran a query {Notes} in 168 ms. Requests sent: 2. Items: 2.");
    }

    /// <summary>SharePoint answers in parts, and finds nothing in the first of them, as on a large List without an index.</summary>
    [Theory]
    [InlineData(20)]
    [InlineData(3, 3)]
    [InlineData(1, 1)]
    public async Task As_many_requests_as_the_limit_give_no_warning_and_one_more_does_with_a_link_to_the_guide(int most, int? limit = null)
    {
        await using var context = Context(options => _ = limit is { } set ? options.WarnOfMoreRequestsThan(set) : options);

        _list.EmptyPagesFirst = most - 1;
        await context.Notes.ToListAsync();

        AssertLogged(LogLevel.Information, 8, $"Ran a query {Notes} in {most * 84} ms. Requests sent: {most}. Items: 2.");

        _log.Entries.Clear();
        _list.EmptyPagesFirst = most;
        await context.Notes.ToListAsync();

        AssertLogged(
            LogLevel.Warning,
            10,
            $"Ran a query {Notes} in {(most + 1) * 84} ms. Requests sent: {most + 1}. Items: 2. " +
            "An index may be missing: https://github.com/jeppesc11/entity-framework-sharepoint/blob/main/docs/querying.md#large-lists");
    }

    [Fact]
    public void A_limit_below_0_is_refused() =>
        Assert.Throws<ArgumentOutOfRangeException>(() => new ListContextOptions().WarnOfMoreRequestsThan(-1));

    /// <summary>What SharePoint says may quote a value that the query filters on, and so the text of the exception does.</summary>
    [Fact]
    public async Task A_query_that_SharePoint_refuses_is_an_error_with_the_type_of_the_exception_SharePoints_status_and_request_id_and_no_value()
    {
        var refusal = new SharePointRestServiceException(
            ErrorType.SharePointRestServiceError,
            500,
            HttpSharePoint.Error("-1, Microsoft.SharePoint.SPException", "Cannot look for 'Secret'."),
            new() { ["SPRequestGuid"] = RequestId });
        _list.RefusesQuery = _ => refusal;
        await using var context = Context();

        var error = await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.Notes.Where(n => n.Title == "Secret").ToListAsync());

        Assert.Contains("Secret", error.ToString());
        AssertLogged(
            LogLevel.Error,
            11,
            $"A query {Notes} failed after 84 ms: SharePointRestServiceException. Requests sent: 1. SharePoint answered with status 500, request id {RequestId}.");
    }

    /// <summary>An application that runs for longer knows the columns of the List by then, and needs the Site only for the query itself.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_query_whose_Site_cannot_be_opened_is_an_error_that_sent_no_request(bool areColumnsKnown)
    {
        if (areColumnsKnown)
        {
            await using var other = Context();
            await other.Notes.ToListAsync();
            _log.Entries.Clear();
        }

        await using var context = Context();
        _gateway.FailNextConnect = true;

        await Assert.ThrowsAsync<HttpRequestException>(() => context.Notes.ToListAsync());

        AssertLogged(LogLevel.Error, 11, $"A query {Notes} failed after 0 ms: HttpRequestException. Requests sent: 0.");
    }

    /// <summary>One of the two is planned by the columns of the List on the other Site, and the other only finds out as it runs.</summary>
    [Theory]
    [InlineData(nameof(Engagement.Ledger))]
    [InlineData(nameof(Engagement.Client))]
    public async Task A_query_on_two_Sites_of_which_the_other_cannot_be_opened_is_an_error_too(string included)
    {
        var gateway = Engagements.Fake().Gateway;
        gateway.RefusesToOpen = site => site == new Uri(Engagements.HubUrl)
            ? new SharePointRestServiceException(ErrorType.SharePointRestServiceError, 403, "", new() { ["SPRequestGuid"] = RequestId })
            : null;
        await using var context = Engagements.Context(gateway, Options());
        IListQueryable<Engagement> query = included == nameof(Engagement.Ledger) ? context.Engagements.Include(e => e.Ledger) : context.Engagements.Include(e => e.Client);

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => query.ToListAsync());

        AssertLogged(
            LogLevel.Error,
            11,
            $"A query on List Lists/Engagements on Site {Engagements.CustomerSiteUrl} failed after 0 ms: SharePointRestServiceException. Requests sent: 0. " +
            $"SharePoint answered with status 403, request id {RequestId}.");
    }

    /// <summary>What a <c>Select</c> does with an item is part of the query.</summary>
    [Fact]
    public async Task A_query_whose_Select_throws_has_failed()
    {
        await using var context = Context();

        await Assert.ThrowsAsync<FormatException>(() => context.Notes.Select(n => int.Parse(n.Title!)).ToListAsync());

        AssertLogged(LogLevel.Error, 11, $"A query {Notes} failed after 84 ms: FormatException. Requests sent: 1.");
    }

    /// <summary>What signs in may give up by itself, for one. .NET throws the same then as for a caller that cancels.</summary>
    [Fact]
    public async Task A_query_that_ends_with_a_cancellation_that_its_caller_has_not_asked_for_has_failed()
    {
        using var cancellation = new CancellationTokenSource();
        _gateway.RefusesToOpen = _ => new TaskCanceledException("Signing in took too long.");
        await using var context = Context();

        await Assert.ThrowsAsync<TaskCanceledException>(() => context.Notes.ToListAsync(cancellation.Token));

        AssertLogged(LogLevel.Error, 11, $"A query {Notes} failed after 0 ms: TaskCanceledException. Requests sent: 0.");
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 1)]
    public async Task A_query_that_its_caller_cancels_before_it_is_sent_or_while_SharePoint_works_on_it_tells_that(bool isSent, int requests)
    {
        var answer = new TaskCompletionSource();
        _gateway.AnswersQueriesAfter = answer.Task;
        using var cancellation = new CancellationTokenSource();
        await using var context = Context();
        if (!isSent)
        {
            await cancellation.CancelAsync();
        }

        var query = context.Notes.ToListAsync(cancellation.Token);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => query);
        answer.SetResult();

        AssertLogged(LogLevel.Information, 12, $"A query {Notes} was cancelled after 0 ms. Requests sent: {requests}. Items until then: 0.");
    }

    [Fact]
    public async Task A_query_that_its_caller_cancels_between_two_items_tells_that_and_the_items_until_then()
    {
        _list.PageSize = 1;
        using var cancellation = new CancellationTokenSource();
        await using var context = Context();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        {
            await foreach (var _ in context.Notes.AsAsyncEnumerable().WithCancellation(cancellation.Token))
            {
                await cancellation.CancelAsync();
            }
        });

        AssertLogged(LogLevel.Information, 12, $"A query {Notes} was cancelled after 84 ms. Requests sent: 1. Items until then: 1.");
    }

    /// <summary>What the caller does with an item may also throw. Then the caller has left the query, which has not failed.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_query_whose_caller_wants_no_more_items_tells_that_it_was_left_and_the_items_until_then(bool throws)
    {
        _list.PageSize = 1;
        _list.Row(3, ("Title", "C"), ("Amount", 3d));
        await using var context = Context();

        Assert.Equal(throws ? typeof(FormatException) : null, (await Record.ExceptionAsync(TakeTwoAsync))?.GetType());

        AssertLogged(LogLevel.Information, 13, $"A query {Notes} was left half-way after 168 ms. Requests sent: 2. Items until then: 2.");

        async Task TakeTwoAsync()
        {
            await foreach (var note in context.Notes.AsAsyncEnumerable())
            {
                _clock.Advance(TimeSpan.FromMinutes(1));
                if (note.Id < 2)
                {
                    continue;
                }

                if (throws)
                {
                    throw new FormatException();
                }

                break;
            }
        }
    }

    /// <summary>
    /// The model alone tells that the first cannot be. The second is refused when it is planned, and the third once it runs, by what the columns of the List are. None of them
    /// has asked SharePoint for an item, and the exception says what to write instead. A trace has those that had begun, since an activity that began has to end.
    /// </summary>
    [Theory]
    [InlineData("a method that CAML does not have", false)]
    [InlineData("an Or that takes a Reverse Walk", true)]
    [InlineData("an order by lines of text", true)]
    public async Task A_query_that_cannot_be_translated_logs_nothing_at_any_level_since_it_never_ran(string what, bool isTraced)
    {
        using var trace = new RecordedTrace();
        _list.Columns[0] = new("Title", FieldType.Note);
        await using var notes = Context(least: LogLevel.Debug);
        await using var engagements = Engagements.Context(Engagements.Fake().Gateway, Options(LogLevel.Debug));
        Func<Task> run = what switch
        {
            "a method that CAML does not have" => () => notes.Notes.Where(n => n.Title!.GetHashCode() == 1).ToListAsync(),
            "an Or that takes a Reverse Walk" => () => engagements.Engagements.Where(e => e.Title == "E1" || e.Client!.Title == "Contoso").ToListAsync(),
            _ => () => notes.Notes.OrderBy(n => n.Title).ToListAsync(),
        };

        await Assert.ThrowsAsync<NotSupportedException>(run);

        Assert.Empty(_log.Entries);
        Assert.Equal(isTraced ? [ActivityStatusCode.Error] : [], trace.Ended.Select(query => query.Status));
    }

    /// <summary>It works until the day that it finds more than SharePoint orders in one request. So whoever looks for what went wrong that night finds it.</summary>
    [Fact]
    public async Task A_query_that_is_refused_for_what_it_has_found_is_an_error_since_a_request_was_sent()
    {
        using var trace = new RecordedTrace();
        var (gateway, _, clients, _) = Engagements.Fake();
        for (var id = 1; id <= 1501; id++)
        {
            clients.Row(id, ("Title", "Contoso"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        await using var context = Engagements.Context(gateway, Options());

        await Assert.ThrowsAsync<NotSupportedException>(() => context.Engagements.Where(e => e.Client!.Title == "Contoso").OrderBy(e => e.Title).ToListAsync());

        var (level, _, line, _) = Assert.Single(_log.Entries);
        Assert.Equal(LogLevel.Error, level);
        Assert.Contains(" on List Lists/Engagements ", line, StringComparison.Ordinal);
        Assert.EndsWith(": NotSupportedException. Requests sent: 1.", line, StringComparison.Ordinal);
        Assert.Equal(ActivityStatusCode.Error, Assert.Single(trace.Ended).Status);
    }

    /// <summary>.NET throws it for a proxy with an address that is neither http nor socks, and what signs in may throw it too.</summary>
    [Fact]
    public async Task A_query_whose_Site_does_not_open_for_something_that_is_not_supported_has_failed()
    {
        _gateway.RefusesToOpen = _ => new NotSupportedException("The proxy must have the scheme http.");
        await using var context = Context();

        await Assert.ThrowsAsync<NotSupportedException>(() => context.Notes.ToListAsync());

        AssertLogged(LogLevel.Error, 11, $"A query {Notes} failed after 0 ms: NotSupportedException. Requests sent: 0.");
    }

    /// <summary>Checks the one line that an application which logs no Debug gets.</summary>
    private void AssertLogged(LogLevel level, int eventId, string line) =>
        Assert.Equal((level, "SharePoint.Lists.Query", line, new EventId(eventId)), Assert.Single(_log.Entries));

    private NotesContext Context(Action<ListContextOptions>? configure = null, LogLevel least = LogLevel.Information)
    {
        var options = Options(least).BindSiteRole("CustomerSite", new Uri(Tests.Notes.CustomerSiteUrl)).UseGateway(_gateway);
        configure?.Invoke(options);
        return new NotesContext(options);
    }

    private ListContextOptions Options(LogLevel least = LogLevel.Information) =>
        new ListContextOptions().UseClock(_clock).UseLoggerFactory(LoggerFactory.Create(logging => logging.AddProvider(_log).SetMinimumLevel(least)));
}
