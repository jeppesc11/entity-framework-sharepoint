using System.Net;
using System.Runtime.CompilerServices;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What becomes of a query that is cancelled while it waits for SharePoint, with PnP.Core over a stubbed connection. Its caller goes at once, as with Entity Framework.
/// What SharePoint has got by then is left to be answered, since a connection takes one request at a time. A save does not let go before that.
/// </summary>
public sealed class CancelledQueryTests
{
    private const string Batch = "_api/$batch";
    private const string LoadsAList = "_api/web/lists";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>Far more than anything here takes, unless it waits for an answer that the test holds back.</summary>
    private static readonly TimeSpan Patience = TimeSpan.FromSeconds(60);

    /// <summary>What only reads, and what does no harm if it is sent twice.</summary>
    private static readonly IReadOnlyDictionary<string, Func<NotesContext, CancellationToken, Task>> Requests = new Dictionary<string, Func<NotesContext, CancellationToken, Task>>
    {
        ["ToListAsync"] = (context, token) => context.Notes.ToListAsync(token),
        ["ToArrayAsync"] = (context, token) => context.Notes.ToArrayAsync(token),
        ["ToDictionaryAsync"] = (context, token) => context.Notes.ToDictionaryAsync(n => n.Id, token),
        ["FirstOrDefaultAsync"] = (context, token) => context.Notes.FirstOrDefaultAsync(token),
        ["AnyAsync"] = (context, token) => context.Notes.AnyAsync(token),
        ["AsAsyncEnumerable"] = async (context, token) =>
        {
            await foreach (var _ in context.Notes.AsAsyncEnumerable().WithCancellation(token))
            {
            }
        },
        ["EnsureUsersAsync"] = (context, token) => context.EnsureUsersAsync("CustomerSite", ["ann@contoso.com"], token),
        ["ValidateModelAsync"] = (context, token) => context.ValidateModelAsync(token),
        ["GetModelDeviationsAsync"] = (context, token) => context.GetModelDeviationsAsync(token),
    };

    public static TheoryData<string> Names => [.. Requests.Keys];

    [Theory]
    [MemberData(nameof(Names))]
    public async Task What_is_cancelled_while_SharePoint_works_on_it_lets_its_caller_go_at_once(string name)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var answer = new FirstAnswer(sharePoint);

        await answer.CancelMeanwhileAsync(token => Requests[name](context, token));

        answer.Comes();
    }

    /// <summary>An error would say that something is wrong, and an empty list that nobody has cancelled.</summary>
    [Theory]
    [InlineData(null)]
    [InlineData(HttpStatusCode.InternalServerError)]
    public async Task A_query_that_is_cancelled_just_as_SharePoint_answers_says_so_whatever_the_answer_is(HttpStatusCode? refusal)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        sharePoint.Items = "";
        sharePoint.Refuses = _ =>
        {
            cancellation.Cancel();
            return refusal is { } status ? (status, null) : null;
        };

        await AssertCancelledAsync(context.Notes.ToListAsync(cancellation.Token), cancellation.Token);
    }

    /// <summary>PnP.Core keeps the items of a List on the List, and another query on it would read those, or clear them.</summary>
    [Fact]
    public async Task The_next_query_of_the_List_Context_is_sent_once_the_cancelled_one_is_answered_and_gets_its_own_items()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var answer = new FirstAnswer(sharePoint, onNext: () => sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":2,"Title":"B"}""");
        await answer.CancelMeanwhileAsync(token => context.Notes.ToListAsync(token));

        var next = context.Notes.ToListAsync();
        await Task.Delay(TimeSpan.FromMilliseconds(100));
        Assert.Equal([Query], sharePoint.Sent);

        answer.Comes();
        Assert.Equal("B", Assert.Single(await next.WaitAsync(Patience)).Title);
        Assert.Equal([Query, Query], sharePoint.Sent);
    }

    [Fact]
    public async Task When_the_answer_to_the_cancelled_query_is_an_error_the_next_gets_its_items_and_nothing_is_reported_as_unobserved() =>
        Assert.False(await UnobservedExceptions.AreLeftByAsync<TooLateException>(FailOnceItIsCancelledAsync));

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task FailOnceItIsCancelledAsync()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "A"), ("Amount", 1d));
        await using var context = Notes.Context(gateway);
        await context.Notes.ToListAsync();
        var answer = new TaskCompletionSource();
        gateway.AnswersQueriesAfter = answer.Task;
        using var cancellation = new CancellationTokenSource();
        var cancelled = context.Notes.ToListAsync(cancellation.Token);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelled.WaitAsync(Patience));

        gateway.AnswersQueriesAfter = null;
        var next = context.Notes.ToListAsync();
        answer.SetException(new TooLateException());

        Assert.Equal("A", Assert.Single(await next.WaitAsync(Patience)).Title);
    }

    private sealed class TooLateException : Exception;

    /// <summary>Its connection has not loaded the List yet, by whose columns PnP.Core reads the items. The next query needs the List too.</summary>
    [Fact]
    public async Task A_query_that_is_cancelled_while_its_List_is_loaded_is_not_sent_and_the_next_does_not_load_the_List_again()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var other = await TimeLimitTests.OpenAsync(sharePoint);
        await using var context = sharePoint.CreateListContext();
        var answer = new FirstAnswer(sharePoint);
        await answer.CancelMeanwhileAsync(token => context.Notes.ToListAsync(token));
        answer.Comes();

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync().WaitAsync(Patience)).Title);

        Assert.Equal([LoadsAList, Query], sharePoint.Sent);
    }

    /// <summary>After the first of these answers PnP.Core would try again, but nobody waits for that. The second is an error.</summary>
    [Theory]
    [InlineData(HttpStatusCode.ServiceUnavailable)]
    [InlineData(HttpStatusCode.InternalServerError)]
    public async Task When_the_List_of_a_cancelled_query_could_not_be_loaded_the_next_query_loads_it_and_gets_its_items(HttpStatusCode refusal)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var other = await TimeLimitTests.OpenAsync(sharePoint);
        await using var context = sharePoint.CreateListContext();
        var answer = new FirstAnswer(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (refusal, null) : null;
        await answer.CancelMeanwhileAsync(token => context.Notes.ToListAsync(token));
        answer.Comes();

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync().WaitAsync(Patience)).Title);

        Assert.Equal([LoadsAList, LoadsAList, Query], sharePoint.Sent);
    }

    /// <summary>They are asked for 100 at a time.</summary>
    [Fact]
    public async Task Of_users_that_take_two_requests_the_second_is_not_sent_when_the_first_is_cancelled_while_it_is_under_way()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var answer = new FirstAnswer(sharePoint);
        await answer.CancelMeanwhileAsync(token => context.EnsureUsersAsync("CustomerSite", Enumerable.Range(1, 101).Select(number => $"user{number}@contoso.com"), token));
        answer.Comes();

        await context.Notes.ToListAsync().WaitAsync(Patience);

        Assert.Equal([Batch, Query], sharePoint.Sent);
    }

    /// <summary>It is given up as any other is, though nobody is left to be told.</summary>
    [Fact]
    public async Task The_next_query_waits_no_longer_than_the_time_limit_for_a_cancelled_one_that_gets_no_answer()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(TimeLimitTests.Seconds(3));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        await new FirstAnswer(sharePoint).CancelMeanwhileAsync(token => context.Notes.ToListAsync(token));

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync().WaitAsync(Patience)).Title);

        Assert.Equal([Query, Query], sharePoint.Sent);
    }

    [Fact]
    public async Task Queries_that_are_cancelled_while_they_wait_for_a_SharePoint_that_throttles_end_at_once()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var first = await TimeLimitTests.OpenAsync(sharePoint);
        await using var second = await TimeLimitTests.OpenAsync(sharePoint);

        await CancelWhileThrottledAsync(sharePoint, first, second, wait: TimeSpan.FromMinutes(1));

        Assert.Equal([Query], sharePoint.Sent);
    }

    [Fact]
    public async Task Queries_that_are_cancelled_while_they_wait_for_a_SharePoint_that_throttles_are_not_sent_afterwards()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var first = await TimeLimitTests.OpenAsync(sharePoint);
        await using var second = await TimeLimitTests.OpenAsync(sharePoint);

        await CancelWhileThrottledAsync(sharePoint, first, second, wait: TimeSpan.FromSeconds(2));

        // A List Context sends one request at a time, so what has been cancelled would come before these.
        Assert.Equal("A", Assert.Single(await first.Notes.ToListAsync()).Title);
        Assert.Equal("A", Assert.Single(await second.Notes.ToListAsync()).Title);
        Assert.Equal([Query, Query, Query], sharePoint.Sent);
    }

    /// <summary>
    /// Has SharePoint refuse a query of the first List Context, which PnP.Core would then try again, and starts one of the second, which is held at the Throttle Gate since the
    /// first was refused. Then it cancels both.
    /// </summary>
    private static async Task CancelWhileThrottledAsync(HttpSharePoint sharePoint, NotesContext first, NotesContext second, TimeSpan wait)
    {
        using var cancellation = new CancellationTokenSource();
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, wait) : null;
        var isRefused = first.Notes.ToListAsync(cancellation.Token);
        await ThrottledTests.HeldAsync(sharePoint);
        var isHeld = second.Notes.ToListAsync(cancellation.Token);

        await cancellation.CancelAsync();

        await AssertCancelledAsync(isRefused, cancellation.Token);
        await AssertCancelledAsync(isHeld, cancellation.Token);
    }

    /// <summary>After a 503 that does not say how long to wait, PnP.Core waits for a time of its own, and no other request with it.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task The_next_query_does_not_wait_until_a_cancelled_one_would_have_been_tried_again(bool isRefusedByThen)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(
            seconds: 100, services => services.PostConfigure<PnPCoreOptions>(options => options.HttpRequests.SharePointRest.DelayInSeconds = 60));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        sharePoint.Services.GetRequiredService<EventHub>().RequestRetry = _ => cancellation.Cancel();
        var asked = 0;
        sharePoint.Refuses = _ =>
        {
            if (++asked > 1)
            {
                return null;
            }

            if (!isRefusedByThen)
            {
                cancellation.Cancel();
            }

            return (HttpStatusCode.ServiceUnavailable, null);
        };

        await AssertCancelledAsync(context.Notes.ToListAsync(cancellation.Token), cancellation.Token);

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync().WaitAsync(Patience)).Title);
        Assert.Equal([Query, Query], sharePoint.Sent);
    }

    /// <summary>What finds the Lists of a Site is asked for once, by the List Context that needs it first, whoever else waits for it.</summary>
    [Theory]
    [InlineData("_api/Web", false)]
    [InlineData("_api/Web", true)]
    [InlineData("_api/Site", false)]
    [InlineData(Batch, false)]
    [InlineData(Batch, true)]
    public async Task When_the_List_Context_that_asked_for_the_Lists_of_a_Site_is_cancelled_and_disposed_another_that_waits_for_them_gets_its_items(string url, bool isRefusedAtFirst)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var asks = sharePoint.CreateListContext();
        await using var waits = sharePoint.CreateListContext();
        var answer = new FirstAnswer(sharePoint, url);
        var tries = 0;
        sharePoint.Refuses = asked => isRefusedAtFirst && asked == url && ++tries == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(1)) : null;

        Task<List<Note>>? others = null;
        await answer.CancelMeanwhileAsync(token => asks.Notes.ToListAsync(token), andMeanwhile: () => others = waits.Notes.ToListAsync());
        await asks.DisposeAsync();
        answer.Comes();

        Assert.Equal("A", Assert.Single(await others!.WaitAsync(Patience)).Title);

        // Whether it has to load the List it queries depends on whether it gets the connection of the other, which is given back at about the same time.
        Assert.Equal(
            new[] { "_api/Web", "_api/Site", Batch }.SelectMany(once => Enumerable.Repeat(once, once == url && isRefusedAtFirst ? 2 : 1)),
            sharePoint.Sent.Where(sent => sent is not (LoadsAList or Query)));
    }

    /// <summary>
    /// A Site is opened anew after two minutes, for every List Context that needs it by then. One of them may be a List Context that has it open, and reads its columns again.
    /// </summary>
    [Fact]
    public async Task When_the_List_Context_that_opens_a_Site_anew_to_read_its_columns_again_is_cancelled_another_that_waits_for_that_gets_its_items()
    {
        var clock = new FakeTimeProvider(DateTimeOffset.UtcNow);
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services => services.AddSingleton(new PnPCoreMetadataScope(clock))));
        await using var opens = await TimeLimitTests.OpenAsync(sharePoint);
        await using var waits = sharePoint.CreateListContext();
        clock.Advance(PnPContextTemplates.Lifetime);
        var answer = new FirstAnswer(sharePoint, "_api/Web");

        Task<List<Note>>? others = null;
        await answer.CancelMeanwhileAsync(token => opens.ValidateModelAsync(token), andMeanwhile: () => others = waits.Notes.ToListAsync());
        answer.Comes();

        Assert.Equal("A", Assert.Single(await others!.WaitAsync(Patience)).Title);
        Assert.Equal([Batch, "_api/Web", "_api/Site", LoadsAList, Query], sharePoint.Sent);
    }

    /// <summary>
    /// Such as a log of its own, which it writes when PnP.Core tells it of another try. .NET has that go on in the flow that it was started in: here in that of a query whose
    /// caller has gone.
    /// </summary>
    [Fact]
    public async Task What_the_application_starts_while_a_query_waits_is_sent_though_that_has_been_cancelled()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var ownContext = await sharePoint.CreatePnPContextAsync();
        using var cancellation = new CancellationTokenSource();
        var isOver = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task? log = null;
        sharePoint.Services.GetRequiredService<EventHub>().RequestRetry = _ =>
        {
            log = LogAsync();
            cancellation.Cancel();
        };
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.ServiceUnavailable, null) : null;

        await AssertCancelledAsync(context.Notes.ToListAsync(cancellation.Token), cancellation.Token);
        await context.Notes.ToListAsync(); // It has its turn once the cancelled one is over.
        isOver.SetResult();

        await log!.WaitAsync(Patience);

        async Task LogAsync()
        {
            await isOver.Task;
            await ownContext.Web.Lists.GetByTitleAsync("Notes");
        }
    }

    /// <summary>An application may have a time limit on its HTTP clients that does not wait for what it gives up. Whatever comes of that try is not for the caller any more.</summary>
    [Fact]
    public async Task Cancelling_does_not_throw_after_a_handler_of_the_applications_own_has_given_up_the_query_and_left_it_under_way()
    {
        var handler = new WalksAway();
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(
            services => services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => handler)));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        var answer = new FirstAnswer(sharePoint);
        handler.Limit = TimeSpan.FromMilliseconds(100);

        await Assert.ThrowsAsync<TimeoutException>(() => context.Notes.ToListAsync(cancellation.Token));
        answer.Comes();
        await handler.LeftIsOver.WaitAsync(Patience);

        await cancellation.CancelAsync();
    }

    private sealed class WalksAway : DelegatingHandler
    {
        public TimeSpan Limit { get; set; } = Timeout.InfiniteTimeSpan;

        /// <summary>Completes once what it did not wait for is over, whatever has come of it.</summary>
        public Task LeftIsOver { get; private set; } = Task.CompletedTask;

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var sent = base.SendAsync(request, cancellationToken);
            LeftIsOver = Task.WhenAny(sent);
            return sent.WaitAsync(Limit, cancellationToken);
        }
    }

    /// <summary>Nobody would know otherwise what has become of its changes.</summary>
    [Fact]
    public async Task A_save_that_is_cancelled_while_a_batch_is_under_way_waits_for_the_answer_and_tells_what_came_of_each_change()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var answer = new FirstAnswer(sharePoint);
        context.Notes.AddRange(Enumerable.Range(1, 101).Select(i => new Note { Title = $"Note {i}" }));
        using var cancellation = new CancellationTokenSource();

        var save = context.SaveChangesAsync(cancellation.Token);
        await answer.IsAskedForAsync();
        await cancellation.CancelAsync();
        await Task.Delay(TimeSpan.FromMilliseconds(100));
        Assert.False(save.IsCompleted);
        answer.Comes();

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => save.WaitAsync(Patience));
        Assert.Equal([.. Enumerable.Repeat(ChangeOutcome.Succeeded, 100), ChangeOutcome.NotSent], error.Changes.Select(change => change.Outcome));
        Assert.Equal(cancellation.Token, Assert.IsAssignableFrom<OperationCanceledException>(error.InnerException).CancellationToken);
        Assert.Equal([Batch], sharePoint.Sent);
    }

    /// <summary>The answer tells that SharePoint has done nothing. A batch that is refused is sent again only for somebody who still wants it.</summary>
    [Fact]
    public async Task A_save_that_is_cancelled_while_a_batch_is_under_way_that_SharePoint_then_refuses_does_not_send_it_again()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var answer = new FirstAnswer(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(1));
        context.Notes.Add(new Note { Title = "B" });
        using var cancellation = new CancellationTokenSource();

        var save = context.SaveChangesAsync(cancellation.Token);
        await answer.IsAskedForAsync();
        await cancellation.CancelAsync();
        await Task.Delay(TimeSpan.FromMilliseconds(100));
        Assert.False(save.IsCompleted);
        answer.Comes();

        await AssertCancelledAsync(save, cancellation.Token);
        Assert.Equal([Batch], sharePoint.Sent);
        sharePoint.Refuses = _ => null;
        Assert.Equal(1, await context.SaveChangesAsync().WaitAsync(Patience));
    }

    [Fact]
    public async Task A_save_that_is_cancelled_while_it_reads_what_columns_its_List_has_ends_at_once_and_the_next_save_sends_its_changes()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = sharePoint.CreateListContext();
        context.Notes.Add(new Note { Title = "B" });
        var answer = new FirstAnswer(sharePoint);
        await answer.CancelMeanwhileAsync(token => context.SaveChangesAsync(token));
        answer.Comes();

        Assert.Equal(1, await context.SaveChangesAsync().WaitAsync(Patience));

        Assert.Single(sharePoint.Batched, request => request.Method == "POST");
    }

    /// <summary>Checks that the caller is let go, and told that it has cancelled.</summary>
    private static async Task AssertCancelledAsync(Task request, CancellationToken cancellationToken)
    {
        var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => request.WaitAsync(Patience));
        Assert.Equal(cancellationToken, error.CancellationToken);
    }

    /// <summary>The answer to the first request that SharePoint gets from now on, or to the first for a URL, which comes only when the test lets it.</summary>
    private sealed class FirstAnswer
    {
        private readonly TaskCompletionSource _asked = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _comes = new(TaskCreationOptions.RunContinuationsAsynchronously);

        /// <param name="sharePoint">SharePoint.</param>
        /// <param name="url">The URL, from the Site's; <c>null</c> for whichever comes first.</param>
        /// <param name="onNext">What happens when another request comes, before that is answered.</param>
        public FirstAnswer(HttpSharePoint sharePoint, string? url = null, Action? onNext = null) =>
            sharePoint.AnswersAfter = asked =>
            {
                if ((url ?? asked) == asked && _asked.TrySetResult())
                {
                    return _comes.Task;
                }

                onNext?.Invoke();
                return Task.CompletedTask;
            };

        public void Comes() => _comes.SetResult();

        /// <summary>Waits until SharePoint works on it.</summary>
        public Task IsAskedForAsync() => _asked.Task.WaitAsync(Patience);

        /// <summary>Cancels what asks for it while SharePoint works on it, and checks that its caller is let go, and told that it has cancelled.</summary>
        /// <param name="request">Asks for it.</param>
        /// <param name="andMeanwhile">What happens before that is cancelled.</param>
        public async Task CancelMeanwhileAsync(Func<CancellationToken, Task> request, Action? andMeanwhile = null)
        {
            using var cancellation = new CancellationTokenSource();
            var waits = request(cancellation.Token);
            await IsAskedForAsync();
            andMeanwhile?.Invoke();
            await cancellation.CancelAsync();
            await AssertCancelledAsync(waits, cancellation.Token);
        }
    }
}
