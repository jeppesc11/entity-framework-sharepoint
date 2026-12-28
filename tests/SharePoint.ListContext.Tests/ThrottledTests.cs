using System.Diagnostics;
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What a query ends with when SharePoint throttles the application for longer than a request may take, or more often than PnP.Core tries, with PnP.Core over a stubbed
/// connection. PnP.Core's own exceptions say that a task was cancelled, or that a count was reached.
/// </summary>
public sealed class ThrottledTests
{
    private const string Batch = "_api/$batch";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>No request waits at the gate for an hour. But that is what SharePoint asks for, and so what is told.</summary>
    [Theory]
    [InlineData(30)]
    [InlineData(3600)]
    public async Task When_SharePoint_asks_for_a_longer_wait_than_the_limit_the_refused_query_and_another_at_the_gate_throw_with_what_is_left_of_it(int seconds)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 1);
        await using var first = await TimeLimitTests.OpenAsync(sharePoint);
        await using var second = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(seconds));
        var begun = Stopwatch.GetTimestamp();

        var isRefused = first.Notes.ToListAsync();
        await HeldAsync(sharePoint);
        var waits = second.Notes.ToListAsync();

        foreach (var query in new[] { isRefused, waits })
        {
            var error = await Assert.ThrowsAsync<ThrottledException>(() => query);
            AssertIsWhatIsLeftOf(TimeSpan.FromSeconds(seconds), begun, error.RetryAfter);
            Assert.StartsWith("SharePoint throttles the application. A request to contoso.sharepoint.com had to wait, and was given up", error.Message);
            Assert.Contains("PnP.Core's own limit is 1 seconds, set with options.HttpRequests.Timeout in AddPnPCore.", error.Message);
            TimeLimitTests.AssertSaysOfNoCancellation(error);
        }

        Assert.Equal([Query], sharePoint.Sent);
    }

    /// <summary>As two instances of one application are, which the guide to production warns of.</summary>
    [Fact]
    public async Task Another_application_does_not_know_of_the_wait_and_sends_its_query()
    {
        await using var throttled = TimeLimitTests.WithALimitOf(seconds: 1);
        await using var other = TimeLimitTests.WithALimitOf(seconds: 20);
        await using var first = await TimeLimitTests.OpenAsync(throttled);
        await using var second = await TimeLimitTests.OpenAsync(other);
        throttled.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(60));
        await Assert.ThrowsAsync<ThrottledException>(() => first.Notes.ToListAsync());

        await second.Notes.ToListAsync();

        Assert.Equal([Query], other.Sent);
    }

    [Fact]
    public async Task A_query_that_is_refused_again_after_each_wait_throws_with_what_is_left_of_the_last_one()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 5);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(++asked == 1 ? 1 : 30));
        var begun = Stopwatch.GetTimestamp();

        var error = await Assert.ThrowsAsync<ThrottledException>(() => context.Notes.ToListAsync());

        AssertIsWhatIsLeftOf(TimeSpan.FromSeconds(30), begun, error.RetryAfter);
        Assert.Equal([Query, Query], sharePoint.Sent);
    }

    /// <summary>
    /// The wait has taken time that the answer needed. If only a query that waits at the moment counted, it would hang on the milliseconds in which it is sent again which of the
    /// two exceptions comes after several waits.
    /// </summary>
    [Fact]
    public async Task Queries_that_have_waited_and_get_no_answer_in_the_time_that_is_left_throw_that_SharePoint_throttles_too()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 5);
        await using var first = await TimeLimitTests.OpenAsync(sharePoint);
        await using var second = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(1)) : null;
        sharePoint.Takes = _ => asked == 0 ? TimeSpan.Zero : TimeLimitTests.ForEver;

        var wasRefused = first.Notes.ToListAsync();
        await HeldAsync(sharePoint);
        var wasHeld = second.Notes.ToListAsync();

        foreach (var query in new[] { wasRefused, wasHeld })
        {
            var error = await Assert.ThrowsAsync<ThrottledException>(() => query);
            Assert.Null(error.RetryAfter); // SharePoint asks for no more.
        }

        Assert.Equal([Query, Query, Query], sharePoint.Sent);
    }

    /// <summary>PnP.Core then waits for a time of its own, longer after each try, and no other request waits with it.</summary>
    [Fact]
    public async Task A_query_that_is_refused_each_time_without_being_told_how_long_to_wait_throws_and_does_not_say_either()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 5, services => services.PostConfigure<PnPCoreOptions>(options =>
        {
            options.HttpRequests.SharePointRest.DelayInSeconds = 1;
            options.HttpRequests.SharePointRest.MaxRetries = 100;
        }));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.ServiceUnavailable, null);

        var error = await Assert.ThrowsAsync<ThrottledException>(() => context.Notes.ToListAsync());

        Assert.Null(error.RetryAfter);
        Assert.Contains("contoso.sharepoint.com", error.Message);
        Assert.Contains("PnP.Core's own limit is 5 seconds, set with options.HttpRequests.Timeout in AddPnPCore.", error.Message);
        Assert.True(sharePoint.Sent.Count > 1);
        Assert.All(sharePoint.Sent, url => Assert.Equal(Query, url));
    }

    /// <summary>
    /// An answer may tell how much is left of what the application may send. When that is little, PnP.Core holds the next requests back by itself, so as not to be
    /// refused. SharePoint has not been asked anything then, so it is not slow to answer. Microsoft writes that SharePoint Online itself does not tell it.
    /// </summary>
    [Fact]
    public async Task A_query_that_PnP_Core_holds_back_since_the_application_has_used_nearly_all_it_may_throws_that_SharePoint_throttles_too()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(
            seconds: 1, services => services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new TellsThatLittleIsLeft()));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);

        var error = await Assert.ThrowsAsync<ThrottledException>(() => context.Notes.ToListAsync());

        Assert.Null(error.RetryAfter);
        Assert.Empty(sharePoint.Sent);
    }

    /// <summary>The guide to signing in as each user says so. SharePoint has a limit for each user too, but its answer does not say that it was that one.</summary>
    [Fact]
    public async Task When_SharePoint_throttles_one_user_the_queries_of_another_wait_too()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 1);
        var user = "Ann";
        sharePoint.User = () => user;
        await using var ann = await TimeLimitTests.OpenAsync(sharePoint);
        await using var bo = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => user == "Ann" ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(60)) : null;
        await Assert.ThrowsAsync<ThrottledException>(() => ann.Notes.ToListAsync());
        sharePoint.Sent.Clear();

        user = "Bo";
        await Assert.ThrowsAsync<ThrottledException>(() => bo.Notes.ToListAsync());

        Assert.Empty(sharePoint.Sent);
    }

    /// <summary>
    /// Such as one that waits for a token or a lock of its own. No host has asked for anything then, and whoever sets a longer limit looks in the wrong place. One that is on
    /// all clients of the application sits around PnP.Core's retry handler, and one on PnP.Core's client inside it.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_query_that_a_handler_of_the_applications_own_holds_back_throws_a_TimeoutException_that_says_so(bool isAround)
    {
        var waits = false;
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 1, services =>
        {
            if (isAround)
            {
                services.ConfigureHttpClientDefaults(client => client.AddHttpMessageHandler(() => new WaitsForSomethingElse(() => waits)));
            }
            else
            {
                services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new WaitsForSomethingElse(() => waits));
            }
        });
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        waits = true;

        var error = await Assert.ThrowsAsync<TimeoutException>(() => context.Notes.ToListAsync());

        Assert.Contains("An HTTP handler that the application has added to PnP.Core's client did not pass it on.", error.Message);
        Assert.Empty(sharePoint.Sent);
    }

    /// <summary>PnP.Core would throw a <see cref="ServiceException"/> then. One <c>catch</c> is enough for both ways to give up, as it is with Entity Framework.</summary>
    [Theory]
    [InlineData(HttpStatusCode.TooManyRequests, 1)]
    [InlineData(HttpStatusCode.ServiceUnavailable, null)]
    public async Task A_query_that_is_refused_as_often_as_PnP_Core_tries_throws_with_the_wait_that_SharePoint_asked_for_last(HttpStatusCode status, int? seconds)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (status, seconds is { } wait ? TimeSpan.FromSeconds(wait) : null);

        var error = await Assert.ThrowsAsync<ThrottledException>(() => context.Notes.ToListAsync());

        Assert.Equal(seconds, error.RetryAfter is { } left ? (int)Math.Ceiling(left.TotalSeconds) : null);
        Assert.Contains("contoso.sharepoint.com", error.Message);
        Assert.Contains("options.HttpRequests.SharePointRest.MaxRetries", error.Message);
        Assert.Contains("options.HttpRequests.Timeout", error.Message);
        Assert.Equal((int)status, Assert.IsType<ServiceError>(Assert.IsType<ServiceException>(error.InnerException).Error).HttpResponseCode);
        Assert.Equal([Query, Query, Query], sharePoint.Sent);
    }

    /// <summary>Something on the way to SharePoint answers so when it has got no answer. PnP.Core tries again and gives up in the same way, but nobody throttles.</summary>
    [Fact]
    public async Task A_query_that_is_answered_with_504_as_often_as_PnP_Core_tries_does_not_say_that_SharePoint_throttles()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.GatewayTimeout, null);

        var error = await Assert.ThrowsAsync<ServiceException>(() => context.Notes.ToListAsync());

        Assert.Equal(504, Assert.IsType<ServiceError>(error.Error).HttpResponseCode);
        Assert.Equal([Query, Query, Query], sharePoint.Sent);
    }

    [Fact]
    public async Task With_a_limit_longer_than_the_wait_the_refused_query_and_another_at_the_gate_give_their_items()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 10);
        await using var first = await TimeLimitTests.OpenAsync(sharePoint);
        await using var second = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(2)) : null;

        var isRefused = first.Notes.ToListAsync();
        await HeldAsync(sharePoint);
        var waits = second.Notes.ToListAsync();

        Assert.Equal("A", Assert.Single(await isRefused).Title);
        Assert.Equal("A", Assert.Single(await waits).Title);
        Assert.Equal([Query, Query, Query], sharePoint.Sent);
    }

    [Theory]
    [InlineData("_api/Web")]
    [InlineData("_api/Site")]
    [InlineData(Batch)]
    [InlineData("_api/web/lists")]
    [InlineData(Query)]
    public async Task Whichever_of_its_requests_is_refused_a_query_throws_the_same_and_the_next_List_Context_gets_its_items(string url)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var first = sharePoint.CreateListContext();
        await using var second = sharePoint.CreateListContext(); // It loads the List by itself, over a connection of its own.
        sharePoint.Refuses = asks => asks == url ? (HttpStatusCode.TooManyRequests, null) : null;
        await Assert.ThrowsAsync<ThrottledException>(async () =>
        {
            await first.Notes.ToListAsync();
            await second.Notes.ToListAsync();
        });

        sharePoint.Refuses = _ => null;
        await using var next = sharePoint.CreateListContext();
        Assert.Equal("A", Assert.Single(await next.Notes.ToListAsync()).Title);
    }

    /// <summary>The library knows its own requests by what they ask for, which PnP.Core writes in its own way.</summary>
    [Fact]
    public async Task Whatever_characters_a_List_or_a_filter_has_its_requests_throw_the_same()
    {
        const string odd = "A b's #1 & <æ> \"50%\"?\r\n\t\U0001F600";
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var gateway = sharePoint.CreateGateway();
        using var connection = await gateway.ConnectAsync(HttpSharePoint.Site, CancellationToken.None);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, null);

        ListIdentity[] lists = [ListIdentity.Url(odd.Replace("%", "%25", StringComparison.Ordinal)), ListIdentity.Url("Lists/Notes"), ListIdentity.Title(odd), ListIdentity.Title("Notes")];
        await Assert.ThrowsAsync<ThrottledException>(() => gateway.ResolveListsAsync(HttpSharePoint.Site, [lists[0]], CancellationToken.None));
        await Assert.ThrowsAsync<ThrottledException>(() => gateway.ResolveListsAsync(HttpSharePoint.Site, lists[..2], CancellationToken.None));
        await Assert.ThrowsAsync<ThrottledException>(() => gateway.ResolveListsAsync(HttpSharePoint.Site, [lists[2]], CancellationToken.None));
        await Assert.ThrowsAsync<ThrottledException>(() => gateway.ResolveListsAsync(HttpSharePoint.Site, lists[2..], CancellationToken.None));
        await Assert.ThrowsAsync<ThrottledException>(() => context.Notes.Where(note => note.Title == odd).ToListAsync());
    }

    [Fact]
    public async Task Looking_up_users_throws_the_same_as_a_query()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, null);

        await Assert.ThrowsAsync<ThrottledException>(() => context.EnsureUsersAsync("CustomerSite", ["ann@contoso.com"]));

        Assert.Equal([Batch, Batch, Batch], sharePoint.Sent);
    }

    /// <summary>It goes over the same HTTP client, and waits at the gate too. But the application may catch there what PnP.Core throws, as it does without the library.</summary>
    [Theory]
    [InlineData(30, typeof(TaskCanceledException))]
    [InlineData(null, typeof(ServiceException))]
    public async Task What_the_application_sends_itself_through_PnP_Core_ends_with_PnP_Cores_own_exception(int? seconds, Type exception)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 1);
        using var context = await sharePoint.CreatePnPContextAsync();
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, seconds is { } wait ? TimeSpan.FromSeconds(wait) : null);

        await Assert.ThrowsAsync(exception, () => context.Web.Lists.GetByTitleAsync("Notes"));
    }

    /// <summary>
    /// Holds for what is left of a wait that SharePoint asked for some time after <paramref name="begun"/>, however long a busy machine has taken since. There is a second to spare, since
    /// the gate goes by another clock.
    /// </summary>
    internal static void AssertIsWhatIsLeftOf(TimeSpan asked, long begun, TimeSpan? left) =>
        Assert.InRange(left!.Value, asked - Stopwatch.GetElapsedTime(begun) - TimeSpan.FromSeconds(1), asked - TimeSpan.FromTicks(1));

    /// <summary>Waits until a refusal has the other requests wait at the gate, which takes no longer than a query does.</summary>
    internal static async Task HeldAsync(HttpSharePoint sharePoint)
    {
        var gate = sharePoint.Services.GetRequiredService<ThrottleGate>();
        using var patience = new CancellationTokenSource(TimeSpan.FromSeconds(60));
        while (gate.StillAsked(HttpSharePoint.Site.Authority) is null)
        {
            await Task.Delay(1, patience.Token);
        }
    }

    /// <summary>With the answers to queries only, so that the Site can be opened.</summary>
    private sealed class WaitsForSomethingElse(Func<bool> waits) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            await Task.Delay(waits() ? Timeout.Infinite : 0, cancellationToken);
            return await base.SendAsync(request, cancellationToken);
        }
    }

    private sealed class TellsThatLittleIsLeft : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = await base.SendAsync(request, cancellationToken);
            if (request.RequestUri!.AbsolutePath.EndsWith(Query, StringComparison.Ordinal))
            {
                response.Headers.Add("RateLimit-Limit", "100");
                response.Headers.Add("RateLimit-Remaining", "5");
                response.Headers.Add("RateLimit-Reset", "30");
            }

            return response;
        }
    }
}
