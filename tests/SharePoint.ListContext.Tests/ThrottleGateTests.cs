using System.Net;
using System.Net.Http.Headers;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The Throttle Gate: once SharePoint answers one request with <c>Retry-After</c>, every request of the process to that
/// host waits it out, not only the one PnP.Core retries. Requests that do not wait extend SharePoint's throttling.
/// </summary>
public sealed class ThrottleGateTests
{
    private static readonly Uri Site = new("https://contoso.sharepoint.com/sites/a/_api/web");
    private static readonly Uri OtherHost = new("https://fabrikam.sharepoint.com/sites/a/_api/web");

    private readonly RecordingLoggerProvider _log = new();

    [Fact]
    public async Task A_request_waits_until_the_Retry_After_of_a_throttled_request_to_the_same_host_has_passed()
    {
        var (clock, sharePoint, invoker) = Gate();
        sharePoint.Next(Throttled(HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(5)));
        await invoker.SendAsync(Get(Site), CancellationToken.None);

        var waiting = invoker.SendAsync(Get(Site), CancellationToken.None);
        clock.Advance(TimeSpan.FromSeconds(4));
        await AssertStillWaitsAsync(waiting);
        Assert.Equal(1, sharePoint.Sent);

        clock.Advance(TimeSpan.FromSeconds(1));
        Assert.Equal(HttpStatusCode.OK, (await waiting).StatusCode);
        Assert.Equal(2, sharePoint.Sent);
    }

    [Fact]
    public async Task Requests_to_another_host_are_not_held()
    {
        var (_, sharePoint, invoker) = Gate();
        sharePoint.Next(Throttled(HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(5)));
        await invoker.SendAsync(Get(Site), CancellationToken.None);

        var other = await invoker.SendAsync(Get(OtherHost), CancellationToken.None);

        Assert.Equal(HttpStatusCode.OK, other.StatusCode);
    }

    [Fact]
    public async Task A_503_with_Retry_After_holds_the_host_as_a_429_does()
    {
        var (clock, sharePoint, invoker) = Gate();
        sharePoint.Next(Throttled(HttpStatusCode.ServiceUnavailable, TimeSpan.FromSeconds(2)));
        await invoker.SendAsync(Get(Site), CancellationToken.None);

        var waiting = invoker.SendAsync(Get(Site), CancellationToken.None);
        Assert.False(waiting.IsCompleted);

        clock.Advance(TimeSpan.FromSeconds(2));
        await waiting;
        Assert.Equal(2, sharePoint.Sent);
    }

    [Fact]
    public async Task A_response_without_Retry_After_holds_nothing_and_logs_nothing()
    {
        // Without Retry-After PnP.Core backs off on its own; there is no period to share.
        var (_, sharePoint, invoker) = Gate();
        sharePoint.Next(new HttpResponseMessage(HttpStatusCode.TooManyRequests));
        await invoker.SendAsync(Get(Site), CancellationToken.None);

        var next = await invoker.SendAsync(Get(Site), CancellationToken.None);

        Assert.Equal(HttpStatusCode.OK, next.StatusCode);
        Assert.Empty(_log.Entries);
    }

    [Fact]
    public async Task A_shorter_Retry_After_never_shortens_the_hold()
    {
        // A request already in flight when the host was held may come back later with a shorter Retry-After.
        var clock = new FakeTimeProvider(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero));
        var gate = new ThrottleGate(clock);
        gate.Hold(Site.Authority, TimeSpan.FromSeconds(10));
        gate.Hold(Site.Authority, TimeSpan.FromSeconds(1));

        var waiting = gate.WaitAsync(Site.Authority, CancellationToken.None);
        clock.Advance(TimeSpan.FromSeconds(1));
        await AssertStillWaitsAsync(waiting);

        clock.Advance(TimeSpan.FromSeconds(9));
        await waiting;
    }

    [Fact]
    public async Task A_request_already_waiting_keeps_waiting_when_the_hold_is_extended()
    {
        var clock = new FakeTimeProvider(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero));
        var gate = new ThrottleGate(clock);
        gate.Hold(Site.Authority, TimeSpan.FromSeconds(5));

        var waiting = gate.WaitAsync(Site.Authority, CancellationToken.None);
        clock.Advance(TimeSpan.FromSeconds(4));
        gate.Hold(Site.Authority, TimeSpan.FromSeconds(10));
        clock.Advance(TimeSpan.FromSeconds(1));
        await AssertStillWaitsAsync(waiting);

        clock.Advance(TimeSpan.FromSeconds(9));
        await waiting;
    }

    [Theory]
    [InlineData(365 * 24 * 60 * 60.0)]
    [InlineData(double.MaxValue)]
    public async Task A_Retry_After_holds_the_host_for_at_most_five_minutes(double seconds)
    {
        // Every request of the process waits at the gate, so one absurd Retry-After must not stall them all for days.
        var clock = new FakeTimeProvider(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero));
        var gate = new ThrottleGate(clock);
        gate.Hold(Site.Authority, seconds >= TimeSpan.MaxValue.TotalSeconds ? TimeSpan.MaxValue : TimeSpan.FromSeconds(seconds));

        var waiting = gate.WaitAsync(Site.Authority, CancellationToken.None);
        clock.Advance(ThrottleGate.LongestHold - TimeSpan.FromSeconds(1));
        await AssertStillWaitsAsync(waiting);

        clock.Advance(TimeSpan.FromSeconds(1));
        await waiting;
    }

    [Fact]
    public async Task A_Retry_After_date_far_in_the_future_holds_the_host_for_at_most_five_minutes()
    {
        var clock = new FakeTimeProvider(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero));
        var gate = new ThrottleGate(clock);
        gate.Hold(Site.Authority, DateTimeOffset.MaxValue);

        var waiting = gate.WaitAsync(Site.Authority, CancellationToken.None);
        clock.Advance(ThrottleGate.LongestHold);
        await waiting;
    }

    [Fact]
    public async Task A_Retry_After_given_as_a_date_holds_the_host_until_then()
    {
        var (clock, sharePoint, invoker) = Gate();
        var response = new HttpResponseMessage(HttpStatusCode.TooManyRequests);
        response.Headers.RetryAfter = new RetryConditionHeaderValue(clock.GetUtcNow().AddSeconds(30));
        sharePoint.Next(response);
        await invoker.SendAsync(Get(Site), CancellationToken.None);

        var waiting = invoker.SendAsync(Get(Site), CancellationToken.None);
        clock.Advance(TimeSpan.FromSeconds(29));
        await AssertStillWaitsAsync(waiting);

        clock.Advance(TimeSpan.FromSeconds(1));
        await waiting;
    }

    [Fact]
    public async Task A_request_waiting_at_the_gate_can_be_cancelled()
    {
        var (_, sharePoint, invoker) = Gate();
        sharePoint.Next(Throttled(HttpStatusCode.TooManyRequests, TimeSpan.FromMinutes(5)));
        await invoker.SendAsync(Get(Site), CancellationToken.None);
        using var cancellation = new CancellationTokenSource();

        var waiting = invoker.SendAsync(Get(Site), cancellation.Token);
        await cancellation.CancelAsync();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waiting);
        Assert.Equal(1, sharePoint.Sent);
    }

    /// <summary>It has nothing to wait for then. A write that left all the same would have an Unknown Outcome.</summary>
    [Fact]
    public async Task A_request_that_is_cancelled_before_it_comes_to_a_held_gate_is_not_sent()
    {
        var (_, sharePoint, invoker) = Gate();
        sharePoint.Next(Throttled(HttpStatusCode.TooManyRequests, TimeSpan.FromMinutes(5)));
        await invoker.SendAsync(Get(Site), CancellationToken.None);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => invoker.SendAsync(Get(Site), new CancellationToken(canceled: true)));

        Assert.Equal(1, sharePoint.Sent);
    }

    [Theory]
    [InlineData(HttpStatusCode.TooManyRequests, 429)]
    [InlineData(HttpStatusCode.ServiceUnavailable, 503)]
    public async Task A_wait_is_logged_with_its_host_and_how_long_it_is(HttpStatusCode status, int number)
    {
        var (_, sharePoint, invoker) = Gate();
        sharePoint.Next(Throttled(status, TimeSpan.FromSeconds(12)));

        await invoker.SendAsync(Get(Site), CancellationToken.None);
        _ = invoker.SendAsync(Get(Site), CancellationToken.None); // It waits, which is no news.

        var (level, category, message, _) = Assert.Single(_log.Entries);
        Assert.Equal(LogLevel.Warning, level);
        Assert.Equal("SharePoint.Lists.Throttling", category);
        Assert.Equal($"SharePoint is throttling the application: contoso.sharepoint.com answered {number}, and every request to it now waits 12 seconds", message);
    }

    [Fact]
    public void Only_a_wait_that_is_longer_than_the_one_there_is_counts_as_news()
    {
        // When SharePoint throttles, many requests are in flight, and each comes back with a Retry-After of its own.
        var clock = new FakeTimeProvider(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero));
        var gate = new ThrottleGate(clock);
        Assert.Equal(TimeSpan.FromSeconds(12), gate.Hold(Site.Authority, TimeSpan.FromSeconds(12)));

        clock.Advance(TimeSpan.FromMilliseconds(100));
        Assert.Null(gate.Hold(Site.Authority, TimeSpan.FromSeconds(12)));
        Assert.Null(gate.Hold(Site.Authority, TimeSpan.FromSeconds(5)));
        Assert.Equal(TimeSpan.FromSeconds(30), gate.Hold(Site.Authority, TimeSpan.FromSeconds(30)));
        Assert.Equal(TimeSpan.FromSeconds(12), gate.Hold(OtherHost.Authority, TimeSpan.FromSeconds(12)));

        clock.Advance(TimeSpan.FromSeconds(30));
        Assert.Null(gate.Hold(Site.Authority, TimeSpan.Zero));
        Assert.Equal(TimeSpan.FromSeconds(1), gate.Hold(Site.Authority, TimeSpan.FromSeconds(1)));
    }

    [Fact]
    public async Task AddListContext_logs_a_wait_to_the_applications_log()
    {
        var sharePoint = new FakeSharePoint();
        sharePoint.Next(Throttled(HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(1)));
        var services = new ServiceCollection();
        services.AddLogging(logging => logging.AddProvider(_log));
        services.AddPnPCore(options => options.DisableTelemetry = true);
        services.AddListContext<ProjectsContext>();
        services.AddHttpClient(nameof(SharePointRestClient)).ConfigurePrimaryHttpMessageHandler(() => sharePoint);
        await using var provider = services.BuildServiceProvider();

        var response = await provider.GetRequiredService<IHttpClientFactory>().CreateClient(nameof(SharePointRestClient)).SendAsync(Get(Site));

        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Single(_log.Entries, entry => entry.Category == "SharePoint.Lists.Throttling");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task AddListContext_puts_the_gate_inside_PnP_Cores_SharePoint_retry_handler_once_whichever_is_registered_first(bool pnpCoreFirst)
    {
        var services = new ServiceCollection();
        services.AddLogging();
        if (pnpCoreFirst)
        {
            services.AddPnPCore(options => options.DisableTelemetry = true);
        }

        services.AddListContext<ProjectsContext>();
        services.AddListContext<AccountsContext>();
        if (!pnpCoreFirst)
        {
            services.AddPnPCore(options => options.DisableTelemetry = true);
        }

        await using var provider = services.BuildServiceProvider();
        var handlers = provider.GetRequiredService<IHttpMessageHandlerFactory>();

        var sharePoint = Chain(handlers.CreateHandler(nameof(SharePointRestClient))).ToList();
        var names = string.Join(", ", sharePoint.Select(h => h.GetType().Name));
        var retry = sharePoint.FindIndex(h => h.GetType().Name.EndsWith("RetryHandler", StringComparison.Ordinal));
        Assert.True(retry >= 0, $"no PnP.Core retry handler in {names}");
        Assert.True(sharePoint.FindIndex(h => h is ThrottleGateHandler) > retry, $"the gate must be inside the retry handler: {names}");
        Assert.Single(sharePoint, h => h is ThrottleGateHandler);

        // What says why a request was given up has to be outside it: that is where a refused one waits.
        Assert.True(sharePoint.FindIndex(h => h is GivingUpHandler) < retry, names);
        Assert.Single(sharePoint, h => h is GivingUpHandler);

        // The List Context sends only SharePoint requests; the application's own Graph requests are left as they are.
        Assert.DoesNotContain(Chain(handlers.CreateHandler(nameof(MicrosoftGraphClient))), h => h is ThrottleGateHandler);
    }

    /// <summary>
    /// Fails if a request goes on after the clock was moved. It does so in another thread, so for a moment one that no longer waits looks as if it did: it gets the time to go on first.
    /// </summary>
    private static Task AssertStillWaitsAsync(Task waiting) =>
        Assert.ThrowsAsync<TimeoutException>(() => waiting.WaitAsync(TimeSpan.FromMilliseconds(250)));

    internal static IEnumerable<HttpMessageHandler> Chain(HttpMessageHandler handler)
    {
        for (var current = handler; current is not null; current = (current as DelegatingHandler)?.InnerHandler)
        {
            yield return current;
        }
    }

    private (FakeTimeProvider Clock, FakeSharePoint SharePoint, HttpMessageInvoker Invoker) Gate()
    {
        var clock = new FakeTimeProvider(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero));
        var sharePoint = new FakeSharePoint();
        var invoker = new HttpMessageInvoker(Handler(new ThrottleGate(clock), sharePoint));
        return (clock, sharePoint, invoker);
    }

    private ThrottleGateHandler Handler(ThrottleGate gate, FakeSharePoint sharePoint) =>
        new(gate, _log.CreateLogger(ListContext.ThrottlingLogCategory)) { InnerHandler = sharePoint };

    private static HttpRequestMessage Get(Uri uri) => new(HttpMethod.Get, uri);

    private static HttpResponseMessage Throttled(HttpStatusCode status, TimeSpan retryAfter)
    {
        var response = new HttpResponseMessage(status);
        response.Headers.RetryAfter = new RetryConditionHeaderValue(retryAfter);
        return response;
    }

    /// <summary>Answers with the queued responses, then 200 OK.</summary>
    private sealed class FakeSharePoint : HttpMessageHandler
    {
        private readonly Queue<HttpResponseMessage> _responses = new();
        private int _sent;

        public int Sent => _sent;

        public void Next(HttpResponseMessage response) => _responses.Enqueue(response);

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            Interlocked.Increment(ref _sent);
            lock (_responses)
            {
                return Task.FromResult(_responses.TryDequeue(out var response) ? response : new HttpResponseMessage(HttpStatusCode.OK));
            }
        }
    }
}
