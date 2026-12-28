using System.Net;
using System.Net.Http.Headers;
using System.Net.Sockets;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A write batch is sent once (ADR 0005): PnP.Core's retry handler resends any request answered with 429, 503 or 504 or
/// lost to a socket error, and a resent write whose response was lost can create a duplicate. These run PnP.Core's real
/// SharePoint HTTP pipeline, as <c>AddListContext</c> configures it, against a stub SharePoint.
/// </summary>
public sealed class WriteGuardTests
{
    private static readonly Uri Batch = new("https://contoso.sharepoint.com/sites/customer-1/_api/$batch");

    [Fact]
    public async Task A_write_batch_answered_with_504_is_sent_once_and_may_have_been_carried_out()
    {
        await using var pipeline = Pipeline.Create();
        pipeline.SharePoint.Next(new HttpResponseMessage(HttpStatusCode.GatewayTimeout));

        using var scope = WriteScope.Begin([]);
        var error = await Assert.ThrowsAnyAsync<Exception>(() => pipeline.Client.SendAsync(Post(), CancellationToken.None));

        Assert.Equal(1, pipeline.SharePoint.Sent);
        Assert.True(scope.MayHaveBeenCarriedOut);
        Assert.Contains("504", error.Message);
    }

    [Fact]
    public async Task A_write_batch_whose_connection_is_reset_is_sent_once_and_may_have_been_carried_out()
    {
        await using var pipeline = Pipeline.Create();
        pipeline.SharePoint.Next(new HttpRequestException(
            "An error occurred while sending the request.",
            new IOException("Unable to read data from the transport connection.", new SocketException((int)SocketError.ConnectionReset))));

        using var scope = WriteScope.Begin([]);
        var error = await Assert.ThrowsAnyAsync<Exception>(() => pipeline.Client.SendAsync(Post(), CancellationToken.None));

        Assert.Equal(1, pipeline.SharePoint.Sent);
        Assert.True(scope.MayHaveBeenCarriedOut);
        Assert.Contains("Unable to read data from the transport connection", error.Message);
    }

    /// <summary>As .NET gives up a connection that is not made within its <c>ConnectTimeout</c>. The limit is inside the guard, which only sees the error.</summary>
    [Fact]
    public async Task A_write_batch_that_a_limit_of_the_connection_ended_says_which_and_after_how_many_seconds()
    {
        await using var pipeline = Pipeline.Create();
        pipeline.SharePoint.Next(new TaskCanceledException(
            "The operation was canceled.", new TimeoutException("A connection could not be established within the configured ConnectTimeout.")));

        using var scope = WriteScope.Begin([]);
        var error = await Assert.ThrowsAsync<WriteOutcomeUnknownException>(() => pipeline.Client.SendAsync(Post(), CancellationToken.None));

        Assert.Equal(1, pipeline.SharePoint.Sent);
        Assert.Matches(@"failed after \d+ seconds \(.*within the configured ConnectTimeout\.\)", error.Message);
    }

    [Theory]
    [InlineData(HttpStatusCode.TooManyRequests)]
    [InlineData(HttpStatusCode.ServiceUnavailable)]
    public async Task A_write_batch_refused_before_SharePoint_did_anything_is_retried_after_waiting_at_the_Throttle_Gate(HttpStatusCode refusal)
    {
        await using var pipeline = Pipeline.Create();
        pipeline.SharePoint.Next(Refused(refusal, TimeSpan.FromSeconds(1)));

        using var scope = WriteScope.Begin([]);
        var started = DateTimeOffset.UtcNow;
        var response = await pipeline.Client.SendAsync(Post(), CancellationToken.None);

        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(2, pipeline.SharePoint.Sent);
        Assert.True(pipeline.SharePoint.SentAt[1] - started >= TimeSpan.FromSeconds(0.9), "the resend must wait out Retry-After");
    }

    [Fact]
    public async Task A_write_batch_refused_every_time_was_not_carried_out()
    {
        await using var pipeline = Pipeline.Create(maxRetries: 2);
        for (var i = 0; i < 3; i++)
        {
            pipeline.SharePoint.Next(Refused(HttpStatusCode.TooManyRequests, TimeSpan.Zero));
        }

        using var scope = WriteScope.Begin([]);
        await Assert.ThrowsAnyAsync<Exception>(() => pipeline.Client.SendAsync(Post(), CancellationToken.None));

        Assert.Equal(3, pipeline.SharePoint.Sent);
        Assert.False(scope.MayHaveBeenCarriedOut);
        Assert.Equal(HttpStatusCode.TooManyRequests, scope.Refusal);
    }

    [Fact]
    public async Task A_write_batch_whose_response_breaks_off_is_not_resent()
    {
        await using var pipeline = Pipeline.Create();
        pipeline.SharePoint.Next(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StreamContent(new BreaksOff()) });

        using var scope = WriteScope.Begin([]);
        await Assert.ThrowsAsync<WriteOutcomeUnknownException>(() => pipeline.Client.SendAsync(Post(), CancellationToken.None));

        Assert.Equal(1, pipeline.SharePoint.Sent);
        Assert.True(scope.MayHaveBeenCarriedOut);
    }

    [Fact]
    public async Task A_write_batch_given_up_while_it_waits_at_the_Throttle_Gate_never_left()
    {
        await using var pipeline = Pipeline.Create();
        pipeline.Hold(TimeSpan.FromMinutes(5));
        using var cancellation = new CancellationTokenSource();

        using var scope = WriteScope.Begin([]);
        var sending = pipeline.Client.SendAsync(Post(), cancellation.Token);
        Assert.False(sending.IsCompleted);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => sending);

        // Counted as sent, its changes would have an Unknown Outcome, and no later save would send anything.
        Assert.Equal(0, scope.Attempts);
        Assert.False(scope.MayHaveBeenCarriedOut);
        Assert.Equal(0, pipeline.SharePoint.Sent);
    }

    [Fact]
    public async Task A_request_outside_a_write_keeps_PnP_Cores_retries()
    {
        await using var pipeline = Pipeline.Create();
        pipeline.SharePoint.Next(new HttpResponseMessage(HttpStatusCode.GatewayTimeout));

        var response = await pipeline.Client.SendAsync(Post(), CancellationToken.None);

        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(2, pipeline.SharePoint.Sent);
    }

    /// <summary>Such as a log that writes to a List in the background. .NET has it go on in the flow that it was started in, here the one that signs in for the save.</summary>
    [Fact]
    public async Task What_the_application_starts_during_a_save_is_sent_when_that_is_over_and_keeps_PnP_Cores_retries()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        using var ownContext = await sharePoint.CreatePnPContextAsync();
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var isOver = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task? log = null;
        sharePoint.User = () =>
        {
            log ??= LogAsync();
            return "app";
        };
        context.Notes.Add(new Note { Title = "B" });
        Assert.Equal(1, await context.SaveChangesAsync());

        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.GatewayTimeout, null) : null;
        isOver.SetResult();
        await log!;

        Assert.Equal(2, asked);

        async Task LogAsync()
        {
            await isOver.Task;
            await ownContext.Web.Lists.GetByTitleAsync("Notes");
        }
    }

    [Fact]
    public async Task The_guard_sits_inside_PnP_Cores_retry_handler_once()
    {
        await using var pipeline = Pipeline.Create();

        var chain = pipeline.Chain();

        var names = string.Join(", ", chain.Select(h => h.GetType().Name));
        var retry = chain.FindIndex(h => h.GetType().Name.EndsWith("RetryHandler", StringComparison.Ordinal));
        Assert.True(retry >= 0, $"no PnP.Core retry handler in {names}");
        Assert.True(chain.FindIndex(h => h is WriteGuardHandler) > retry, $"the guard must be inside the retry handler: {names}");
        Assert.Single(chain, h => h is WriteGuardHandler);
    }

    private static HttpRequestMessage Post() => new(HttpMethod.Post, Batch) { Content = new StringContent("--batch") };

    private static HttpResponseMessage Refused(HttpStatusCode status, TimeSpan retryAfter)
    {
        var response = new HttpResponseMessage(status);
        response.Headers.RetryAfter = new RetryConditionHeaderValue(retryAfter);
        return response;
    }

    /// <summary>A body whose connection is lost after its first bytes.</summary>
    private sealed class BreaksOff() : MemoryStream("--batchresponse_1"u8.ToArray(), writable: false)
    {
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            Position == Length
                ? throw new IOException("The connection was reset.", new SocketException((int)SocketError.ConnectionReset))
                : base.ReadAsync(buffer, cancellationToken);
    }

    /// <summary>PnP.Core's SharePoint HTTP client as <c>AddPnPCore</c> and <c>AddListContext</c> build it, sending to a stub.</summary>
    private sealed class Pipeline : IAsyncDisposable
    {
        private readonly ServiceProvider _provider;

        private Pipeline(ServiceProvider provider, StubSharePoint sharePoint)
        {
            _provider = provider;
            SharePoint = sharePoint;
            Client = provider.GetRequiredService<IHttpClientFactory>().CreateClient(nameof(SharePointRestClient));
        }

        public StubSharePoint SharePoint { get; }

        public HttpClient Client { get; }

        public static Pipeline Create(int maxRetries = 10)
        {
            var sharePoint = new StubSharePoint();
            var services = new ServiceCollection();
            services.AddLogging();
            services.AddPnPCore(options =>
            {
                options.DisableTelemetry = true;
                options.HttpRequests.SharePointRest.DelayInSeconds = 0;
                options.HttpRequests.SharePointRest.MaxRetries = maxRetries;
            });
            services.AddListContext<NotesContext>();
            services.AddHttpClient(nameof(SharePointRestClient)).ConfigurePrimaryHttpMessageHandler(() => sharePoint);
            return new Pipeline(services.BuildServiceProvider(), sharePoint);
        }

        /// <summary>Holds SharePoint's host at the Throttle Gate, as a <c>Retry-After</c> does.</summary>
        public void Hold(TimeSpan retryAfter) => _provider.GetRequiredService<ThrottleGate>().Hold(Batch.Authority, retryAfter);

        public List<HttpMessageHandler> Chain()
        {
            var chain = new List<HttpMessageHandler>();
            for (HttpMessageHandler? current = _provider.GetRequiredService<IHttpMessageHandlerFactory>().CreateHandler(nameof(SharePointRestClient));
                 current is not null;
                 current = (current as DelegatingHandler)?.InnerHandler)
            {
                chain.Add(current);
            }

            return chain;
        }

        public ValueTask DisposeAsync() => _provider.DisposeAsync();
    }

    /// <summary>Answers with the queued responses or exceptions, then 200 OK; never disposed by the pipeline.</summary>
    private sealed class StubSharePoint : HttpMessageHandler
    {
        private readonly Queue<object> _answers = new();

        public int Sent => SentAt.Count;

        public List<DateTimeOffset> SentAt { get; } = [];

        public void Next(HttpResponseMessage response) => _answers.Enqueue(response);

        public void Next(Exception exception) => _answers.Enqueue(exception);

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            lock (_answers)
            {
                SentAt.Add(DateTimeOffset.UtcNow);
                return _answers.TryDequeue(out var answer)
                    ? answer as Exception is { } exception ? Task.FromException<HttpResponseMessage>(exception) : Task.FromResult((HttpResponseMessage)answer)
                    : Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK));
            }
        }

        protected override void Dispose(bool disposing)
        {
            // The handler factory disposes primary handlers when their lifetime ends; the stub outlives that.
        }
    }
}
