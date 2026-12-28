using System.Diagnostics;
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Who has ended a query, with PnP.Core over a stubbed connection: PnP.Core's time limit for a request, or somebody who has cancelled. .NET throws the same for both, and
/// applications ignore that, as they do when a user has left. So it only comes when the application has cancelled.
/// </summary>
public sealed class TimeLimitTests
{
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>
    /// How many times as long as here everything takes in the tests that go by the clock. A machine of GitHub's runs them beside all the others on a few cores, and can stand still for seconds,
    /// in which no request gets any nearer to being sent.
    /// </summary>
    internal static readonly int Slower = Environment.GetEnvironmentVariable("GITHUB_ACTIONS") is null ? 1 : 3;

    /// <summary>Far more than any limit in these tests.</summary>
    internal static readonly TimeSpan ForEver = TimeSpan.FromSeconds(60);

    [Fact]
    public async Task A_query_that_SharePoint_takes_longer_to_answer_than_the_limit_throws_a_TimeoutException_with_the_limit()
    {
        await using var sharePoint = WithALimitOf(Seconds(1));
        await using var context = await OpenAsync(sharePoint);
        sharePoint.Takes = _ => ForEver;

        var error = await Assert.ThrowsAsync<TimeoutException>(() => context.Notes.ToListAsync());

        Assert.Contains($"{HttpSharePoint.Site}/{Query}", error.Message);
        Assert.Contains($"PnP.Core's own limit is {Seconds(1)} seconds, set with options.HttpRequests.Timeout in AddPnPCore.", error.Message);
        AssertSaysOfNoCancellation(error);
        Assert.Equal([Query], sharePoint.Sent);
    }

    /// <summary>The guide to production says so: what limits a whole query is its <see cref="CancellationToken"/>.</summary>
    [Fact]
    public async Task The_limit_is_that_of_each_request_so_a_query_of_several_can_take_longer()
    {
        await using var sharePoint = WithALimitOf(Seconds(3));
        await using var context = await OpenAsync(sharePoint);
        sharePoint.NextPages = [sharePoint.Items, sharePoint.Items];
        sharePoint.Takes = _ => TimeSpan.FromSeconds(1.2 * Slower);
        var clock = Stopwatch.StartNew();

        await context.Notes.ToListAsync();

        Assert.Equal([Query, Query, Query], sharePoint.Sent);
        Assert.True(clock.Elapsed > TimeSpan.FromSeconds(Seconds(3)), $"The query took {clock.Elapsed}, so the limit had no say.");
    }

    /// <summary>The limit closes the connection, and .NET may then say that it broke. Its <see cref="HttpClient"/> makes a cancellation of that too.</summary>
    [Fact]
    public async Task A_query_whose_connection_breaks_at_the_limit_throws_a_TimeoutException_too()
    {
        await using var sharePoint = WithALimitOf(
            Seconds(1), services => services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new BreaksWhenItIsClosed()));
        await using var context = await OpenAsync(sharePoint);
        sharePoint.Takes = _ => ForEver;

        var error = await Assert.ThrowsAsync<TimeoutException>(() => context.Notes.ToListAsync());

        AssertSaysOfNoCancellation(error);
    }

    /// <summary>Whatever would come of the wait: the limit would end it, PnP.Core's last try would be refused too, or SharePoint would answer in the end, and find nothing.</summary>
    [Theory]
    [InlineData(1, 30, true)]
    [InlineData(100, 0, true)]
    [InlineData(100, 1, false)]
    public async Task A_query_that_its_caller_cancels_while_it_waits_throws_the_callers_cancellation(int limit, int wait, bool isRefusedAgain)
    {
        await using var sharePoint = WithALimitOf(limit == 1 ? Seconds(limit) : limit);
        await using var context = await OpenAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        sharePoint.Items = "";
        sharePoint.Refuses = _ =>
        {
            var isFirst = !cancellation.IsCancellationRequested;
            cancellation.Cancel();
            return isFirst || isRefusedAgain ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(wait)) : null;
        };

        var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => context.Notes.ToListAsync(cancellation.Token));

        Assert.Equal(cancellation.Token, error.CancellationToken);
    }

    /// <summary>
    /// A context factory of the application's own may give PnP.Core a token, such as that of the web request. If that has ended the request, the limit has not: its time is not up, or
    /// with -1 there is none.
    /// </summary>
    [Theory]
    [InlineData(100)]
    [InlineData(-1)]
    public async Task A_query_that_is_cancelled_by_the_applications_own_context_factory_throws_that_cancellation(int limit)
    {
        using var webRequest = new CancellationTokenSource();
        await using var sharePoint = WithALimitOf(
            limit, services => services.AddSingleton(webRequest).AddTransient<IPnPContextFactory, FactoryWithTheTokenOfTheWebRequest>());
        await using var context = await OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(30));

        var query = context.Notes.ToListAsync();
        await ThrottledTests.HeldAsync(sharePoint);
        await webRequest.CancelAsync();

        var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => query);
        Assert.Equal(webRequest.Token, error.CancellationToken);
    }

    /// <summary>Some applications look for a cancellation among the inner exceptions too, before they ignore an error.</summary>
    internal static void AssertSaysOfNoCancellation(Exception error)
    {
        for (var current = error; current is not null; current = current.InnerException)
        {
            Assert.IsNotAssignableFrom<OperationCanceledException>(current);
        }
    }

    /// <summary>A time limit, or a wait beside one, as long as this machine needs it.</summary>
    /// <param name="here">The seconds that do on a developer's.</param>
    internal static int Seconds(int here) => here * Slower;

    /// <summary>SharePoint with the Lists of <see cref="NotesContext"/>, and a time limit for each request.</summary>
    /// <param name="seconds">PnP.Core's time limit.</param>
    /// <param name="register">Registers what else the application has.</param>
    internal static HttpSharePoint WithALimitOf(int seconds, Action<IServiceCollection>? register = null) =>
        ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services =>
        {
            services.PostConfigure<PnPCoreOptions>(options => options.HttpRequests.Timeout = seconds);
            register?.Invoke(services);
        }));

    /// <summary>
    /// A List Context that has opened the Site and loaded the List, so that a query sends nothing but itself. On a busy machine that alone may take longer than a short limit. Then it tries
    /// again, since the test is about what comes after.
    /// </summary>
    internal static async Task<NotesContext> OpenAsync(HttpSharePoint sharePoint, Action<ListContextOptions>? configure = null)
    {
        var context = sharePoint.CreateListContext(configure);
        for (var tries = 1; ; tries++)
        {
            try
            {
                await context.Notes.ToListAsync();
                sharePoint.Sent.Clear();
                return context;
            }
            catch (TimeoutException) when (tries < 5)
            {
            }
        }
    }

    private sealed class BreaksWhenItIsClosed : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            try
            {
                return await base.SendAsync(request, cancellationToken);
            }
            catch (OperationCanceledException)
            {
                throw new HttpRequestException("The response ended prematurely.");
            }
        }
    }

    private sealed class FactoryWithTheTokenOfTheWebRequest(
        ILogger<PnPContext> logger,
        SharePointRestClient sharePointRestClient,
        MicrosoftGraphClient microsoftGraphClient,
        IOptions<PnPContextFactoryOptions> contextOptions,
        IOptions<PnPGlobalSettingsOptions> globalOptions,
        EventHub eventHub,
        CancellationTokenSource webRequest)
        : PnPContextFactory(logger, sharePointRestClient, microsoftGraphClient, contextOptions, globalOptions, eventHub)
    {
        public override Task<PnPContext> CreateAsync(Uri url, PnPContextOptions? options = null) => CreateAsync(url, webRequest.Token, options);
    }
}
