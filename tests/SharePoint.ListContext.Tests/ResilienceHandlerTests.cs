using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http.Resilience;
using PnP.Core;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using Polly;

namespace SharePoint.Lists.Tests;

/// <summary>
/// .NET's resilience handlers, which an application may have on all its HTTP clients, as the service defaults of .NET Aspire put the standard one there. It gives up a
/// try after 10 seconds, and then sends the request again. PnP.Core and the Throttle Gate do that work for SharePoint, so <c>AddListContext</c> takes such handlers off
/// PnP.Core's client for it. They are the real ones here, with PnP.Core over a stubbed connection.
/// </summary>
public sealed class ResilienceHandlerTests
{
    private const string Batch = "_api/$batch";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task The_standard_handler_on_all_clients_is_taken_off_only_the_one_for_SharePoint_whichever_is_registered_first(bool isFirst) =>
        await IsTakenOffOnlyTheClientForSharePointAsync(http => http.AddStandardResilienceHandler(), isFirst);

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task The_standard_hedging_handler_is_taken_off_too_whichever_is_registered_first(bool isFirst) =>
        await IsTakenOffOnlyTheClientForSharePointAsync(http => http.AddStandardHedgingHandler(), isFirst);

    [Fact]
    public async Task A_resilience_handler_with_a_pipeline_of_the_applications_own_is_taken_off_too() =>
        await IsTakenOffOnlyTheClientForSharePointAsync(http => http.AddResilienceHandler("own", pipeline => pipeline.AddTimeout(TimeSpan.FromSeconds(10))), isFirst: true);

#if NET10_0_OR_GREATER
    /// <summary>In the version of the package that the tests have on .NET 8, nothing can derive from its handler.</summary>
    [Fact]
    public async Task A_handler_of_the_applications_own_that_derives_from_Microsofts_is_taken_off_too() =>
        await IsTakenOffOnlyTheClientForSharePointAsync(http => http.AddHttpMessageHandler(() => new Derived()), isFirst: true);

    private sealed class Derived() : ResilienceHandler(ResiliencePipeline<HttpResponseMessage>.Empty);
#endif

    [Fact]
    public async Task A_query_and_a_save_that_take_longer_than_the_handler_allows_succeed_and_are_sent_once()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(AddStandardHandlerWithShortLimits));
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        sharePoint.Takes = _ => TimeSpan.FromSeconds(1.5);

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
        context.Notes.Add(new Note { Title = "B" });
        Assert.Equal(1, await context.SaveChangesAsync());

        Assert.Equal([Query, Batch], sharePoint.Sent);
    }

    [Fact]
    public async Task When_SharePoint_asks_for_a_longer_wait_than_the_handler_allows_a_query_and_a_save_wait_it_out_and_succeed()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(AddStandardHandlerWithShortLimits));
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        var refused = new HashSet<string>();
        sharePoint.Refuses = url => refused.Add(url) ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(2)) : null;
        var started = Stopwatch.GetTimestamp();

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
        context.Notes.Add(new Note { Title = "B" });
        Assert.Equal(1, await context.SaveChangesAsync());

        Assert.Equal([Query, Query, Batch, Batch], sharePoint.Sent);
        Assert.True(Stopwatch.GetElapsedTime(started) > TimeSpan.FromSeconds(3.9));
    }

    /// <summary>The guide to production says so.</summary>
    [Fact]
    public void The_standard_handler_ends_each_try_after_10_seconds_unless_the_application_sets_another_limit() =>
        Assert.Equal(TimeSpan.FromSeconds(10), new HttpStandardResilienceOptions().AttemptTimeout.Timeout);

    /// <summary>
    /// The handler would send it again. That is all that the application loses, as the guide to production says. A 500 may be SharePoint's own refusal, so the library looks whether the Lists are
    /// still those that it knows.
    /// </summary>
    [Theory]
    [InlineData(HttpStatusCode.InternalServerError, new[] { Query, Batch })]
    [InlineData(HttpStatusCode.BadGateway, new[] { Query })]
    public async Task A_query_that_is_answered_with_500_or_502_is_not_sent_again(HttpStatusCode status, string[] sent)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        sharePoint.Refuses = _ => (status, null);

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.Notes.ToListAsync());

        Assert.Equal(sent, sharePoint.Sent);
    }

    /// <summary>The package switches off the time limit of a client that gets one, since the handler has its own. PnP.Core sets the limit of its client after that.</summary>
    [Fact]
    public async Task A_save_that_takes_longer_than_PnP_Cores_own_limit_has_an_Unknown_Outcome_and_the_error_has_the_limit_in_seconds()
    {
        var error = await ErrorOfASaveThatIsGivenUpAsync(services => services
            .ConfigureHttpClientDefaults(http => http.AddStandardResilienceHandler())
            .PostConfigure<PnPCoreOptions>(options => options.HttpRequests.Timeout = TimeLimitTests.Seconds(1)));

        AssertEndedByTheLimit(error);
        Assert.Contains($" seconds. PnP.Core's own limit is {TimeLimitTests.Seconds(1)} seconds, set with options.HttpRequests.Timeout", error);
    }

    [Fact]
    public async Task When_another_handler_has_a_shorter_limit_the_error_says_after_how_many_seconds_it_ended_the_save_and_that_PnP_Core_allows_more()
    {
        var error = await ErrorOfASaveThatIsGivenUpAsync(services => services.ConfigureHttpClientDefaults(http => http.AddHttpMessageHandler(() => new GivesUpSoon())));

        AssertEndedByTheLimit(error);
        Assert.Contains(" seconds. PnP.Core's own limit is 100 seconds, set with options.HttpRequests.Timeout", error);
    }

    /// <summary>It has a token of its own for that. The caller of the query has cancelled nothing.</summary>
    [Theory]
    [InlineData(100, "PnP.Core's own limit is 100 seconds, set with options.HttpRequests.Timeout in AddPnPCore.")]
    [InlineData(-1, "PnP.Core itself has no limit, since options.HttpRequests.Timeout in AddPnPCore is -1.")]
    public async Task A_query_that_another_handler_gives_up_throws_a_TimeoutException_that_says_what_limit_PnP_Core_has(int limit, string said)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services => services
            .ConfigureHttpClientDefaults(http => http.AddHttpMessageHandler(() => new GivesUpSoon()))
            .PostConfigure<PnPCoreOptions>(options => options.HttpRequests.Timeout = limit)));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Takes = _ => TimeSpan.FromMinutes(1);

        var error = await Assert.ThrowsAsync<TimeoutException>(() => context.Notes.ToListAsync());

        AssertEndedByTheLimit(error.Message);
        Assert.EndsWith(said, error.Message);
    }

    /// <summary>
    /// The error says how long the request took, which is no less than the limit, and less than the minute that SharePoint takes. A machine of GitHub's that stands still adds seconds to it.
    /// </summary>
    private static void AssertEndedByTheLimit(string error)
    {
        var said = Regex.Match(error, "a time limit ended the request after ([0-9]+) seconds");
        Assert.True(said.Success, error);
        Assert.InRange(int.Parse(said.Groups[1].Value, CultureInfo.InvariantCulture), TimeLimitTests.Seconds(1), 59);
    }

    /// <summary>Saves a change that SharePoint takes a minute for, which is sent once and has an Unknown Outcome.</summary>
    /// <param name="register">Registers what gives it up before that.</param>
    /// <returns>Why there was no answer.</returns>
    private static async Task<string> ErrorOfASaveThatIsGivenUpAsync(Action<IServiceCollection> register)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(register));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Takes = _ => TimeSpan.FromMinutes(1);
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync().WaitAsync(TimeSpan.FromSeconds(60)));

        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(error.Changes).Outcome);
        Assert.Equal([Batch], sharePoint.Sent);
        return Assert.IsType<TimeoutException>(error.InnerException).Message;
    }

    /// <summary>
    /// With a resilience handler on all its clients, between two other handlers, the application has the same client for SharePoint as without it, and the two
    /// others are still there. Its other clients keep all three.
    /// </summary>
    private static async Task IsTakenOffOnlyTheClientForSharePointAsync(Action<IHttpClientBuilder> addResilienceHandler, bool isFirst)
    {
        var without = await HandlersAsync(_ => { }, isFirst);
        var with = await HandlersAsync(addResilienceHandler, isFirst);

        Assert.Equal(without[nameof(SharePointRestClient)], with[nameof(SharePointRestClient)]);
        Assert.Equal([typeof(Outer), typeof(Inner)], with[nameof(SharePointRestClient)].Where(handler => handler.DeclaringType == typeof(ResilienceHandlerTests)));
        Assert.True(with[nameof(MicrosoftGraphClient)].Count > without[nameof(MicrosoftGraphClient)].Count);
        Assert.True(with["Contoso"].Count > without["Contoso"].Count);
    }

    /// <summary>What an application's clients send through, outermost first, by the name of the client.</summary>
    private static async Task<IReadOnlyDictionary<string, IReadOnlyList<Type>>> HandlersAsync(Action<IHttpClientBuilder> addResilienceHandler, bool isFirst)
    {
        var services = new ServiceCollection();
        services.AddLogging();
        if (isFirst)
        {
            AddToAllClients();
        }

        services.AddPnPCore(options => options.DisableTelemetry = true);
        services.AddListContext<NotesContext>();
        if (!isFirst)
        {
            AddToAllClients();
        }

        await using var provider = services.BuildServiceProvider();
        var clients = provider.GetRequiredService<IHttpMessageHandlerFactory>();
        return new[] { nameof(SharePointRestClient), nameof(MicrosoftGraphClient), "Contoso" }.ToDictionary(
            client => client,
            IReadOnlyList<Type> (client) => ThrottleGateTests.Chain(clients.CreateHandler(client)).Select(handler => handler.GetType()).ToList());

        void AddToAllClients() => services.ConfigureHttpClientDefaults(http =>
        {
            http.AddHttpMessageHandler(() => new Outer());
            addResilienceHandler(http);
            http.AddHttpMessageHandler(() => new Inner());
        });
    }

    /// <summary>On all clients, with the shortest limits that the first version of the package takes: a second for each try, and hardly more for all of them.</summary>
    private static void AddStandardHandlerWithShortLimits(IServiceCollection services) =>
        services.ConfigureHttpClientDefaults(http => http.AddStandardResilienceHandler(options =>
        {
            options.AttemptTimeout.Timeout = TimeSpan.FromSeconds(1);
            options.TotalRequestTimeout.Timeout = TimeSpan.FromSeconds(1.1);
            options.CircuitBreaker.SamplingDuration = TimeSpan.FromSeconds(2);
        }));

    /// <summary>As an application may write one: it leaves the error as it comes.</summary>
    private sealed class GivesUpSoon : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            using var limit = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            limit.CancelAfter(TimeSpan.FromSeconds(TimeLimitTests.Seconds(1)));
            return await base.SendAsync(request, limit.Token);
        }
    }

    private sealed class Outer : DelegatingHandler;

    private sealed class Inner : DelegatingHandler;
}
