using System.Collections.Concurrent;
using System.Net;
using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The Throttle Gate: when SharePoint answers a request with <c>Retry-After</c>, every request of the service provider to
/// that host waits until then, not only the request PnP.Core retries.
/// </summary>
/// <remarks>
/// SharePoint throttles an app, not a request, and every request sent while the app is throttled extends the throttling.
/// PnP.Core's retry handler waits out <c>Retry-After</c> only for the request it was given, so concurrent queries kept
/// calling a throttled host until every one of them had used up its retries (Dev Proxy, 2026-12-21: 243 early calls,
/// every query failed). A host is held until the latest <c>Retry-After</c> it was given; a shorter one, from a request
/// that was already in flight, never cuts the hold short. SharePoint has a limit for each user too, by Microsoft's documentation, and does not say which one a request has met. So all users
/// of an application that signs in as each of them wait then. Since every request to the host waits at the gate, no
/// <c>Retry-After</c> holds it longer than <see cref="LongestHold"/>.
/// </remarks>
internal sealed class ThrottleGate(TimeProvider clock)
{
    /// <summary>The longest a host is held, whatever <c>Retry-After</c> says: SharePoint asks for seconds, not hours.</summary>
    public static readonly TimeSpan LongestHold = TimeSpan.FromMinutes(5);

    private readonly ConcurrentDictionary<string, Held> _held = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Holds <paramref name="host"/> for <paramref name="retryAfter"/> from now, unless it is already held longer.</summary>
    /// <returns>
    /// How long the host is held from now, if that is news; <c>null</c> if it was held about as long already. When SharePoint
    /// throttles, many requests are in flight, and each comes back with a <c>Retry-After</c> of its own.
    /// </returns>
    public TimeSpan? Hold(string host, TimeSpan retryAfter)
    {
        var now = clock.GetUtcNow();
        return Hold(host, retryAfter < DateTimeOffset.MaxValue - now ? now + retryAfter : DateTimeOffset.MaxValue, now);
    }

    /// <summary>Holds <paramref name="host"/> until <paramref name="until"/>, unless it is already held longer.</summary>
    /// <returns>As <see cref="Hold(string, TimeSpan)"/>.</returns>
    public TimeSpan? Hold(string host, DateTimeOffset until) => Hold(host, until, clock.GetUtcNow());

    private TimeSpan? Hold(string host, DateTimeOffset asked, DateTimeOffset now)
    {
        var latest = now + LongestHold;
        var until = asked > latest ? latest : asked;
        var before = now;
        _held.AddOrUpdate(host, new Held(until, asked), (_, current) =>
        {
            before = current.Until > now ? current.Until : now;
            return current.Until > until ? current : new Held(until, asked);
        });
        return until - before >= TimeSpan.FromSeconds(1) ? until - now : null;
    }

    /// <summary>
    /// How long SharePoint still asks the requests to <paramref name="host"/> to wait, which may be longer than the host is held; <c>null</c> when it is not held.
    /// </summary>
    public TimeSpan? StillAsked(string host)
    {
        var now = clock.GetUtcNow();
        return _held.TryGetValue(host, out var held) && held.Until > now ? held.Asked - now : null;
    }

    /// <summary>Completes once <paramref name="host"/> is not held; at once when it is not.</summary>
    public Task WaitAsync(string host, CancellationToken cancellationToken) =>
        Remaining(host) is { } wait ? WaitOutAsync(host, wait, cancellationToken) : Task.CompletedTask;

    private async Task WaitOutAsync(string host, TimeSpan wait, CancellationToken cancellationToken)
    {
        // The hold may be extended while waiting, by a response to a request that was already in flight.
        for (TimeSpan? remaining = wait; remaining is { } delay; remaining = Remaining(host))
        {
            await Task.Delay(delay, clock, cancellationToken).ConfigureAwait(false);
        }
    }

    private TimeSpan? Remaining(string host) =>
        _held.TryGetValue(host, out var held) && held.Until - clock.GetUtcNow() is { Ticks: > 0 } remaining ? remaining : null;

    /// <summary>What a <c>Retry-After</c> has come to.</summary>
    /// <param name="Until">Until when the host is held.</param>
    /// <param name="Asked">Until when SharePoint asked to wait.</param>
    private readonly record struct Held(DateTimeOffset Until, DateTimeOffset Asked);
}

/// <summary>
/// Sends a request through the <see cref="ThrottleGate"/>: waits while its host is held, and holds the host when the
/// response is a 429 or 503 with <c>Retry-After</c>. It sits inside PnP.Core's retry handler, so retries wait too. It logs
/// each hold as a warning: the whole application gets slower, and nothing else tells why.
/// </summary>
internal sealed class ThrottleGateHandler(ThrottleGate gate, ILogger logger) : DelegatingHandler
{
    private static readonly Action<ILogger, string, int, int, Exception?> Throttled = LoggerMessage.Define<string, int, int>(
        LogLevel.Warning,
        new EventId(7, "Throttled"),
        "SharePoint is throttling the application: {Host} answered {StatusCode}, and every request to it now waits {Seconds} seconds");

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var host = request.RequestUri?.Authority;
        if (host is null)
        {
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }

        var sent = SentRequest.Current;
        var opens = gate.WaitAsync(host, cancellationToken);
        if (!opens.IsCompleted)
        {
            sent?.Waits();
        }

        await opens.ConfigureAwait(false);
        sent?.Leaves();
        var response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        if (response.StatusCode is not (HttpStatusCode.TooManyRequests or HttpStatusCode.ServiceUnavailable))
        {
            return response;
        }

        sent?.Waits();

        // A Retry-After is a time to wait or a time to wait for, never both.
        TimeSpan? held = response.Headers.RetryAfter switch
        {
            { Delta: { } delta } => gate.Hold(host, delta),
            { Date: { } date } => gate.Hold(host, date),
            _ => null,
        };
        if (held is { } wait)
        {
            Throttled(logger, host, (int)response.StatusCode, (int)Math.Ceiling(wait.TotalSeconds), null);
        }

        return response;
    }
}
