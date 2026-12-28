using System.Diagnostics;
using PnP.Core;

namespace SharePoint.Lists.Gateway;

/// <summary>PnP.Core's time limit for a request, with all its tries and the waits between them.</summary>
/// <param name="Seconds">The limit, as <c>options.HttpRequests.Timeout</c> sets it. PnP.Core takes <c>-1</c> for none.</param>
internal sealed record TimeLimit(int Seconds)
{
    /// <summary>
    /// Whether it can have been this limit that ended a request. There is a second to spare: <see cref="HttpClient"/> begins to count a moment before anybody else can, and no two
    /// clocks agree to the millisecond.
    /// </summary>
    /// <param name="after">How long the request had taken by then.</param>
    public bool CanHaveEnded(TimeSpan after) => Seconds != Timeout.Infinite && after.TotalSeconds > Seconds - 1;

    /// <summary>Says that a time limit ended a request, and what sets PnP.Core's. Another handler may have a shorter one, so it has both times.</summary>
    /// <param name="after">How long the request had taken by then.</param>
    public string Ended(TimeSpan after) =>
        $"a time limit ended the request after {after.TotalSeconds:0} seconds. " +
        (Seconds == Timeout.Infinite
            ? "PnP.Core itself has no limit, since options.HttpRequests.Timeout in AddPnPCore is -1."
            : $"PnP.Core's own limit is {Seconds} seconds, set with options.HttpRequests.Timeout in AddPnPCore.");
}

/// <summary>
/// A request of the library's own on its way through PnP.Core, with all its tries and the waits between them. The <see cref="GivingUpHandler"/> begins it, outside PnP.Core's
/// retry handler. The <see cref="ThrottleGateHandler"/>, inside that, sees each try, and notes here what becomes of it.
/// </summary>
internal sealed class SentRequest
{
    private static readonly AsyncLocal<SentRequest?> Latest = new();

    private readonly long _begun = Stopwatch.GetTimestamp();
    private bool _hadToWait;
    private bool _hasLeft;

    private SentRequest()
    {
    }

    /// <summary>The request of the library's own being sent in this async flow, if any.</summary>
    public static SentRequest? Current => Latest.Value;

    /// <summary>How long ago it was begun.</summary>
    public TimeSpan Elapsed => Stopwatch.GetElapsedTime(_begun);

    /// <summary>
    /// Whether throttling has taken any of its time: SharePoint had it wait, or it has never left. PnP.Core holds a request back by itself once SharePoint has said that little is
    /// left of what it allows the application.
    /// </summary>
    public bool WasThrottled => _hadToWait || !_hasLeft;

    /// <summary>Marks the rest of the calling async flow as sending the request.</summary>
    public static SentRequest Begin() => Latest.Value = new SentRequest();

    /// <summary>SharePoint has it wait, at the Throttle Gate or after a refusal.</summary>
    public void Waits() => _hadToWait = true;

    /// <summary>A try leaves for SharePoint.</summary>
    public void Leaves() => _hasLeft = true;
}

/// <summary>
/// Has a request of the library's own that is given up end with an error that says what happened: a <see cref="ThrottledException"/> if throttling took any of its time, and a
/// <see cref="TimeoutException"/> if SharePoint was only slow to answer. When its time is up, PnP.Core throws the <see cref="OperationCanceledException"/> that .NET gives a caller
/// who has cancelled, and which applications ignore. After its last try it throws one that names no host.
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item>It sits outside PnP.Core's retry handler, in which most of the waiting takes place.</item>
/// <item>It asks whether the request had to wait at any time, not whether it does when its time is up. After several waits, that would hang on the milliseconds in which it is
/// sent again.</item>
/// <item>A write that left and got no answer has an Unknown Outcome, whatever came before. The <see cref="WriteGuardHandler"/> has thrown an error of its own then, which passes.</item>
/// <item>What the application sends itself through PnP.Core ends as PnP.Core has it, since the application may catch that already.</item>
/// </list>
/// </remarks>
internal sealed class GivingUpHandler(ThrottleGate gate, TimeLimit limit) : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (!OwnRequestScope.IsActive || request.RequestUri is not { } address)
        {
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }

        var sent = SentRequest.Begin();
        try
        {
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (WhyGivenUp(sent, error, cancellationToken) is { } reason)
        {
            // Some applications look for a cancellation among the inner exceptions too, and would ignore this error for one that nobody has asked for.
            var replaced = error is OperationCanceledException ? null : error;
            throw sent.WasThrottled
                ? new ThrottledException(address.Authority, reason, gate.StillAsked(address.Authority), replaced)
                : new TimeoutException($"SharePoint did not answer a request to {address.GetLeftPart(UriPartial.Path)} in time: {reason}", replaced);
        }
    }

    /// <summary>What an error says of why the request was given up; <c>null</c> if it was not, but failed.</summary>
    private string? WhyGivenUp(SentRequest sent, Exception error, CancellationToken cancellationToken)
    {
        // PnP.Core gives up on a 504 in the same way, and then nobody throttles.
        if (error is ServiceException { Error.Type: ErrorType.TooManyRetries } && sent.WasThrottled)
        {
            return "PnP.Core has tried it as often as options.HttpRequests.SharePointRest.MaxRetries in AddPnPCore allows, within the time that options.HttpRequests.Timeout sets.";
        }

        return IsOutOfTime(sent, error, cancellationToken) ? limit.Ended(sent.Elapsed) : null;
    }

    /// <summary>
    /// Whether the request took too long. If it was cancelled from outside, that was PnP.Core's limit, once its time had passed. Before that it was the application: the library
    /// gives PnP.Core no token, but a context factory of the application's own may. If it was not, another handler has a limit of its own.
    /// </summary>
    /// <remarks>A limit closes the connection, and .NET may say of it that it broke. <see cref="HttpClient"/> takes that for a cancellation too.</remarks>
    private bool IsOutOfTime(SentRequest sent, Exception error, CancellationToken cancellationToken) =>
        cancellationToken.IsCancellationRequested
            ? error is OperationCanceledException or HttpRequestException && limit.CanHaveEnded(sent.Elapsed)
            : error is OperationCanceledException;
}
