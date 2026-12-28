using System.Diagnostics;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Options;
using PnP.Core;
using PnP.Core.Services;
using SharePoint.Lists.Tracing;

namespace SharePoint.Lists.Gateway;

/// <summary>PnP.Core's time limit for a request, with all its tries and the waits between them. For a write batch it is that until the batch leaves, which then has it all for its answer.</summary>
/// <param name="Seconds">The limit, as <c>options.HttpRequests.Timeout</c> sets it. PnP.Core takes <c>-1</c> for none.</param>
internal sealed record TimeLimit(int Seconds)
{
    /// <summary>PnP.Core's own, unless the application sets another.</summary>
    public const int Usual = 100;

    /// <summary>How long to wait for a request of another's. Without a limit, that is as long as it is usually: whoever has waited in vain can send their own.</summary>
    public TimeSpan ForAnothers => TimeSpan.FromSeconds(Seconds == Timeout.Infinite ? Usual : Seconds);

    /// <summary>How long a write batch that has left may wait for its answer.</summary>
    public TimeSpan ForAnswer => Seconds == Timeout.Infinite ? Timeout.InfiniteTimeSpan : TimeSpan.FromSeconds(Seconds);

    /// <summary>The limit that an application has set. It has none before it has registered PnP.Core.</summary>
    public static TimeLimit Of(IServiceProvider services) => new(services.GetService<IOptions<PnPGlobalSettingsOptions>>()?.Value.HttpTimeout ?? Usual);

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
/// retry handler. The <see cref="ThrottleGateHandler"/> and the <see cref="WholeAnswerHandler"/>, inside that, see each try, and note here what becomes of it. In a flow that has none, those
/// and the <see cref="QueryAnswerHandler"/> leave a request alone: it is the application's.
/// </summary>
/// <remarks>
/// When its caller goes, it is given up only while it waits: at the Throttle Gate, or in PnP.Core for its next try. A try that has left goes on until it is answered, or until a time
/// limit ends it, which another handler may have too. So a save that is cancelled waits for what comes of a batch that has left, and sends none that SharePoint has refused.
/// <para>
/// The limit goes on for a query that has left, which can just be asked again. A write batch has the whole of it from then on, however long it has waited before: cut off, up to 100 changes
/// would have an Unknown Outcome. If SharePoint refuses it, it counts from the beginning again, so it neither waits nor leaves once more when that time is up.
/// </para>
/// </remarks>
internal sealed class SentRequest : FlowMark<SentRequest>, IDisposable
{
    private readonly long _begun = Stopwatch.GetTimestamp();
    private readonly ThrottledTime? _throttled = TracedOperation.ThrottledInFlow;
    private readonly CancellationToken _caller;
    private readonly CancellationToken _limit;
    private readonly TimeSpan? _forAnswer;
    private readonly CancellationTokenSource _givenUp = new();
    private CancellationTokenRegistration _whenCallerGoes;
    private CancellationTokenRegistration _whenTimeIsUp;
    private bool _hadToWait;
    private bool _hasLeft;
    private bool _isWithTheApplication;

    private SentRequest(TimeSpan? forAnswer, CancellationToken caller, CancellationToken limit)
    {
        _caller = caller;
        _limit = limit;
        _forAnswer = forAnswer;
        _whenCallerGoes = caller.Register(_givenUp.Cancel);
        _whenTimeIsUp = limit.Register(_givenUp.Cancel);
    }

    /// <summary>What it is sent with: cancelled when its time is up, and when its caller goes while it waits.</summary>
    public CancellationToken GivenUp => _givenUp.Token;

    /// <summary>Whether nobody wants the answer any more.</summary>
    public bool CallerHasGone => _caller.IsCancellationRequested;

    /// <summary>How long ago it was begun.</summary>
    public TimeSpan Elapsed => Stopwatch.GetElapsedTime(_begun);

    /// <summary>Whether throttling has taken any of its time.</summary>
    public bool WasThrottled => _hadToWait || WasHeldBack;

    /// <summary>
    /// Whether it has never left, and has not come to the Throttle Gate either. PnP.Core holds a request back by itself once an answer has said in its <c>RateLimit</c> headers that little is
    /// left of what the application may send, and goes by the last answer from any host. Microsoft writes that SharePoint Online sends no such headers, but a proxy may, and PnP.Core reads them.
    /// </summary>
    public bool WasHeldBack => !_hadToWait && !_hasLeft && !_isWithTheApplication;

    /// <summary>Whether an HTTP handler of the application's own has got it, and has never passed it on.</summary>
    public bool IsWithTheApplication => !_hadToWait && !_hasLeft && _isWithTheApplication;

    /// <summary>Marks the rest of the calling async flow as sending the request.</summary>
    /// <param name="forAnswer">How long each try has for its answer from when it leaves, whatever the limit says; <c>null</c> if it has what is left of that.</param>
    /// <param name="caller">The token of the only one who wants the answer.</param>
    /// <param name="limit">Cancelled when the time of the request is up.</param>
    public static SentRequest Begin(TimeSpan? forAnswer, CancellationToken caller, CancellationToken limit)
    {
        var sent = new SentRequest(forAnswer, caller, limit);
        sent.Mark();
        return sent;
    }

    /// <summary>Marks the rest of the calling async flow as sending something else, which the application has begun while a request of the library's own is on its way.</summary>
    public static void SendsAnother() => MarkNone();

    /// <summary>It comes to PnP.Core's retry handler, or to the application's own handlers around and inside that.</summary>
    public void ComesTo(bool theApplication) => _isWithTheApplication = theApplication;

    /// <summary>SharePoint has it wait, at the Throttle Gate or after a refusal.</summary>
    public void Waits()
    {
        _hadToWait = true;
        if (!HasEnded)
        {
            _throttled?.Begins(this);
        }
    }

    /// <summary>A try leaves for SharePoint. From now on it is left to be answered.</summary>
    /// <exception cref="OperationCanceledException">The caller has gone before that, or the time of a write batch was up, so it is not sent.</exception>
    public void Leaves()
    {
        // In this order, so that a caller who goes in between does not cut it off when it has just been sent.
        _throttled?.Ends(this);
        _whenCallerGoes.Dispose();
        _caller.ThrowIfCancellationRequested();
        if (_forAnswer is { } time)
        {
            _whenTimeIsUp.Dispose();
            _givenUp.Token.ThrowIfCancellationRequested();
            _givenUp.CancelAfter(time);
        }

        _hasLeft = true;
    }

    /// <summary>A try comes back, whatever has come of it. If there is to be another, the request waits for that.</summary>
    public void ComesBack()
    {
        _whenCallerGoes.Dispose();

        // A handler of the application's may have given the request up by then, and left the try under way.
        if (!HasEnded)
        {
            _whenCallerGoes = _caller.Register(_givenUp.Cancel);
            if (_forAnswer is not null)
            {
                // Gives it up at once if the limit has passed meanwhile.
                _givenUp.CancelAfter(Timeout.InfiniteTimeSpan);
                _whenTimeIsUp.Dispose();
                _whenTimeIsUp = _limit.Register(_givenUp.Cancel);
            }
        }
    }

    public void Dispose()
    {
        End();
        _throttled?.Ends(this);
        _whenCallerGoes.Dispose();
        _whenTimeIsUp.Dispose();
        _givenUp.Dispose();
    }
}

/// <summary>
/// Notes whose handlers a request of the library's own comes to next, so that one which never leaves is not said to be throttled when a handler of the application's has held it. PnP.Core
/// holds requests back inside its retry handler, and the application may have handlers of its own around that and inside it.
/// </summary>
internal sealed class ComesToHandler(bool theApplication) : DelegatingHandler
{
    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        SentRequest.Current?.ComesTo(theApplication);
        return base.SendAsync(request, cancellationToken);
    }
}

/// <summary>
/// Has a request of the library's own that is given up end with an error that says what happened: a <see cref="ThrottledException"/> if throttling took any of its time, and a
/// <see cref="TimeoutException"/> if SharePoint was only slow to answer, or a handler of the application's to pass it on. When its time is up, PnP.Core throws the <see cref="OperationCanceledException"/> that .NET gives a caller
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
        if (OwnRequestScope.Current is not { } own || request.RequestUri is not { } address || !await own.IsForAsync(request, cancellationToken).ConfigureAwait(false))
        {
            SentRequest.SendsAnother();
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }

        own.Sends();
        using var sent = SentRequest.Begin(WriteScope.Current is null ? null : limit.ForAnswer, own.Caller, limit: cancellationToken);
        try
        {
            return await base.SendAsync(request, sent.GivenUp).ConfigureAwait(false);
        }
        catch (Exception error) when (WhyGivenUp(sent, error, cancellationToken) is var (reason, isOutOfTime))
        {
            // Some applications look for a cancellation among the inner exceptions too, and would ignore this error for one that nobody has asked for.
            var replaced = error is OperationCanceledException ? null : error;
            if (sent.WasHeldBack)
            {
                throw ThrottledException.HeldBack(address.Authority, reason, replaced);
            }

            if (sent.IsWithTheApplication)
            {
                throw new TimeoutException(
                    $"A request to {address.GetLeftPart(UriPartial.Path)} was given up before it was sent: {reason} An HTTP handler that the application has added to PnP.Core's client did " +
                    "not pass it on.", replaced);
            }

            throw sent.WasThrottled
                ? ThrottledException.Refused(address.Authority, reason, isOutOfTime, gate.StillAsked(address.Authority), replaced)
                : new TimeoutException($"SharePoint did not answer a request to {address.GetLeftPart(UriPartial.Path)} in time: {reason}", replaced);
        }
        finally
        {
            own.HasSent();
        }
    }

    /// <summary>What an error says of why the request was given up, and whether that was for its time; <c>null</c> if it was not, but failed.</summary>
    private (string Reason, bool IsOutOfTime)? WhyGivenUp(SentRequest sent, Exception error, CancellationToken cancellationToken)
    {
        // PnP.Core gives up on a 504 in the same way, and then nobody throttles.
        if (error is ServiceException { Error.Type: ErrorType.TooManyRetries } && sent.WasThrottled)
        {
            return (
                "PnP.Core has tried it as often as options.HttpRequests.SharePointRest.MaxRetries in AddPnPCore allows, within the time that options.HttpRequests.Timeout sets.",
                IsOutOfTime: false);
        }

        return IsOutOfTime(sent, error, cancellationToken) ? (limit.Ended(sent.Elapsed), IsOutOfTime: true) : null;
    }

    /// <summary>
    /// Whether the request took too long. If it was cancelled from outside, that was PnP.Core's limit, once its time had passed. Before that it was the application: the library
    /// gives PnP.Core no token, but a context factory of the application's own may. If it was not, its caller has gone, or another handler has a limit of its own.
    /// </summary>
    /// <remarks>A limit closes the connection, and .NET may say of it that it broke. <see cref="HttpClient"/> takes that for a cancellation too.</remarks>
    private bool IsOutOfTime(SentRequest sent, Exception error, CancellationToken cancellationToken) =>
        cancellationToken.IsCancellationRequested
            ? error is OperationCanceledException or HttpRequestException && limit.CanHaveEnded(sent.Elapsed)
            : error is OperationCanceledException && !sent.CallerHasGone;
}
