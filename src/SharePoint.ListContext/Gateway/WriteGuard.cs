using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// A write batch being sent (ADR 0005): set around PnP.Core's execution of the batch, and seen by the
/// <see cref="WriteGuardHandler"/> through the async flow, so a write is told apart from the reads that run concurrently in
/// other flows. The handler records here what came of each attempt.
/// </summary>
internal sealed partial class WriteScope : IDisposable
{
    private static readonly AsyncLocal<WriteScope?> Active = new();

    private readonly long _begun = Stopwatch.GetTimestamp();
    private int _unrefused;

    private WriteScope()
    {
    }

    /// <summary>The write being sent in this async flow, if any.</summary>
    public static WriteScope? Current => Active.Value;

    /// <summary>How long ago sending the batch began, with every attempt and the waits between them.</summary>
    public TimeSpan Elapsed => Stopwatch.GetElapsedTime(_begun);

    /// <summary>How many times the batch was sent: more than once only after refusals (429, 503).</summary>
    public int Attempts { get; private set; }

    /// <summary>
    /// Whether SharePoint may have carried out the batch: an attempt left and was not refused with a 429 or 503. When an
    /// error follows, the batch's outcome is unknown.
    /// </summary>
    public bool MayHaveBeenCarriedOut => _unrefused > 0;

    /// <summary>The status of the latest refusal (429 or 503), if the latest attempt was refused.</summary>
    public HttpStatusCode? Refusal { get; private set; }

    /// <summary>
    /// The status of each answer in the response, in the order of the requests: fewer than there were requests if the response was
    /// cut short, and none if it was not SharePoint's, e.g. a proxy's page.
    /// </summary>
    public IReadOnlyList<HttpStatusCode> Answers { get; private set; } = [];

    /// <summary>Marks the rest of the calling async flow as sending a write batch.</summary>
    public static WriteScope Begin() => Active.Value = new WriteScope();

    /// <summary>An attempt is about to leave.</summary>
    /// <exception cref="WriteOutcomeUnknownException">The batch was sent before and not refused: it must not be resent.</exception>
    internal void Sending(HttpRequestMessage request)
    {
        if (Attempts > 0 && Refusal is null)
        {
            throw new WriteOutcomeUnknownException(
                $"A write batch to {request.RequestUri} was about to be resent although SharePoint did not refuse it: whether " +
                "SharePoint carried it out is unknown, and it is not resent.");
        }

        Attempts++;
        Refusal = null;
        _unrefused++;
    }

    /// <summary>SharePoint refused the attempt before doing anything (429, 503): it may be resent.</summary>
    internal void Refused(HttpStatusCode status)
    {
        _unrefused--;
        Refusal = status;
    }

    /// <summary>A response arrived, with this body.</summary>
    internal void Answered(string body) =>
        Answers = StatusLine().Matches(body)
            .Select(line => (HttpStatusCode)int.Parse(line.Groups["status"].ValueSpan, CultureInfo.InvariantCulture))
            .ToList();

    /// <summary>The first line of each answer in a batch's response. No JSON has a line like it, since a line break in a value is escaped.</summary>
    [GeneratedRegex(@"^HTTP/1\.1 (?<status>\d{3})\b", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex StatusLine();

    public void Dispose()
    {
        if (Active.Value == this)
        {
            Active.Value = null;
        }
    }
}

/// <summary>
/// Keeps PnP.Core's retry handler from resending a write batch whose response never arrived (ADR 0005): a resent Add can
/// create a duplicate. It sits inside the retry handler, so it sees every attempt. Inside a <see cref="WriteScope"/>, a
/// <c>504</c> or a failed send becomes a <see cref="WriteOutcomeUnknownException"/>, and one that a time limit ended a
/// <see cref="TimeoutException"/>, neither of which the retry handler retries; a 429 or 503 passes through, so the retry handler
/// resends it after the Throttle Gate. Outside a write scope, requests pass untouched: reads keep PnP.Core's retries.
/// </summary>
/// <param name="limit">PnP.Core's own time limit for a request, in seconds: another handler may have a shorter one, so the error names both.</param>
internal sealed class WriteGuardHandler(int limit) : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (WriteScope.Current is not { } scope)
        {
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }

        scope.Sending(request);
        HttpResponseMessage response;
        try
        {
            response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
            if (response.IsSuccessStatusCode)
            {
                // Read here, so that a connection lost half-way through the response loses it as one lost before it does. It stays
                // buffered for PnP.Core.
                scope.Answered(await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false));
            }
        }
        catch (Exception lost)
        {
            throw NoResponse(request, scope, lost, cancellationToken);
        }

        if (response.StatusCode is HttpStatusCode.TooManyRequests or HttpStatusCode.ServiceUnavailable)
        {
            scope.Refused(response.StatusCode);
            return response;
        }

        if (response.StatusCode == HttpStatusCode.GatewayTimeout)
        {
            response.Dispose();
            throw new WriteOutcomeUnknownException(
                $"The write batch to {request.RequestUri} was answered with 504 Gateway Timeout: SharePoint's response never " +
                "arrived, so whether it carried the batch out is unknown, and it is not resent.");
        }

        return response;
    }

    /// <summary>
    /// What to throw for a batch that got no response. The error that lost it is not the inner exception: the retry handler resends when the innermost one is a
    /// <c>SocketException</c>.
    /// </summary>
    /// <remarks>
    /// A time limit ends in a <c>SocketException</c> too, which speaks of an aborted I/O operation, and not of a limit. What tells is that the request was cancelled
    /// from outside. Nothing else does that: the library gives PnP.Core no token.
    /// </remarks>
    private Exception NoResponse(HttpRequestMessage request, WriteScope scope, Exception lost, CancellationToken cancellationToken)
    {
        var seconds = $"after {scope.Elapsed.TotalSeconds:0} seconds";
        return cancellationToken.IsCancellationRequested
            ? new TimeoutException(
                $"The write batch to {request.RequestUri} got no response: a time limit ended the request {seconds}. PnP.Core's own limit is {limit} seconds, " +
                "set with options.HttpRequests.Timeout in AddPnPCore. Whether SharePoint carried the batch out is unknown, and it is not resent.")
            : new WriteOutcomeUnknownException(
                $"The write batch to {request.RequestUri} got no response, and failed {seconds} ({Describe(lost)}): whether SharePoint carried it out " +
                "is unknown, and it is not resent.",
                lost);
    }

    /// <summary>An error and its inner errors, e.g. <c>HttpRequestException: … ← IOException: … ← SocketException: …</c>.</summary>
    private static string Describe(Exception error)
    {
        var parts = new List<string>();
        for (Exception? current = error; current is not null; current = current.InnerException)
        {
            parts.Add($"{current.GetType().Name}: {current.Message}");
        }

        return string.Join(" <- ", parts);
    }
}

/// <summary>
/// A write batch's response never arrived, so whether SharePoint carried it out is unknown: an Unknown Outcome. Its
/// <see cref="Exception.InnerException"/> is deliberately empty, so PnP.Core's retry handler does not resend the batch
/// on a socket error; the error that lost the response is <see cref="Cause"/>.
/// </summary>
internal sealed class WriteOutcomeUnknownException(string message, Exception? cause = null) : Exception(message)
{
    /// <summary>The error that lost the response, if it was an error rather than a <c>504</c>.</summary>
    public Exception? Cause { get; } = cause;
}

/// <summary>
/// A write batch never left, e.g. no access token could be acquired: SharePoint carried out none of it, so its changes
/// were not sent and can be sent again.
/// </summary>
internal sealed class WriteBatchNotSentException(Exception cause) : Exception($"The write batch was not sent: {cause.Message}", cause)
{
    /// <summary>Why it was not sent; also the <see cref="Exception.InnerException"/>.</summary>
    public Exception Cause { get; } = cause;
}
