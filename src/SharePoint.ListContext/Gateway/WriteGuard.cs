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
/// <remarks>
/// The application's own code runs in the flow too, such as a sign-in, an HTTP handler and a logger, and what it sends over PnP.Core comes by the same handlers. So a request is the
/// batch only if it says what the batch does (<see cref="IsForAsync"/>).
/// </remarks>
internal sealed partial class WriteScope : IDisposable
{
    private static readonly AsyncLocal<WriteScope?> Latest = new();

    private readonly long _begun = Stopwatch.GetTimestamp();
    private int _unrefused;
    private (HttpStatusCode? Refusal, string? RequestId) _before;
    private volatile bool _ended;

    private readonly IReadOnlyList<RestRequest> _requests;

    private WriteScope(IReadOnlyList<RestRequest> requests) => _requests = requests;

    /// <summary>The write being sent in this async flow, if any.</summary>
    public static WriteScope? Current => Latest.Value is { _ended: false } write ? write : null;

    /// <summary>How long ago sending the batch began, with every attempt and the waits between them.</summary>
    public TimeSpan Elapsed => Stopwatch.GetElapsedTime(_begun);

    /// <summary>How many times the batch was sent: more than once only after refusals. An attempt that no connection could be made for does not count.</summary>
    public int Attempts { get; private set; }

    /// <summary>Whether the latest attempt was kept from leaving, since it did not have the versions that PnP.Core was given.</summary>
    public bool IsHeldBack { get; private set; }

    /// <summary>
    /// Whether SharePoint may have carried out the batch: an attempt left and was not refused. When an error follows, the
    /// batch's outcome is unknown.
    /// </summary>
    public bool MayHaveBeenCarriedOut => _unrefused > 0;

    /// <summary>The status of the latest refusal, if the latest attempt was refused.</summary>
    public HttpStatusCode? Refusal { get; private set; }

    /// <summary>The id that SharePoint gave the latest attempt, by which Microsoft's support can find it; <c>null</c> until it is answered, and if the answer has none.</summary>
    public string? RequestId { get; private set; }

    /// <summary>
    /// The status of each answer in the response, in the order of the requests: fewer than there were requests if the response was
    /// cut short, and none if it was not SharePoint's, e.g. a proxy's page. If fewer came in a response that <see cref="IsComplete"/>, nothing tells whose they are.
    /// </summary>
    public IReadOnlyList<HttpStatusCode> Answers { get; private set; } = [];

    /// <summary>Whether the response came to its end, with the line that closes the last answer. One that was cut short on its way has none.</summary>
    public bool IsComplete { get; private set; }

    /// <summary>Marks the rest of the calling async flow as sending a write batch.</summary>
    /// <param name="requests">The requests of the batch as PnP.Core was given them, in their order.</param>
    public static WriteScope Begin(IReadOnlyList<RestRequest> requests) => Latest.Value = new WriteScope(requests);

    /// <summary>
    /// Whether a request in this flow is the batch, and not one of the application's. The object says nothing of that: PnP.Core makes it, and an HTTP handler may send a copy.
    /// </summary>
    public async Task<bool> IsForAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
        request.Method == HttpMethod.Post &&
        request.RequestUri?.AbsolutePath.EndsWith("/$batch", StringComparison.OrdinalIgnoreCase) == true &&
        RequestsInBatch.AreAllAmong(await BodyOfAsync(request, cancellationToken).ConfigureAwait(false), _requests);

    /// <summary>An attempt is about to leave.</summary>
    /// <exception cref="WriteOutcomeUnknownException">The batch was sent before and not refused: it must not be resent.</exception>
    /// <exception cref="InvalidOperationException">The batch does not have the versions that PnP.Core was given: it must not be sent.</exception>
    internal async Task SendingAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (Attempts > 0 && Refusal is null)
        {
            throw new WriteOutcomeUnknownException(
                $"A write batch to {request.RequestUri} was about to be resent although SharePoint did not refuse it: whether " +
                "SharePoint carried it out is unknown, and it is not resent.");
        }

        if (_requests.Any(sent => VersionsSent.IsVersion(sent.IfMatch)) && !VersionsSent.AreIn(await BodyOfAsync(request, cancellationToken).ConfigureAwait(false), _requests))
        {
            IsHeldBack = true;
            throw VersionsSent.Missing(request.RequestUri);
        }

        Attempts++;
        _before = (Refusal, RequestId);
        Refusal = null;
        RequestId = null;
        _unrefused++;
    }

    /// <summary>The body, which stays buffered, so it is sent as it was read.</summary>
    private static async Task<string> BodyOfAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
        request.Content is { } content ? await content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false) : "";

    /// <summary>SharePoint refused the attempt before doing anything: it may be resent.</summary>
    internal void Refused(HttpStatusCode status)
    {
        _unrefused--;
        Refusal = status;
    }

    /// <summary>There was no connection for the attempt to leave by, so all is as it was before it: the batch may be sent.</summary>
    internal void NeverLeft()
    {
        _unrefused--;
        Attempts--;
        (Refusal, RequestId) = _before;
    }

    /// <summary>The first of a response arrived, whatever it says.</summary>
    internal void Answering(HttpResponseMessage response) =>
        RequestId = response.Headers.TryGetValues("SPRequestGuid", out var ids) ? ids.FirstOrDefault() : null;

    /// <summary>A response arrived, with this body.</summary>
    internal void Answered(string body)
    {
        Answers = StatusLine().Matches(body)
            .Select(line => (HttpStatusCode)int.Parse(line.Groups["status"].ValueSpan, CultureInfo.InvariantCulture))
            .ToList();
        IsComplete = LastLine().IsMatch(body);
    }

    /// <summary>The first line of each answer in a batch's response. No JSON has a line like it, since a line break in a value is escaped.</summary>
    [GeneratedRegex(@"^HTTP/1\.1 (?<status>\d{3})\b", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex StatusLine();

    /// <summary>The line that ends a batch's response, e.g. <c>--batchresponse_1--</c>. The one between two answers has no hyphens after it.</summary>
    [GeneratedRegex(@"^--\S+--\s*\z", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex LastLine();

    /// <summary>
    /// Ends it wherever it has flowed to, and not only here, as <see cref="OwnRequestScope.Dispose"/> does. Otherwise, what the application starts in the meantime would have its own requests
    /// taken for the batch being sent again, and refused, for as long as it goes on.
    /// </summary>
    public void Dispose() => _ended = true;
}

/// <summary>
/// Keeps a write batch from leaving without the Item Versions that PnP.Core was given for it (<see cref="VersionsSent"/>), and
/// PnP.Core's retry handler from resending one that SharePoint may have carried out (ADR 0005): a resent Add can create a duplicate. It sits inside the retry handler, so it sees every attempt. Inside a <see cref="WriteScope"/>, a failed send
/// and an answer that does not tell what SharePoint did, such as a <c>504</c>, become a <see cref="WriteOutcomeUnknownException"/>, and a
/// send that a time limit ended a <see cref="TimeoutException"/>, neither of which the retry handler retries; a refusal passes through, so
/// the retry handler resends it after the Throttle Gate, and so does the error of a connection that could not be made. Any
/// other request passes untouched: reads keep PnP.Core's retries.
/// </summary>
/// <param name="limit">PnP.Core's time limit, for what the error says of it.</param>
internal sealed class WriteGuardHandler(TimeLimit limit) : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (WriteScope.Current is not { } scope || !await scope.IsForAsync(request, cancellationToken).ConfigureAwait(false))
        {
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }

        await scope.SendingAsync(request, cancellationToken).ConfigureAwait(false);
        HttpResponseMessage response;
        try
        {
            response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
            scope.Answering(response);
            if (response.IsSuccessStatusCode)
            {
                // Read here, so that a connection lost half-way through the response loses it as one lost before it does. It stays
                // buffered for PnP.Core.
                scope.Answered(await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false));
            }
        }
        catch (HttpRequestException error) when (IsUnconnected(error))
        {
            // PnP.Core's retry handler may try again, as it does for a query.
            scope.NeverLeft();
            throw;
        }
        catch (Exception lost)
        {
            throw NoResponse(request, scope, lost, cancellationToken);
        }

        if (IsRefusal(response))
        {
            scope.Refused(response.StatusCode);
            return response;
        }

        // Any error but these passes: PnP.Core does not resend the batch for it, and its exception has SharePoint's reason.
        if (response.StatusCode is HttpStatusCode.RequestTimeout or HttpStatusCode.ServiceUnavailable or HttpStatusCode.GatewayTimeout)
        {
            var answer = $"{(int)response.StatusCode} {response.ReasonPhrase}".TrimEnd();
            response.Dispose();
            throw new WriteOutcomeUnknownException(
                $"The write batch to {request.RequestUri} was answered with {answer}, which does not tell what SharePoint did: whether it carried the batch " +
                "out is unknown, and it is not resent.",
                answer: new SharePointAnswer((int)response.StatusCode, null, scope.RequestId));
        }

        return response;
    }

    /// <summary>
    /// Whether SharePoint refused the batch before it did anything, since it throttles the application. Its own 429 and 503 both have a <c>Retry-After</c>, by Microsoft's
    /// documentation. A 503 without one may be that of a gateway on the way, which answers so too when it loses the connection after it has passed the batch on.
    /// </summary>
    private static bool IsRefusal(HttpResponseMessage response) =>
        response.StatusCode == HttpStatusCode.TooManyRequests ||
        (response.StatusCode == HttpStatusCode.ServiceUnavailable && response.Headers.RetryAfter is not null);

    /// <summary>
    /// Whether a request failed since no connection could be made. .NET sends nothing before it has one. An error of a connection that was there is of another kind, and may come after
    /// SharePoint has got the batch.
    /// </summary>
    private static bool IsUnconnected(HttpRequestException error) =>
        error.HttpRequestError is HttpRequestError.NameResolutionError or HttpRequestError.ConnectionError or HttpRequestError.SecureConnectionError or HttpRequestError.ProxyTunnelError;

    /// <summary>
    /// What to throw for a batch that got no response. The error that lost it is not the inner exception: the retry handler resends when the innermost one is a
    /// <c>SocketException</c>.
    /// </summary>
    /// <remarks>
    /// A time limit ends in a <c>SocketException</c> too, which speaks of an aborted I/O operation, and not of a limit. What tells is that the request was cancelled
    /// from outside. Nothing else does that, unless a context factory of the application's own gives PnP.Core a token: the library gives it none.
    /// </remarks>
    private Exception NoResponse(HttpRequestMessage request, WriteScope scope, Exception lost, CancellationToken cancellationToken) =>
        cancellationToken.IsCancellationRequested
            ? new TimeoutException(
                $"The write batch to {request.RequestUri} got no response: {limit.Ended(scope.Elapsed)} Whether SharePoint carried the batch out is unknown, " +
                "and it is not resent.")
            : new WriteOutcomeUnknownException(
                $"The write batch to {request.RequestUri} got no response, and failed after {scope.Elapsed.TotalSeconds:0} seconds ({Describe(lost)}): whether " +
                "SharePoint carried it out is unknown, and it is not resent.",
                lost,
                scope.RequestId is { } id ? new SharePointAnswer(null, null, id) : null);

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
/// Whether SharePoint carried out a write batch, or some of its writes, is unknown: an Unknown Outcome. The response never
/// arrived, or it does not tell. The <see cref="Exception.InnerException"/> is deliberately empty, so PnP.Core's retry handler does
/// not resend the batch on a socket error; the error that lost the response is <see cref="Cause"/>.
/// </summary>
internal sealed class WriteOutcomeUnknownException(string message, Exception? cause = null, SharePointAnswer? answer = null) : Exception(message)
{
    /// <summary>The answer that does not tell, or as much as is known of the one that was lost on its way; <c>null</c> if none came.</summary>
    public SharePointAnswer? Answer { get; } = answer;

    /// <summary>The error that lost the response, if there was one and not an answer that does not tell.</summary>
    public Exception? Cause { get; } = cause;
}

/// <summary>
/// A write batch never left, e.g. no access token could be acquired, no connection could be made, or it was held back (<see cref="WriteScope.IsHeldBack"/>): SharePoint carried out none
/// of it, so its changes were not sent and can be sent again.
/// </summary>
internal sealed class WriteBatchNotSentException(Exception cause) : Exception($"The write batch was not sent: {cause.Message}", cause)
{
    /// <summary>Why it was not sent; also the <see cref="Exception.InnerException"/>.</summary>
    public Exception Cause { get; } = cause;
}
