namespace SharePoint.Lists;

/// <summary>
/// SharePoint throttles the application, and a request was given up: with the waits it took longer than the time limit for a request, or SharePoint refused it as often as PnP.Core
/// tries. A query throws it, and so does whatever else only reads. A save has it as the <see cref="Exception.InnerException"/> of its <see cref="SaveChangesException"/>, and what it
/// did not save is still registered.
/// </summary>
/// <remarks>
/// <para>
/// The limit is PnP.Core's <c>options.HttpRequests.Timeout</c> in <c>AddPnPCore</c>: 100 seconds, unless the application sets another. It is for one request, with all its tries and
/// the waits between them, and a query may take several.
/// </para>
/// <para>
/// PnP.Core also holds requests back by itself, once SharePoint has said that little is left of what it allows the application, whichever tenant has said so. The message tells which of
/// the two it was.
/// </para>
/// <para>
/// If SharePoint is only slow to answer, a query throws a <see cref="TimeoutException"/> instead. Neither is an <see cref="OperationCanceledException"/>, which says that the
/// caller has cancelled.
/// </para>
/// </remarks>
public sealed class ThrottledException : Exception
{
    /// <summary>Makes what a query throws, or what a <see cref="SaveChangesException"/> has as its <see cref="Exception.InnerException"/>, for an application's own tests.</summary>
    /// <param name="retryAfter">How long SharePoint still asks to wait; <c>null</c> if it does not say.</param>
    /// <param name="innerException">What caused it, if anything.</param>
    public ThrottledException(TimeSpan? retryAfter = null, Exception? innerException = null)
        : base(MessageFor("A request was given up.", retryAfter), innerException)
    {
        RetryAfter = retryAfter;
    }

    private ThrottledException(string message, TimeSpan? retryAfter, Exception? innerException)
        : base(message, innerException)
    {
        RetryAfter = retryAfter;
    }

    /// <summary>The host of a request has refused it, or another one, and had it wait.</summary>
    /// <param name="host">The host that the request was for.</param>
    /// <param name="reason">Why it was given up, and which setting decides that.</param>
    /// <param name="isOutOfTime">Whether its time was up, and not its tries.</param>
    /// <param name="retryAfter">How long SharePoint still asks to wait, if it does.</param>
    /// <param name="innerException">What PnP.Core threw, if it says anything of what happened.</param>
    internal static ThrottledException Refused(string host, string reason, bool isOutOfTime, TimeSpan? retryAfter, Exception? innerException) =>
        new(MessageFor($"A request to {host} had to wait, and was given up: {reason}", retryAfter), retryAfter, innerException) { IsOutOfTime = isOutOfTime };

    /// <summary>PnP.Core has held a request back by itself, so nothing is known of its host.</summary>
    /// <param name="host">The host that the request was for.</param>
    /// <param name="reason">Why it was given up, and which setting decides that.</param>
    /// <param name="innerException">What PnP.Core threw, if it says anything of what happened.</param>
    internal static ThrottledException HeldBack(string host, string reason, Exception? innerException) =>
        new(
            $"A request to {host} was given up before it was sent: {reason} PnP.Core holds requests back once SharePoint has said that little is left of what it allows the application. It " +
            "does so for all hosts together, so another tenant may have said it. options.HttpRequests.RateLimiterMinimumCapacityLeft in AddPnPCore sets how little that is.",
            retryAfter: null,
            innerException);

    /// <summary>How long SharePoint still asked to wait when the request was given up; <c>null</c> if it did not say, or asked for no more.</summary>
    public TimeSpan? RetryAfter { get; }

    /// <summary>Whether the request took all the time that it had, so that the next one may do the same.</summary>
    internal bool IsOutOfTime { get; private init; }

    private static string MessageFor(string whatHappened, TimeSpan? retryAfter) =>
        $"SharePoint throttles the application. {whatHappened}" +
        (retryAfter is { } wait ? $" SharePoint asks to wait {Math.Ceiling(wait.TotalSeconds):0} seconds more." : "");
}
