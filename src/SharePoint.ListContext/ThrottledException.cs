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
/// If SharePoint is only slow to answer, a query throws a <see cref="TimeoutException"/> instead. Neither is an <see cref="OperationCanceledException"/>, which says that the
/// caller has cancelled.
/// </para>
/// </remarks>
public sealed class ThrottledException : Exception
{
    /// <param name="host">The host that the request was for.</param>
    /// <param name="reason">Why it was given up, and which setting decides that.</param>
    /// <param name="retryAfter">How long SharePoint still asks to wait, if it does.</param>
    /// <param name="innerException">What PnP.Core threw, if it says anything of what happened.</param>
    internal ThrottledException(string host, string reason, TimeSpan? retryAfter, Exception? innerException)
        : base(MessageFor(host, reason, retryAfter), innerException)
    {
        RetryAfter = retryAfter;
    }

    /// <summary>How long SharePoint still asked to wait when the request was given up; <c>null</c> if it did not say, or asked for no more.</summary>
    public TimeSpan? RetryAfter { get; }

    private static string MessageFor(string host, string reason, TimeSpan? retryAfter) =>
        $"SharePoint throttles the application. A request to {host} had to wait, and was given up: {reason}" +
        (retryAfter is { } wait ? $" SharePoint asks to wait {Math.Ceiling(wait.TotalSeconds):0} seconds more." : "");
}
