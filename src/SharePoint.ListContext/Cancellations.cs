namespace SharePoint.Lists;

internal static class Cancellations
{
    /// <summary>
    /// Whether an error is the cancellation this token asked for, and not that something gave up by itself, such as a request that
    /// timed out. That may carry no token, and a caller may have given none, so that the two are equal says nothing alone.
    /// </summary>
    public static bool Caused(this CancellationToken token, Exception error) =>
        token.IsCancellationRequested && error is OperationCanceledException cancelled && cancelled.CancellationToken == token;
}
