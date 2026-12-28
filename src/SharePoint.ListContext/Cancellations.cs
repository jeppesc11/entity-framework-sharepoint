namespace SharePoint.Lists;

/// <summary>What there is to know of callers that cancel, and of the work that goes on without them.</summary>
internal static class Cancellations
{
    /// <summary>
    /// Whether an error is the cancellation this token asked for, and not that something gave up by itself, such as a request that
    /// timed out. That may carry no token, and a caller may have given none, so that the two are equal says nothing alone.
    /// </summary>
    public static bool Caused(this CancellationToken token, Exception error) =>
        token.IsCancellationRequested && error is OperationCanceledException cancelled && cancelled.CancellationToken == token;

    /// <summary>
    /// What comes of work that may go on without its caller, who is let go at once when they cancel, and is told that they have cancelled, also if the work ends at the same moment: an error
    /// would say that something is wrong, and an answer that nobody has cancelled.
    /// </summary>
    public static async Task<T> UnlessCancelled<T>(this Task<T> work, CancellationToken cancellationToken)
    {
        try
        {
            var answer = await work.Observed().WaitAsync(cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            return answer;
        }
        catch (Exception) when (cancellationToken.IsCancellationRequested)
        {
            throw new OperationCanceledException(cancellationToken);
        }
    }

    /// <summary>
    /// Looks at what goes wrong with work that may go on without its caller. If everybody has stopped waiting for it by then, it would be reported to the
    /// application as unobserved.
    /// </summary>
    public static Task<T> Observed<T>(this Task<T> work)
    {
        _ = work.ContinueWith(
            failed => failed.Exception,
            CancellationToken.None,
            TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
        return work;
    }
}
