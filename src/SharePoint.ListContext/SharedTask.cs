using System.Diagnostics.CodeAnalysis;

namespace SharePoint.Lists;

/// <summary>
/// Work several callers need and that is done once. It starts when the first of them waits for it and belongs to none of them,
/// so a caller that is cancelled only stops waiting. Work that fails takes itself out of where it is kept before anyone sees it
/// fail, so a failure is never kept: the next caller starts the work again.
/// </summary>
/// <remarks>
/// Whoever keeps one waits for it at once, and looks before that whether it is cancelled already. None is then kept that nobody has
/// started: the work runs over the connections of the caller it was made for, which are gone once that one has given up.
/// </remarks>
/// <typeparam name="T">What the work gives.</typeparam>
internal sealed class SharedTask<T>
{
    private readonly Lazy<Task<T>> _work;

    /// <param name="start">Does the work. It is given this instance, to tell what is kept for it from what has replaced it.</param>
    /// <param name="forget">Takes this instance out of where it is kept, unless something else has replaced it there.</param>
    public SharedTask(Func<SharedTask<T>, Task<T>> start, Action<SharedTask<T>> forget) =>
        _work = new Lazy<Task<T>>(() => Observed(RunAsync(start, forget)));

    /// <summary>Work that is done already.</summary>
    /// <param name="result">What it gave.</param>
    public SharedTask(T result) => _work = new Lazy<Task<T>>(Task.FromResult(result));

    /// <summary>Waits for the result, starting the work if nobody has.</summary>
    public Task<T> WaitAsync(CancellationToken cancellationToken) => _work.Value.WaitAsync(cancellationToken);

    /// <summary>The result, if the work is done. It neither starts the work nor waits for it.</summary>
    public bool TryGetResult([MaybeNullWhen(false)] out T result)
    {
        if (_work is { IsValueCreated: true, Value: { IsCompletedSuccessfully: true } done })
        {
            result = done.Result;
            return true;
        }

        result = default;
        return false;
    }

    /// <summary>
    /// Gives <paramref name="use"/> the result: at once if the work is done, otherwise as soon as it is, and never if it fails.
    /// It starts the work if nobody has, so whoever waits for it next cannot get a result <paramref name="use"/> never saw.
    /// </summary>
    public void WhenDone(Action<T> use)
    {
        if (TryGetResult(out var result))
        {
            use(result);
            return;
        }

        _ = _work.Value.ContinueWith(
            done => use(done.Result),
            CancellationToken.None,
            TaskContinuationOptions.OnlyOnRanToCompletion | TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
    }

    private async Task<T> RunAsync(Func<SharedTask<T>, Task<T>> start, Action<SharedTask<T>> forget)
    {
        try
        {
            return await start(this).ConfigureAwait(false);
        }
        catch
        {
            forget(this);
            throw;
        }
    }

    /// <summary>Looks at a failure, so that one every caller has stopped waiting for is not reported to the application as unobserved.</summary>
    private static Task<T> Observed(Task<T> work)
    {
        _ = work.ContinueWith(
            failed => failed.Exception,
            CancellationToken.None,
            TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
        return work;
    }
}
