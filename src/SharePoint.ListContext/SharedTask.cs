using System.Diagnostics.CodeAnalysis;

namespace SharePoint.Lists;

/// <summary>
/// Work several callers need and that is done once. It starts when the first of them waits for it and belongs to none of them,
/// so a caller that is cancelled only stops waiting. Work that fails takes itself out of where it is kept before anyone sees it
/// fail, so a failure is never kept: the next caller starts the work again. It runs in the flow of the one it was made for, though
/// another may be quicker to start it: the application may tell by an <see cref="AsyncLocal{T}"/> whom it signs in, as by ASP.NET
/// Core's <c>IHttpContextAccessor</c>.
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
    public SharedTask(Func<SharedTask<T>, Task<T>> start, Action<SharedTask<T>> forget)
    {
        var flow = ExecutionContext.Capture();
        _work = new Lazy<Task<T>>(() => RunAsync(flow, start, forget).Observed());
    }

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

    private async Task<T> RunAsync(ExecutionContext? flow, Func<SharedTask<T>, Task<T>> start, Action<SharedTask<T>> forget)
    {
        if (flow is not null)
        {
            ExecutionContext.Restore(flow); // In here only: whoever calls an async method has their own back when it returns.
        }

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
}

/// <summary>How callers share work that is kept.</summary>
internal static class SharedTask
{
    /// <summary>
    /// How many times a caller waits for another's work in vain before it does its own. Once is too few: if SharePoint fails for everybody, hundreds of callers would each send
    /// requests at once.
    /// </summary>
    private const int MostInVain = 2;

    /// <summary>
    /// How many times the caller has done so. It goes along in the flow, since what it asks for itself may need something that is shared too: finding the Lists of a Site takes that the
    /// Site is open.
    /// </summary>
    private static readonly AsyncLocal<int> WaitedInVain = new();

    /// <inheritdoc cref="WaitAsync{T}(Func{ValueTuple{SharedTask{T}, bool}}, Func{Task{T}}, Func{T, bool}, CancellationToken)" />
    public static Task<T> WaitAsync<T>(Func<(SharedTask<T> Work, bool IsOwn)> findOrKeep, Func<Task<T>> askAlone, CancellationToken cancellationToken) =>
        WaitAsync(findOrKeep, askAlone, _ => true, cancellationToken);

    /// <summary>
    /// The result of work that is kept for every List Context. It runs over the connections of the one that asked first, and as the user that one signs
    /// in as. So it may fail, or lack something, for what is wrong with that one alone: it was disposed, its Site refuses, or its user may not see what
    /// this caller's may. When another's will not do, this caller looks once more, and keeps work of its own, unless yet another was quicker. When that
    /// will not do either, it asks for itself, and waits for nobody.
    /// </summary>
    /// <param name="findOrKeep">Finds the work, or makes and keeps it. <c>IsOwn</c> tells which.</param>
    /// <param name="askAlone">Does the work for this caller alone, and keeps what comes of it for the others.</param>
    /// <param name="willDo">Whether another's result has what this caller needs.</param>
    /// <param name="cancellationToken">Ends the waiting, not the work.</param>
    public static async Task<T> WaitAsync<T>(
        Func<(SharedTask<T> Work, bool IsOwn)> findOrKeep, Func<Task<T>> askAlone, Func<T, bool> willDo, CancellationToken cancellationToken)
    {
        for (var inVain = WaitedInVain.Value; inVain < MostInVain; WaitedInVain.Value = ++inVain)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var (work, isOwn) = findOrKeep();
            try
            {
                var result = await work.WaitAsync(cancellationToken).ConfigureAwait(false);
                if (isOwn || willDo(result))
                {
                    return result;
                }
            }
            catch (Exception error) when (!isOwn && !cancellationToken.Caused(error))
            {
                // Another's, so it says nothing of what this caller would get.
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        return await askAlone().Observed().WaitAsync(cancellationToken).ConfigureAwait(false);
    }
}
