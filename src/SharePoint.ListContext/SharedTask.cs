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
/// <para>
/// Whoever keeps one waits for it at once, and looks before that whether it is cancelled already. None is then kept that nobody has
/// started: the work runs over the connections of the caller it was made for, which are gone once that one has given up.
/// </para>
/// <para>
/// Whoever starts it does the first of it on their own thread, up to where it waits. A sign-in may block that thread, as one does that waits for a token with <c>.Result</c>. The others do
/// not wait in a lock for that, but as they wait for everything else, so they can be cancelled.
/// </para>
/// <para>
/// Once nobody waits any more, <see cref="NobodyWaits"/> tells the work so. It then ends if it has nothing to show for it yet, such as while somebody is asked to sign in who has closed the
/// window: the next caller has it start again, and is asked too. What SharePoint is at work on goes on, for whoever comes next.
/// </para>
/// </remarks>
/// <typeparam name="T">What the work gives.</typeparam>
internal sealed class SharedTask<T>
{
    /// <summary>
    /// What everybody waits for. They go on each by themselves, and not one after another on the thread that has the result: the next thing that one of them does may be to block it, as in a
    /// sign-in of their own.
    /// </summary>
    private readonly TaskCompletionSource<T> _done = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private readonly Action _giveUp;

    /// <summary>What starts the work, until somebody has.</summary>
    private Func<Task>? _start;

    /// <summary>Takes this instance out of where it is kept, until the work has come to something. After that it would only keep in memory whom the work was done for.</summary>
    private Action<SharedTask<T>>? _forget;

    private int _waiting;

    /// <param name="start">Does the work. It is given this instance, to tell what is kept for it from what has replaced it.</param>
    /// <param name="forget">Takes this instance out of where it is kept, unless something else has replaced it there.</param>
    public SharedTask(Func<SharedTask<T>, Task<T>> start, Action<SharedTask<T>> forget)
    {
        var flow = ExecutionContext.Capture();
        var nobodyWaits = new CancellationTokenSource(); // Without a timer it holds nothing to release.
        (NobodyWaits, _giveUp) = (nobodyWaits.Token, nobodyWaits.Cancel);
        (_start, _forget) = (() => RunAsync(flow, start), forget);
        _ = _done.Task.Observed();
    }

    /// <summary>Work that is done already.</summary>
    /// <param name="result">What it gave.</param>
    public SharedTask(T result)
    {
        _giveUp = () => { };
        _done.SetResult(result);
    }

    /// <summary>Cancelled once every caller has stopped waiting before the work was done.</summary>
    public CancellationToken NobodyWaits { get; }

    /// <summary>Whether the work ended since nobody waited for it any more, just before this caller came. That says nothing of the work, so the caller looks for another.</summary>
    /// <param name="error">What it ended with.</param>
    /// <param name="caller">The caller's token.</param>
    public bool WasGivenUpBefore(Exception error, CancellationToken caller) =>
        error is OperationCanceledException && NobodyWaits.IsCancellationRequested && !caller.IsCancellationRequested;

    /// <summary>Waits for the result, starting the work if nobody has.</summary>
    public Task<T> WaitAsync(CancellationToken cancellationToken) => WaitAsync(Timeout.InfiniteTimeSpan, cancellationToken);

    /// <summary>Waits for the result, starting the work if nobody has, but not for longer than this. Work that has taken longer is not kept for the next caller either.</summary>
    /// <exception cref="TimeoutException">It has.</exception>
    public async Task<T> WaitAsync(TimeSpan longest, CancellationToken cancellationToken)
    {
        var hasLeft = 0;
        Interlocked.Increment(ref _waiting);
        try
        {
            // The caller leaves the moment that the token is cancelled, and not once this method goes on. By the time that they hear of it, this work, and all that it waits for itself, then
            // knows whether anybody is left.
            using var leaves = cancellationToken.Register(Leave);
            return await Started().WaitAsync(longest, cancellationToken).ConfigureAwait(false);
        }
        catch (TimeoutException) when (!_done.Task.IsCompleted)
        {
            _forget?.Invoke(this);
            throw;
        }
        finally
        {
            Leave();
        }

        void Leave()
        {
            if (Interlocked.Exchange(ref hasLeft, 1) == 0 && Interlocked.Decrement(ref _waiting) == 0 && !_done.Task.IsCompleted)
            {
                _giveUp();
            }
        }
    }

    /// <summary>The result, if the work is done. It neither starts the work nor waits for it.</summary>
    public bool TryGetResult([MaybeNullWhen(false)] out T result)
    {
        if (_done.Task.IsCompletedSuccessfully)
        {
            result = _done.Task.Result;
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

        _ = Started().ContinueWith(
            done => use(done.Result),
            CancellationToken.None,
            TaskContinuationOptions.OnlyOnRanToCompletion | TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
    }

    private Task<T> Started()
    {
        _ = Interlocked.Exchange(ref _start, null)?.Invoke();
        return _done.Task;
    }

    private async Task RunAsync(ExecutionContext? flow, Func<SharedTask<T>, Task<T>> start)
    {
        if (flow is not null)
        {
            ExecutionContext.Restore(flow); // In here only: whoever calls an async method has their own back when it returns.
        }

        try
        {
            var result = await start(this).ConfigureAwait(false);
            _forget = null;
            _done.SetResult(result);
        }
        catch (Exception error)
        {
            _forget!(this);
            _done.SetException(error);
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

    /// <inheritdoc cref="WaitAsync{T}(Func{ValueTuple{SharedTask{T}, bool}}, Func{Task{T}}, Func{T, bool}, TimeSpan, CancellationToken)" />
    public static Task<T> WaitAsync<T>(
        Func<(SharedTask<T> Work, bool IsOwn)> findOrKeep, Func<Task<T>> askAlone, TimeSpan longest, CancellationToken cancellationToken) =>
        WaitAsync(findOrKeep, askAlone, _ => true, longest, cancellationToken);

    /// <summary>
    /// The result of work that is kept for every List Context. It runs over the connections of the one that asked first, and as the user that one signs
    /// in as. So it may fail, or lack something, for what is wrong with that one alone: it was disposed, its Site refuses, or its user may not see what
    /// this caller's may. When another's will not do, this caller looks once more, and keeps work of its own, unless yet another was quicker. When that
    /// will not do either, it asks for itself, and waits for nobody.
    /// Nor may it ever end, if that one never signs in: no request is sent before that, so no time limit holds for it. So nobody waits for another's for longer than a request may take.
    /// One's own has no limit, since somebody may be typing a password.
    /// </summary>
    /// <param name="findOrKeep">Finds the work, or makes and keeps it. <c>IsOwn</c> tells which.</param>
    /// <param name="askAlone">Does the work for this caller alone, and keeps what comes of it for the others.</param>
    /// <param name="willDo">Whether another's result has what this caller needs.</param>
    /// <param name="longest">How long to wait for another's work.</param>
    /// <param name="cancellationToken">Ends the waiting, and the work only if nobody else waits for it (<see cref="SharedTask{T}.NobodyWaits"/>).</param>
    public static async Task<T> WaitAsync<T>(
        Func<(SharedTask<T> Work, bool IsOwn)> findOrKeep, Func<Task<T>> askAlone, Func<T, bool> willDo, TimeSpan longest, CancellationToken cancellationToken)
    {
        using var inVain = WaitsInVain.Begin();
        while (inVain.Count < MostInVain)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var (work, isOwn) = findOrKeep();
            try
            {
                var result = await work.WaitAsync(isOwn ? Timeout.InfiniteTimeSpan : longest, cancellationToken).ConfigureAwait(false);
                if (isOwn || willDo(result))
                {
                    return result;
                }
            }
            catch (Exception error) when (work.WasGivenUpBefore(error, cancellationToken))
            {
                continue;
            }
            catch (Exception error) when (!isOwn && !cancellationToken.Caused(error))
            {
                // Another's, so it says nothing of what this caller would get.
            }

            inVain.CountOne();
        }

        cancellationToken.ThrowIfCancellationRequested();
        return await askAlone().UnlessCancelled(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// How many times a caller has waited in vain. It goes along in the flow, since what the caller asks for itself may need something that is shared too: finding the Lists of a Site takes
    /// that the Site is open. It ends with the waiting: what the application has started meanwhile has waited for nobody.
    /// </summary>
    private sealed class WaitsInVain : FlowMark<WaitsInVain>, IDisposable
    {
        private WaitsInVain(int count) => Count = count;

        public int Count { get; private set; }

        /// <summary>Goes on from what the calling async flow has waited in vain already.</summary>
        public static WaitsInVain Begin() => new(Current?.Count ?? 0);

        /// <summary>Counts one more, for the rest of the calling async flow too.</summary>
        public void CountOne()
        {
            Count++;
            Mark();
        }

        public void Dispose() => End();
    }
}
