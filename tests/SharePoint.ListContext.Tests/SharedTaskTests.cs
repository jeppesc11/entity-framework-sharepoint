using System.Runtime.CompilerServices;

namespace SharePoint.Lists.Tests;

/// <summary>Work shared between callers, beyond what those that keep it test: the metadata cache, the connections and the templates.</summary>
public sealed class SharedTaskTests
{
    /// <summary>An application may act on <see cref="TaskScheduler.UnobservedTaskException"/>, and can do nothing about this one.</summary>
    [Fact]
    public async Task A_failure_that_every_caller_has_stopped_waiting_for_is_not_reported_as_unobserved()
    {
        var reported = false;
        void Note(object? sender, UnobservedTaskExceptionEventArgs unobserved) =>
            reported |= unobserved.Exception.InnerException is GivenUpException;

        TaskScheduler.UnobservedTaskException += Note;
        try
        {
            await FailAfterItsOnlyCallerGaveUpAsync();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        finally
        {
            TaskScheduler.UnobservedTaskException -= Note;
        }

        Assert.False(reported);
    }

    /// <summary>In a method of its own, so that nothing keeps the work once it has returned.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task FailAfterItsOnlyCallerGaveUpAsync()
    {
        var work = new TaskCompletionSource<int>();
        var forgotten = new TaskCompletionSource();
        var shared = new SharedTask<int>(_ => work.Task, _ => forgotten.SetResult());
        using var cancellation = new CancellationTokenSource();
        var waiting = shared.WaitAsync(cancellation.Token);

        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waiting);
        work.SetException(new GivenUpException());
        await forgotten.Task;
    }

    private sealed class GivenUpException : Exception;
}
