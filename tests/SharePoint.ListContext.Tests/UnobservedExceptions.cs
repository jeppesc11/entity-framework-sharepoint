namespace SharePoint.Lists.Tests;

/// <summary>
/// The exceptions of tasks that nobody has looked at by the time that they are collected. .NET reports them with <see cref="TaskScheduler.UnobservedTaskException"/>, on which an application
/// may act.
/// </summary>
internal static class UnobservedExceptions
{
    /// <summary>Whether something leaves an exception of this type behind. The type has to be a test's own, since others run meanwhile.</summary>
    /// <param name="work">Does it, in a method of its own, so that nothing keeps its tasks once it has returned.</param>
    public static async Task<bool> AreLeftByAsync<TException>(Func<Task> work)
        where TException : Exception
    {
        var reported = false;
        void Note(object? sender, UnobservedTaskExceptionEventArgs unobserved) => reported |= unobserved.Exception.InnerException is TException;

        TaskScheduler.UnobservedTaskException += Note;
        try
        {
            await work();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        finally
        {
            TaskScheduler.UnobservedTaskException -= Note;
        }

        return reported;
    }
}
