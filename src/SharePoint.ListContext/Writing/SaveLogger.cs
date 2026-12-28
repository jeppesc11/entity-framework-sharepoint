using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Writing;

/// <summary>
/// The application's logger as a save writes to it: if that throws, as when its disk is full, the line is lost, and not the save. .NET's own loggers do not throw, but an application may have
/// one that does. Its error would take the place of what the save tells of each change, though what was saved has left the queue, and nothing else says which that was.
/// </summary>
/// <param name="logger">The application's logger.</param>
internal sealed class SaveLogger(ILogger logger) : ILogger
{
    public IDisposable? BeginScope<TState>(TState state)
        where TState : notnull => logger.BeginScope(state);

    public bool IsEnabled(LogLevel logLevel)
    {
        try
        {
            return logger.IsEnabled(logLevel);
        }
        catch (Exception)
        {
            return false;
        }
    }

    public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
    {
        try
        {
            logger.Log(logLevel, eventId, state, exception, formatter);
        }
        catch (Exception)
        {
            // There is nowhere left to tell of it.
        }
    }
}
