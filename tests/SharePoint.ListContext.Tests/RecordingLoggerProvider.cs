using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Tests;

/// <summary>Records every log entry, at every level, with its category, formatted message and event id.</summary>
internal sealed class RecordingLoggerProvider : ILoggerProvider
{
    public List<(LogLevel Level, string Category, string Message, EventId EventId)> Entries { get; } = [];

    /// <summary>The Query Plan that was logged, of the one query that ran.</summary>
    public string QueryPlan => Assert.Single(Entries, entry => entry.Level == LogLevel.Debug).Message;

    public ILogger CreateLogger(string categoryName) => new Logger(this, categoryName);

    public void Dispose()
    {
    }

    private sealed class Logger(RecordingLoggerProvider provider, string category) : ILogger
    {
        public IDisposable? BeginScope<TState>(TState state)
            where TState : notnull => null;

        public bool IsEnabled(LogLevel logLevel) => true;

        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter) =>
            provider.Entries.Add((logLevel, category, formatter(state, exception), eventId));
    }
}
