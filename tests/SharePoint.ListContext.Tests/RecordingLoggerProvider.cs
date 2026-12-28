using System.Text.RegularExpressions;
using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Tests;

/// <summary>Records every log entry, at every level, with its category, its event id, and what a console would show of it: the formatted message, and the exception if it has one.</summary>
internal sealed partial class RecordingLoggerProvider : ILoggerProvider
{
    public List<(LogLevel Level, string Category, string Message, EventId EventId)> Entries { get; } = [];

    /// <summary>The Query Plan that was logged, of the one query that ran.</summary>
    public string QueryPlan => Assert.Single(Entries, entry => entry.Level == LogLevel.Debug).Message;

    /// <summary>The line of each query that has ended, without its Site and the time that it took, which is another every time.</summary>
    public IEnumerable<string> Queries =>
        Entries.Where(entry => entry is { Category: "SharePoint.Lists.Query", Level: not LogLevel.Debug }).Select(entry => SiteAndTime().Replace(entry.Message, ""));

    public ILogger CreateLogger(string categoryName) => new Logger(this, categoryName);

    public void Dispose()
    {
    }

    [GeneratedRegex(@" on Site \S+| (in|after) \d+ ms")]
    private static partial Regex SiteAndTime();

    private sealed class Logger(RecordingLoggerProvider provider, string category) : ILogger
    {
        public IDisposable? BeginScope<TState>(TState state)
            where TState : notnull => null;

        public bool IsEnabled(LogLevel logLevel) => true;

        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter) =>
            provider.Entries.Add((logLevel, category, $"{formatter(state, exception)}{(exception is null ? "" : $"{Environment.NewLine}{exception}")}", eventId));
    }
}
