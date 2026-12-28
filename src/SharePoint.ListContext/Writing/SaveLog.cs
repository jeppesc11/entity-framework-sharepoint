using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Writing;

/// <summary>
/// What a save writes to the log: at Debug level, for one Site, each batch, and each change with its outcome, sent or not; at Information level, that it has
/// nothing to save. Never a column's value, nor SharePoint's error message, which may quote one.
/// </summary>
/// <param name="logger">The logger.</param>
/// <param name="site">The Site.</param>
/// <param name="batches">Every batch of the Site's save, in the order they are sent.</param>
internal sealed class SaveLog(ILogger logger, Uri site, IReadOnlyList<IReadOnlyList<PlannedChange>> batches)
{
    private static readonly Action<ILogger, int, int, Uri, int, string, Exception?> SendingBatch =
        LoggerMessage.Define<int, int, Uri, int, string>(
            LogLevel.Debug,
            new EventId(2, "SendingWriteBatch"),
            "Sending write batch {Batch} of {Batches} to Site {Site}: {Count} changes ({Changes})");

    private static readonly Action<ILogger, int, int, Uri, string, Exception?> SentBatch =
        LoggerMessage.Define<int, int, Uri, string>(
            LogLevel.Debug,
            new EventId(3, "SentWriteBatch"),
            "Write batch {Batch} of {Batches} to Site {Site} came back:" + Environment.NewLine + "{Outcomes}");

    private static readonly Action<ILogger, int, int, Uri, string, string, Exception?> LostBatch =
        LoggerMessage.Define<int, int, Uri, string, string>(
            LogLevel.Debug,
            new EventId(4, "LostWriteBatch"),
            "Write batch {Batch} of {Batches} to Site {Site} got no response ({Reason}): its changes have an Unknown Outcome and are " +
            "not resent:" + Environment.NewLine + "{Outcomes}");

    private static readonly Action<ILogger, int, int, Uri, string, string, Exception?> UnsentBatch =
        LoggerMessage.Define<int, int, Uri, string, string>(
            LogLevel.Debug,
            new EventId(5, "UnsentWriteBatch"),
            "Write batch {Batch} of {Batches} to Site {Site} was not sent ({Reason}):" + Environment.NewLine + "{Outcomes}");

    private static readonly Action<ILogger, int, int, Uri, string, string, Exception?> SkippedBatch =
        LoggerMessage.Define<int, int, Uri, string, string>(
            LogLevel.Debug,
            new EventId(6, "SkippedWriteBatch"),
            "Write batch {Batch} of {Batches} to Site {Site} was not sent, since {Reason}:" + Environment.NewLine + "{Outcomes}");

    private static readonly Action<ILogger, string, Exception?> NothingRegistered =
        LoggerMessage.Define<string>(
            LogLevel.Information,
            new EventId(9, "NothingToSave"),
            "Nothing to save in List Context {ListContext}: no Add, Update or Remove is registered. Changes are not tracked, so an item that was " +
            "changed needs an Update.");

    private static readonly Action<ILogger, string, string, Exception?> UnsentSave =
        LoggerMessage.Define<string, string>(
            LogLevel.Debug,
            new EventId(14, "UnsentSave"),
            "Nothing was sent, since a Site could not be asked for what the save needs ({Reason}):" + Environment.NewLine + "{Outcomes}");

    // The text of a message is only built when it is written.
    private bool IsOn => logger.IsEnabled(LogLevel.Debug);

    /// <summary>
    /// Nothing is registered. An Update may have been forgotten, and no error tells of that. But code that saves at the end of every request often has nothing to
    /// save, so this is no warning (ADR 0008).
    /// </summary>
    /// <param name="logger">The logger.</param>
    /// <param name="listContext">The name of the List Context.</param>
    public static void NothingToSave(ILogger logger, string listContext) => NothingRegistered(logger, listContext, null);

    /// <summary>Something kept the save from reaching a Site before it had any batches.</summary>
    /// <param name="logger">The logger.</param>
    /// <param name="queue">Every change of the save.</param>
    /// <param name="reason">What it was.</param>
    public static void NothingSent(ILogger logger, IReadOnlyList<PendingChange> queue, Exception reason)
    {
        if (logger.IsEnabled(LogLevel.Debug))
        {
            UnsentSave(logger, reason.GetType().Name, string.Join(Environment.NewLine, queue.Select(change => PerChange(change, $"{ChangeOutcome.NotSent}"))), null);
        }
    }

    /// <summary>A batch is about to be sent.</summary>
    /// <param name="index">The batch, by its place among the Site's.</param>
    public void Sending(int index)
    {
        if (IsOn)
        {
            SendingBatch(logger, index + 1, batches.Count, site, batches[index].Count, PerKindAndList(batches[index]), null);
        }
    }

    /// <summary>A batch was answered, though perhaps not every change of it.</summary>
    public void Sent(int index, IReadOnlyList<WriteResponse> responses)
    {
        if (IsOn)
        {
            SentBatch(logger, index + 1, batches.Count, site, PerChange(batches[index], i => OutcomeOf(i < responses.Count ? responses[i] : new WriteResponse.Unanswered())), null);
        }
    }

    /// <summary>A batch's response never arrived.</summary>
    public void Lost(int index, Exception reason)
    {
        if (IsOn)
        {
            LostBatch(logger, index + 1, batches.Count, site, reason.GetType().Name, PerChange(batches[index], _ => $"{ChangeOutcome.Unknown}"), null);
        }
    }

    /// <summary>A batch never left.</summary>
    public void Unsent(int index, Exception reason)
    {
        if (IsOn)
        {
            UnsentBatch(logger, index + 1, batches.Count, site, reason.GetType().Name, PerChange(batches[index], _ => $"{ChangeOutcome.NotSent}"), null);
        }
    }

    /// <summary>The Site's save stopped before this batch, and does not send it or those after it.</summary>
    public void SkippedFrom(int index, string reason)
    {
        if (!IsOn)
        {
            return;
        }

        for (var i = index; i < batches.Count; i++)
        {
            SkippedBatch(logger, i + 1, batches.Count, site, reason, PerChange(batches[i], _ => $"{ChangeOutcome.NotSent}"), null);
        }
    }

    /// <summary>What a batch sends, per kind of change and List.</summary>
    private static string PerKindAndList(IReadOnlyList<PlannedChange> batch) =>
        string.Join(", ", batch
            .GroupBy(c => (c.Change.Kind, List: c.Change.Model.List.ToString()))
            .Select(g => $"{g.Count()} {g.Key.Kind} to List {g.Key.List}"));

    /// <summary>Each change of a batch with its outcome, one per line.</summary>
    private static string PerChange(IReadOnlyList<PlannedChange> batch, Func<int, string> outcome) =>
        string.Join(Environment.NewLine, batch.Select((planned, i) => PerChange(planned.Change, outcome(i))));

    private static string PerChange(PendingChange change, string outcome) => $"{change.Kind} of {change.Model.Name} to List {change.Model.List}: {outcome}";

    private static string OutcomeOf(WriteResponse response) =>
        response switch
        {
            WriteResponse.Succeeded { ItemId: var id, Version: { } version } => $"Succeeded, item {id}, Item Version {version}",
            WriteResponse.Succeeded { ItemId: var id } => $"Succeeded, item {id}",
            WriteResponse.Failed { Error: var error } => $"Failed, {WithoutMessage(error)}",
            WriteResponse.Throttled { Error: var error } => $"Failed, {WithoutMessage(error)}",
            WriteResponse.TimedOut { Error: var error } => $"{ChangeOutcome.Unknown}, {WithoutMessage(error)}",
            WriteResponse.Unidentified => $"{ChangeOutcome.Unknown}, no id in the response",
            _ => $"{ChangeOutcome.Unknown}, no response",
        };

    private static string WithoutMessage(SharePointError error) => error.Code is { } code ? $"{error.StatusCode} {code}" : $"{error.StatusCode}";
}
