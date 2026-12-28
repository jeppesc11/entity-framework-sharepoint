using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Writing;

/// <summary>
/// What a save writes to the log of its changes, for one Site: at Error level those that no answer tells the outcome of, since they have to be looked up by hand; at Warning level those that
/// SharePoint refused, but for a Version Conflict, which an application has to expect, and those that were not sent, unless the caller cancelled the save; at Debug level each batch, and each
/// change with its outcome. How the save ended is for the <see cref="SaveEndLog"/>, but for one with nothing to save. Never a column's value, nor the message of SharePoint or of an exception,
/// which may quote one.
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

    private static readonly Action<ILogger, int, int, int, int, Uri, string, Exception?> UnknownOutcomes =
        LoggerMessage.Define<int, int, int, int, Uri, string>(
            LogLevel.Error,
            new EventId(15, "UnknownOutcomes"),
            "{Count} of {Sent} changes in write batch {Batch} of {Batches} to Site {Site} have an Unknown Outcome, since no answer tells whether SharePoint carried them " +
            "out. They are not sent again:" + Environment.NewLine + "{Outcomes}");

    private static readonly Action<ILogger, int, int, int, int, Uri, string, Exception?> RefusedChanges =
        LoggerMessage.Define<int, int, int, int, Uri, string>(
            LogLevel.Warning,
            new EventId(16, "RefusedChanges"),
            "SharePoint refused {Count} of {Sent} changes in write batch {Batch} of {Batches} to Site {Site}:" + Environment.NewLine + "{Outcomes}");

    private static readonly Action<ILogger, int, string, string, string, Exception?> UnsentChanges =
        LoggerMessage.Define<int, string, string, string>(
            LogLevel.Warning,
            new EventId(17, "UnsentChanges"),
            "{Count} changes were not sent to {Where}, since {Reason}:" + Environment.NewLine + "{Outcomes}");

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
            UnsentSave(logger, Why(reason), NotSent(queue), null);
        }

        if (logger.IsEnabled(LogLevel.Warning))
        {
            UnsentChanges(logger, queue.Count, "any Site", $"one could not be asked for what the save needs ({Why(reason)})", NotSent(queue), null);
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
        var answers = batches[index].Select((_, i) => i < responses.Count ? responses[i] : new WriteResponse.Unanswered()).ToList();
        if (IsOn)
        {
            SentBatch(logger, index + 1, batches.Count, site, PerChange(batches[index], i => OutcomeOf(answers[i])), null);
        }

        Tell(UnknownOutcomes, LogLevel.Error, index, answers, (_, answer) => answer is not (WriteResponse.Succeeded or WriteResponse.Failed or WriteResponse.Throttled));
        Tell(RefusedChanges, LogLevel.Warning, index, answers, IsToBeWarnedOf);
    }

    /// <summary>A batch's response never arrived.</summary>
    public void Lost(int index, Exception reason)
    {
        if (IsOn)
        {
            LostBatch(logger, index + 1, batches.Count, site, Why(reason), PerChange(batches[index], _ => $"{ChangeOutcome.Unknown}"), null);
        }

        Tell(UnknownOutcomes, LogLevel.Error, index, [.. batches[index].Select(_ => new WriteResponse.Lost(reason))], (_, _) => true);
    }

    /// <summary>A batch never left.</summary>
    public void Unsent(int index, Exception reason)
    {
        if (IsOn)
        {
            UnsentBatch(logger, index + 1, batches.Count, site, Why(reason), NotSent(index), null);
        }

        WarnOfUnsent(index, $"write batch {index + 1} of {batches.Count} never left ({Why(reason)})");
    }

    /// <summary>The Site's save stopped at this batch, and does not send those after it.</summary>
    public void StoppedAt(int index, Exception reason)
    {
        SkippedFrom(index + 1, $"batch {index + 1} stopped the Site's save ({Why(reason)})");
        for (var i = index + 1; i < batches.Count; i++)
        {
            WarnOfUnsent(i, $"write batch {index + 1} of {batches.Count} stopped the Site's save ({Why(reason)})");
        }
    }

    /// <summary>The caller cancelled the save before this batch, so it does not send it or those after it. That is no warning: nothing went wrong.</summary>
    public void CancelledBefore(int index) => SkippedFrom(index, "the save was cancelled");

    private void SkippedFrom(int index, string reason)
    {
        if (!IsOn)
        {
            return;
        }

        for (var i = index; i < batches.Count; i++)
        {
            SkippedBatch(logger, i + 1, batches.Count, site, reason, NotSent(i), null);
        }
    }

    private void WarnOfUnsent(int index, string reason)
    {
        if (logger.IsEnabled(LogLevel.Warning))
        {
            UnsentChanges(logger, batches[index].Count, $"Site {site}", reason, NotSent(index), null);
        }
    }

    /// <summary>Whether SharePoint refused a change, but for a Version Conflict.</summary>
    private static bool IsToBeWarnedOf(PlannedChange planned, WriteResponse answer) =>
        answer is WriteResponse.Throttled || (answer is WriteResponse.Failed { Error: var error } && !planned.Result(ChangeOutcome.Failed, error).IsVersionConflict);

    /// <summary>Tells of those changes of a batch that got such an answer, if any did.</summary>
    private void Tell(
        Action<ILogger, int, int, int, int, Uri, string, Exception?> line, LogLevel level, int index, IReadOnlyList<WriteResponse> answers, Func<PlannedChange, WriteResponse, bool> isOne)
    {
        if (!logger.IsEnabled(level))
        {
            return;
        }

        var changes = batches[index].Zip(answers).Where(answered => isOne(answered.First, answered.Second)).Select(answered => PerChange(answered.First.Change, OutcomeOf(answered.Second))).ToList();
        if (changes.Count > 0)
        {
            line(logger, changes.Count, batches[index].Count, index + 1, batches.Count, site, string.Join(Environment.NewLine, changes), null);
        }
    }

    private string NotSent(int index) => NotSent(batches[index].Select(planned => planned.Change));

    private static string NotSent(IEnumerable<PendingChange> changes) =>
        string.Join(Environment.NewLine, changes.Select(change => PerChange(change, $"{ChangeOutcome.NotSent}")));

    /// <summary>What a batch sends, per kind of change and List.</summary>
    private static string PerKindAndList(IReadOnlyList<PlannedChange> batch) =>
        string.Join(", ", batch
            .GroupBy(c => (c.Change.Kind, List: c.Change.Model.List.ToString()))
            .Select(g => $"{g.Count()} {g.Key.Kind} to List {g.Key.List}"));

    /// <summary>Each change of a batch with its outcome, one per line.</summary>
    private static string PerChange(IReadOnlyList<PlannedChange> batch, Func<int, string> outcome) =>
        string.Join(Environment.NewLine, batch.Select((planned, i) => PerChange(planned.Change, outcome(i))));

    private static string PerChange(PendingChange change, string outcome) =>
        $"{change.Kind} of {change.Model.Name}{(change.ItemId is { } id ? $" item {id}" : "")} to List {change.Model.List}: {outcome}";

    private static string OutcomeOf(WriteResponse response) =>
        response switch
        {
            WriteResponse.Succeeded { ItemId: var id, Version: { } version } => $"Succeeded, item {id}, Item Version {version}",
            WriteResponse.Succeeded { ItemId: var id } => $"Succeeded, item {id}",
            WriteResponse.Failed { Error: var error } => $"Failed, {error.Answer}",
            WriteResponse.Throttled { Error: var error } => $"Failed, {error.Answer}",
            WriteResponse.TimedOut { Error: var error } => $"{ChangeOutcome.Unknown}, {error.Answer}",
            WriteResponse.Unidentified { Answer: var answer } => $"{ChangeOutcome.Unknown}, no id in the response, {answer}",
            WriteResponse.Lost { Reason: var reason } => $"{ChangeOutcome.Unknown}, {Why(reason)}",
            _ => $"{ChangeOutcome.Unknown}, no response",
        };

    /// <summary>The type of an exception, of the one that lost a response if that is known, and what SharePoint answered, if it did.</summary>
    private static string Why(Exception reason)
    {
        var type = ((reason as WriteOutcomeUnknownException)?.Cause ?? reason).GetType().Name;
        return SharePointAnswer.In(reason) is { } answer ? $"{type}, {answer}" : type;
    }
}
