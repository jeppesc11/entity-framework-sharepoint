using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Writing;

/// <summary>
/// The one line at Information level that every save with something registered writes once it has ended, however it did, with how many of its changes had which outcome. One that the library
/// refuses writes none, since its exception says why. It is made when the save begins, since the line says how long that took.
/// </summary>
/// <param name="context">The List Context.</param>
/// <param name="changes">How many changes the save has.</param>
internal sealed partial class SaveEndLog(ListContext context, int changes)
{
    private const string Outcomes =
        " Succeeded: {Succeeded}. Failed: {Failed}, of which Version Conflicts: {VersionConflicts}. NotSent: {NotSent}. Unknown: {Unknown}.";

    private readonly long _begun = context.Clock.GetTimestamp();

    /// <summary>Writes the line.</summary>
    /// <param name="sent">What came of the changes that were sent.</param>
    /// <param name="isCancelled">Whether the caller cancelled the save before all of them were.</param>
    public void Write(IReadOnlyCollection<ChangeResult> sent, bool isCancelled)
    {
        Action<ILogger, string, long, int, int, int, int, int> line = isCancelled ? CancelledSave : EndedSave;
        line(
            context.SaveLogger,
            context.GetType().Name,
            (long)context.Clock.GetElapsedTime(_begun).TotalMilliseconds,
            Of(ChangeOutcome.Succeeded),
            Of(ChangeOutcome.Failed),
            sent.Count(change => change.IsVersionConflict),
            changes - sent.Count,
            Of(ChangeOutcome.Unknown));

        int Of(ChangeOutcome outcome) => sent.Count(change => change.Outcome == outcome);
    }

    // Generated, unlike the other lines of the log: LoggerMessage.Define takes six values at most.
    [LoggerMessage(18, LogLevel.Information, "A save of List Context {ListContext} ended after {ElapsedMilliseconds} ms." + Outcomes, EventName = "EndedSave")]
    private static partial void EndedSave(
        ILogger logger, string listContext, long elapsedMilliseconds, int succeeded, int failed, int versionConflicts, int notSent, int unknown);

    [LoggerMessage(19, LogLevel.Information, "A save of List Context {ListContext} was cancelled after {ElapsedMilliseconds} ms." + Outcomes, EventName = "CancelledSave")]
    private static partial void CancelledSave(
        ILogger logger, string listContext, long elapsedMilliseconds, int succeeded, int failed, int versionConflicts, int notSent, int unknown);
}
