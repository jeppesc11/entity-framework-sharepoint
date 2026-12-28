using SharePoint.Lists.Tracing;

namespace SharePoint.Lists.Writing;

/// <summary>What a save tells of itself in a trace, if the application wants to know.</summary>
internal sealed class SaveTrace
{
    private readonly TracedOperation _operation;
    private readonly int _changes;
    private IReadOnlyCollection<ChangeResult> _sent = [];
    private int _requests;
    private bool _isCancelled;

    private SaveTrace(TracedOperation operation, int changes)
    {
        _operation = operation;
        _changes = changes;
    }

    /// <summary>Begins the activity of a save, which the rest of the calling async flow then belongs to; <c>null</c> if nobody wants to know of it.</summary>
    public static SaveTrace? Start(ListContext context, IReadOnlyList<PendingChange> queue)
    {
        if (!TracedOperation.IsListenedTo)
        {
            return null;
        }

        var sites = queue.Select(change => context.SiteFor(change.Model.SiteRole).ToString()).Distinct().ToArray();
        var operation = TracedOperation.Start(
            "save",
            context.GetType().Name,
            [
                new("sharepoint.sites", sites),
                new("sharepoint.changes.add", Of(ChangeKind.Add)),
                new("sharepoint.changes.update", Of(ChangeKind.Update)),
                new("sharepoint.changes.recycle", Of(ChangeKind.Recycle)),
                new("sharepoint.changes.delete", Of(ChangeKind.Delete)),
            ]);
        return operation is null ? null : new SaveTrace(operation, queue.Count);

        int Of(ChangeKind kind) => queue.Count(change => change.Kind == kind);
    }

    /// <summary>What was sent, once nothing more is.</summary>
    /// <param name="changes">What came of the changes that were sent.</param>
    /// <param name="requests">How many batches they were sent in.</param>
    /// <param name="isCancelled">Whether the caller cancelled the save before all of them were.</param>
    public void Sent(IReadOnlyCollection<ChangeResult> changes, int requests, bool isCancelled)
    {
        _sent = changes;
        _requests = requests;
        _isCancelled = isCancelled;
    }

    /// <summary>The save has saved all that it was to.</summary>
    public void Ended() => End("Ended");

    /// <summary>The save ends with an exception. That is no failure if the caller cancelled it, unless a change that was sent before that failed.</summary>
    /// <param name="error">The exception.</param>
    /// <param name="isCancellation">Whether it is the cancellation that the caller asked for, and says nothing else.</param>
    public void Threw(Exception error, bool isCancellation)
    {
        var isCancelled = _isCancelled || isCancellation;
        if (!isCancelled || _sent.Any(change => change.Outcome != ChangeOutcome.Succeeded))
        {
            _operation.Failed(error);
        }

        End(isCancelled ? "Cancelled" : "Failed");
    }

    private void End(string outcome)
    {
        var counts = SaveCounts.Of(_sent, _changes);
        _operation.Tell("sharepoint.changes.succeeded", counts.Succeeded);
        _operation.Tell("sharepoint.changes.failed", counts.Failed);
        _operation.Tell("sharepoint.changes.version_conflicts", counts.VersionConflicts);
        _operation.Tell("sharepoint.changes.not_sent", counts.NotSent);
        _operation.Tell("sharepoint.changes.unknown", counts.Unknown);
        _operation.End(outcome, _requests);
    }
}
