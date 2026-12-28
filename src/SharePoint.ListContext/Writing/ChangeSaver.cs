using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Writing;

/// <summary>
/// Saves a List Context's Pending Changes (ADR 0005): once every one of them can be written, sends each Site's in batches SharePoint
/// takes, the Sites in parallel, and tells how many succeeded, or what happened to each.
/// </summary>
internal static class ChangeSaver
{
    /// <summary>The most write requests sent in one batch.</summary>
    private const int BatchSize = 100;

    /// <summary>
    /// The most bytes sent in one batch. SharePoint takes no request over 2,097,152 bytes, and carries out a batch while it
    /// reads it: of 100 Adds of 22 KB each, 90 were created before it refused the batch (verified on a tenant).
    /// </summary>
    private const int BatchBytes = 1_900_000;

    /// <summary>More than what a request takes in a batch besides its body: its URL, headers and boundary.</summary>
    private const int BytesBesidesBody = 1024;

    /// <summary>
    /// Sends every Pending Change of <paramref name="context"/> and returns how many succeeded.
    /// </summary>
    /// <exception cref="InvalidChangeException">A change is wrong, and the application can correct it; nothing was sent.</exception>
    /// <exception cref="InvalidOperationException">A change cannot be written, whatever it holds, or has an Unknown Outcome; nothing was sent.</exception>
    /// <exception cref="SaveChangesException">Not every change succeeded.</exception>
    public static async Task<int> SaveAsync(ListContext context, IReadOnlyList<PendingChange> queue, CancellationToken cancellationToken)
    {
        var trace = SaveTrace.Start(context, queue);
        try
        {
            var saved = await SaveAsync(context, queue, trace, cancellationToken).ConfigureAwait(false);
            trace?.Ended();
            return saved;
        }
        catch (Exception error)
        {
            trace?.Threw(error, cancellationToken.Caused(error));
            throw;
        }
    }

    private static async Task<int> SaveAsync(ListContext context, IReadOnlyList<PendingChange> queue, SaveTrace? trace, CancellationToken cancellationToken)
    {
        if (queue.Count == 0)
        {
            SaveLog.NothingToSave(context.SaveLogger, context.GetType().Name);
            cancellationToken.ThrowIfCancellationRequested();
            return 0;
        }

        var ended = new SaveEndLog(context, queue.Count);
        IReadOnlyList<PlannedChange> changes;
        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            RefuseUnknownOutcomes(context, queue);
            changes = await ChangePlanner.PlanAsync(context, queue, cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException cancelled) when (cancellationToken.Caused(cancelled))
        {
            ended.Write([], isCancelled: true);
            throw;
        }
        catch (WriteBatchNotSentException notSent)
        {
            SaveLog.NothingSent(context.SaveLogger, queue, notSent.Cause);
            ended.Write([], isCancelled: false);
            throw new SaveChangesException([.. queue.Select(c => c.Result(context.SiteFor(c.Model.SiteRole), ChangeOutcome.NotSent))], notSent.Cause);
        }

        // Sites are saved in parallel, each Site's changes one batch at a time: a Site's PnPContext is not thread-safe. A
        // Site that fails or stops does not stop the others. All are open and ready before the first of them sends anything.
        var savers = changes.GroupBy(c => c.Site).Select(site => new SiteSaver(context, site.Key, Batches(site))).ToList();
        var sites = await Task.WhenAll(savers.Select(site => site.SaveAsync(cancellationToken))).ConfigureAwait(false);
        var outcomes = sites.SelectMany(site => site.Outcomes).ToDictionary(o => o.Key, o => o.Value);
        var isCancelled = sites.Any(site => site.Cancelled);
        ended.Write(outcomes.Values, isCancelled);
        trace?.Sent(outcomes.Values, sites.Sum(site => site.Requests), isCancelled);

        // What has an Unknown Outcome has to be looked up, so why it has one goes before any other reason, the caller's cancellation too: the rest can just be saved again. After that comes why
        // the first Site, in registration order, stopped early whose batch never left, and then why one gave up a batch that SharePoint refused each time.
        var unknown = sites.FirstOrDefault(site => site.Outcomes.Values.Any(o => o.Outcome == ChangeOutcome.Unknown))?.Stopped;
        var reason = unknown
            ?? sites.Select(site => site.Stopped).FirstOrDefault(stopped => stopped is not null)
            ?? sites.Select(site => site.Throttled).FirstOrDefault(throttled => throttled is not null);
        if (isCancelled)
        {
            if (outcomes.Count > 0)
            {
                // Some changes went through: say which, rather than hide them behind the cancellation.
                throw Unsaved(changes, outcomes, unknown ?? new OperationCanceledException(cancellationToken));
            }

            cancellationToken.ThrowIfCancellationRequested();
        }

        if (reason is not null || outcomes.Values.Any(o => o.Outcome != ChangeOutcome.Succeeded))
        {
            throw Unsaved(changes, outcomes, reason);
        }

        return outcomes.Count;
    }

    /// <summary>
    /// A change with an Unknown Outcome may have been carried out: sending it again could create a duplicate, so no save
    /// sends anything until the developer resolves it.
    /// </summary>
    private static void RefuseUnknownOutcomes(ListContext context, IReadOnlyList<PendingChange> queue)
    {
        var unknown = queue.Where(c => c.OutcomeUnknown).ToList();
        if (unknown.Count > 0)
        {
            throw new InvalidOperationException(
                $"{unknown.Count} Pending Changes have an Unknown Outcome: they were sent, but SharePoint's answer never arrived, or does " +
                "not tell whether it carried them out. The library does not send them again. Read their items again to see " +
                "what happened, then call DiscardPendingChange(entity) for each, which drops all that is registered for the object, " +
                "and register again what should still be made. Nothing was sent:" +
                string.Concat(unknown.Select(c =>
                    $"{Environment.NewLine}- {c.Kind} of {c.Model.Name} to List {c.Model.List} on Site {context.SiteFor(c.Model.SiteRole)}")));
        }
    }

    /// <summary>
    /// The changes in batches SharePoint takes, by number and by size, in registration order. A change too big for any request
    /// gets a batch of its own, which SharePoint refuses.
    /// </summary>
    private static List<IReadOnlyList<PlannedChange>> Batches(IEnumerable<PlannedChange> changes)
    {
        var batches = new List<IReadOnlyList<PlannedChange>>();
        var batch = new List<PlannedChange>();
        var bytes = 0L;
        foreach (var change in changes)
        {
            var size = SizeOf(change.Request);
            if (batch.Count == BatchSize || (batch.Count > 0 && bytes + size > BatchBytes))
            {
                batches.Add(batch);
                batch = [];
                bytes = 0;
            }

            batch.Add(change);
            bytes += size;
        }

        batches.Add(batch);
        return batches;
    }

    /// <summary>The bytes a request takes in a batch. A body is ASCII, any other letter being escaped (<see cref="ItemPayload"/>), so it has as many as characters.</summary>
    private static int SizeOf(WriteRequest request) =>
        BytesBesidesBody + request switch
        {
            WriteRequest.Add add => add.Body.Length,
            WriteRequest.Update update => update.Body.Length,
            WriteRequest.Overwrite overwrite => overwrite.Body.Length,
            _ => 0,
        };

    private static SaveChangesException Unsaved(
        IReadOnlyList<PlannedChange> changes, Dictionary<PlannedChange, ChangeResult> outcomes, Exception? innerException) =>
        new(changes.Select(c => outcomes.GetValueOrDefault(c) ?? c.Result(ChangeOutcome.NotSent)).ToList(), innerException);
}
