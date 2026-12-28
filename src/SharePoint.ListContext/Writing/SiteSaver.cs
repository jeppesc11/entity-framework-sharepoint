using System.Net;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Writing;

/// <summary>What saving one Site's changes came to.</summary>
/// <param name="Outcomes">The outcome of each change sent.</param>
/// <param name="Requests">How many batches were sent.</param>
/// <param name="Cancelled">Whether it stopped early because the save was cancelled.</param>
/// <param name="Stopped">Why it stopped early, if for another reason: a batch never left, came to an Unknown Outcome, was refused until its time was up, or could not be applied.</param>
/// <param name="Throttled">Why the last batch that SharePoint refused each time was given up, if there was one.</param>
internal sealed record SiteSave(IReadOnlyDictionary<PlannedChange, ChangeResult> Outcomes, int Requests, bool Cancelled, Exception? Stopped, Exception? Throttled);

/// <summary>
/// Saves one Site's changes, a batch at a time, and maps each response back to its change: one that succeeded updates its Entity
/// (new id, Item Version; a removed Entity loses its Item Version) and leaves the queue; the others stay.
/// </summary>
/// <param name="context">The List Context.</param>
/// <param name="site">The Site.</param>
/// <param name="batches">The Site's changes, in the batches they are sent in.</param>
internal sealed class SiteSaver(ListContext context, Uri site, IReadOnlyList<IReadOnlyList<PlannedChange>> batches)
{
    // Kept, since a List Context disposed meanwhile gives none: this one then tells that a batch was not sent.
    private readonly ISharePointGateway _gateway = context.Gateway;
    private readonly SaveLog _log = new(context.SaveLogger, site, batches);
    private readonly Dictionary<PlannedChange, ChangeResult> _outcomes = [];
    private Exception? _throttled;
    private int _sent;

    /// <summary>
    /// Sends the batches until they are all sent, the save is cancelled, or a batch never left, came to an Unknown Outcome, or its
    /// responses could not be applied: then the later batches are not sent, rather than risk more Unknown Outcomes. Nor are they after one that SharePoint refused until its time was up.
    /// Each would take as long, and prolong the throttling. One that only used up its tries leaves time for the next.
    /// </summary>
    public async Task<SiteSave> SaveAsync(CancellationToken cancellationToken)
    {
        for (var index = 0; index < batches.Count; index++)
        {
            if (cancellationToken.IsCancellationRequested)
            {
                return CancelledBefore(index);
            }

            Exception? stopped;
            try
            {
                stopped = await SendAsync(index, cancellationToken).ConfigureAwait(false);
            }
            catch (OperationCanceledException cancelled) when (cancellationToken.Caused(cancelled))
            {
                // The gateway says so only if SharePoint has done nothing of the batch: it had not left, or was refused and waited to be sent again. Any other cancellation, e.g. a timeout,
                // may come after the batch was carried out: an Unknown Outcome.
                return CancelledBefore(index);
            }

            if (stopped is not null)
            {
                _log.StoppedAt(index, stopped);
                return new SiteSave(_outcomes, _sent, Cancelled: false, stopped, _throttled);
            }
        }

        return new SiteSave(_outcomes, _sent, Cancelled: false, Stopped: null, _throttled);
    }

    private SiteSave CancelledBefore(int index)
    {
        _log.CancelledBefore(index);
        return new SiteSave(_outcomes, _sent, Cancelled: true, Stopped: null, _throttled);
    }

    /// <summary>
    /// Sends one batch and records its changes' outcomes. Returns why the Site's save stops, when the batch never left, one of its
    /// changes has an Unknown Outcome, its time was up, or its responses could not all be applied.
    /// </summary>
    private async Task<Exception?> SendAsync(int index, CancellationToken cancellationToken)
    {
        var batch = batches[index];
        _log.Sending(index);
        IReadOnlyList<WriteResponse> responses;
        try
        {
            responses = await _gateway.SendWriteBatchAsync(site, batch.Select(c => c.Request).ToList(), cancellationToken)
                .ConfigureAwait(false);
        }
        catch (WriteBatchNotSentException notSent)
        {
            // Nothing left: the changes stay NotSent, sendable by the next save.
            _log.Unsent(index, notSent.Cause);
            return notSent.Cause;
        }
        catch (Exception lost) when (!cancellationToken.Caused(lost))
        {
            // Any other error means the batch may have been carried out (ISharePointGateway.SendWriteBatchAsync).
            _sent++;
            InDoubt(batch);
            _log.Lost(index, lost);
            return lost;
        }

        _sent++;
        var stopped = Answered(batch, responses);
        _log.Sent(index, responses);
        return stopped;
    }

    /// <summary>
    /// Records and applies what SharePoint answered for each change, whatever happens to the others; one whose answer is missing, or does
    /// not tell, has an Unknown Outcome. Returns the first thing that went wrong, if anything did.
    /// </summary>
    private Exception? Answered(IReadOnlyList<PlannedChange> batch, IReadOnlyList<WriteResponse> responses)
    {
        var stopped = WhyUnknown(batch.Count, responses)
            ?? responses.OfType<WriteResponse.Throttled>().Select(response => response.Reason).FirstOrDefault(reason => reason is ThrottledException { IsOutOfTime: true });
        foreach (var (planned, response) in batch.Zip(responses))
        {
            try
            {
                Answered(planned, response);
            }
            catch (Exception failure)
            {
                stopped ??= failure;
            }
        }

        InDoubt(batch.Skip(responses.Count));
        return stopped;
    }

    /// <summary>Why changes of a batch that came back have an Unknown Outcome all the same; <c>null</c> if none has.</summary>
    private Exception? WhyUnknown(int sent, IReadOnlyList<WriteResponse> responses)
    {
        if (responses.OfType<WriteResponse.Lost>().FirstOrDefault() is { } lost)
        {
            return lost.Reason;
        }

        var timedOut = responses.OfType<WriteResponse.TimedOut>().Select(response => response.Error.StatusCode).ToList();
        if (timedOut.Count > 0)
        {
            return new WriteOutcomeUnknownException(
                $"SharePoint answered {timedOut.Count} of {sent} changes to Site {site} with {string.Join(" and ", timedOut.Distinct())}: something took too long, which does " +
                "not tell whether it carried them out. They are not sent again.");
        }

        var unidentified = responses.Count(response => response is WriteResponse.Unidentified);
        if (unidentified > 0)
        {
            return new WriteOutcomeUnknownException(
                $"SharePoint answered {unidentified} of {sent} changes to Site {site} without the id of the item that it should have added, which does not tell whether it did. " +
                "They are not sent again.");
        }

        // The gateway answers for every change, also for those that a response broke off before. If it does not, it is at fault, and not SharePoint.
        var answered = responses.Count(response => response is not WriteResponse.Unanswered);
        return answered == sent
            ? null
            : new InvalidOperationException($"The SharePoint gateway answered a write batch of {sent} requests to Site {site} with {answered} responses.");
    }

    /// <summary>Records what SharePoint answered for a change, which stands even if the change's Entity cannot be updated then.</summary>
    private void Answered(PlannedChange planned, WriteResponse response)
    {
        switch (response)
        {
            case WriteResponse.Succeeded item:
                _outcomes[planned] = planned.Result(ChangeOutcome.Succeeded, itemId: item.ItemId);
                CarriedOut(planned, item);
                break;

            case WriteResponse.Failed { Error: var error }:
                var refused = planned.Result(ChangeOutcome.Failed, error);
                _outcomes[planned] = refused;
                planned.Change.IsOutdated = refused.IsVersionConflict;
                if (MayBeForAListThatIsGone(planned.Request, error))
                {
                    // It may have been made again. The next save goes to the new one. This one does not start over: its changes name items by the ids that they had in the List before.
                    context.Metadata.Doubt(planned.Change.Model, planned.Request.ListId);
                }

                break;

            case WriteResponse.Throttled { Error: var error, Reason: var reason }:
                _outcomes[planned] = planned.Result(ChangeOutcome.Failed, error);
                _throttled = reason;
                break;

            default:
                InDoubt([planned]);
                break;
        }
    }

    /// <summary>
    /// Whether SharePoint may have refused a change since its List is gone. A new item is answered with <c>404</c> then (verified on a tenant), and an application that adds items one by one,
    /// and leaves it to a unique column to refuse those that are there, is not to pay a request for each. How a change of an item is answered then has not been tried.
    /// </summary>
    private static bool MayBeForAListThatIsGone(WriteRequest request, SharePointError error) =>
        request is WriteRequest.Add ? error.StatusCode == (int)HttpStatusCode.NotFound : !error.IsConflict && !error.IsDuplicate;

    /// <summary>Marks changes that SharePoint may or may not have carried out as having an Unknown Outcome.</summary>
    private void InDoubt(IEnumerable<PlannedChange> changes)
    {
        foreach (var planned in changes)
        {
            planned.Change.OutcomeUnknown = true;
            _outcomes[planned] = planned.Result(ChangeOutcome.Unknown);
        }
    }

    /// <summary>Takes a change SharePoint carried out off the queue, and tells its Entity the item's id and Item Version.</summary>
    private void CarriedOut(PlannedChange planned, WriteResponse.Succeeded item)
    {
        var change = planned.Change;

        // First, so a carried-out change is never sent again, even if updating its Entity fails.
        context.Saved(change);
        if (change.Kind == ChangeKind.Add)
        {
            change.Model.IdProperty.SetValue(change.Entity, item.ItemId);
        }

        if (change.Kind == ChangeKind.Add && !change.Columns.IsWhole)
        {
            // The item has the defaults of the columns not sent; the Entity does not.
            context.ItemVersions.RecordReadPartly(change.Entity);
        }
        else if (change.Kind == ChangeKind.Add && change.Model == context.Model.EntityOf(change.Entity))
        {
            // Not if it was added as an Entity that its class is derived from: its own may have more columns.
            context.ItemVersions.RecordWhole(change.Entity);
        }

        if (change.WritesColumns)
        {
            // An overwrite leaves the version unknown: others may have changed the item before, so it is not the one after the one read.
            context.ItemVersions.RecordSaved(change.Model, change.Entity, planned.Request.ListId, item.ItemId, item.Version, planned.Written.Select(c => c.ColumnName).ToHashSet());
        }
        else
        {
            // The item is gone: the Entity keeps its Id, naming the removed item, but has no Item Version left to send.
            context.ItemVersions.Forget(change.Model, change.Entity);
        }
    }
}
