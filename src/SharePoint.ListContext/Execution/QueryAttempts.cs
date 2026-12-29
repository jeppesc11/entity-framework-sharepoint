using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// What a query gives, though a List of it was deleted and made again since the library found out its id. SharePoint refuses the query then. Whatever it says, the Lists are looked up again,
/// and if one has another id, the query starts over, once. It is planned anew, since the new List may have other columns. It also starts over if an item was changed while the query read
/// it, so that what it leads to is not that of the version that was read (<see cref="ItemChangedException"/>).
/// </summary>
/// <typeparam name="TEntity">What the query gives: Entities, or what a <c>Select</c> makes of them.</typeparam>
/// <param name="query">The query. It is planned and run once its first item is asked for.</param>
/// <param name="context">The List Context to run it in.</param>
/// <param name="takeBack">Takes back the items given so far, for a caller that has shown them to nobody; <c>null</c> for one that cannot.</param>
/// <param name="cancellationToken">Cancels the query.</param>
internal sealed class QueryAttempts<TEntity>(LogicalQuery query, ListContext context, Action? takeBack, CancellationToken cancellationToken) : IAsyncEnumerator<TEntity>
{
    /// <summary>How many times a query runs whose items are changed each time while it reads them. That takes changes to the few seconds that it runs, and to what it goes on by.</summary>
    private const int MostRuns = 5;

    private IAsyncEnumerator<TEntity>? _attempt;
    private QueryLists? _lists;
    private QueryRun? _run;
    private bool _hasStartedOver;
    private bool _hasGiven;
    private int _runs = 1;

    /// <summary>The plan as the last attempt ran it, with the requests of both; <c>null</c> until that has ended, and if it could not be planned.</summary>
    public QueryPlan? Plan { get; private set; }

    public TEntity Current => _attempt!.Current;

    /// <summary>Whether nobody has seen what it has given so far.</summary>
    private bool CanStartOver => !_hasGiven || takeBack is not null;

    public async ValueTask<bool> MoveNextAsync()
    {
        try
        {
            return await NextAsync().ConfigureAwait(false);
        }
        catch (ItemChangedException changed)
        {
            if (!CanStartOver || _runs == MostRuns)
            {
                throw new InvalidOperationException(changed.Message, changed);
            }

            _runs++;
        }
        catch (Exception error) when (!cancellationToken.Caused(error) && MayBeForAListMadeAgain(error))
        {
            var found = await _lists!.LookAgainAsync(cancellationToken).ConfigureAwait(false);
            if (found?.MadeAgain is not { } madeAgain)
            {
                if (NoListBehind(error, found) is { } noList)
                {
                    throw noList;
                }

                throw;
            }

            if (_hasStartedOver || !CanStartOver)
            {
                throw new InvalidOperationException(MadeAgainMeanwhile(madeAgain), error);
            }

            _hasStartedOver = true;
        }

        await StartOverAsync().ConfigureAwait(false);
        return await MoveNextAsync().ConfigureAwait(false);
    }

    public ValueTask DisposeAsync() => _attempt?.DisposeAsync() ?? ValueTask.CompletedTask;

    private bool MayBeForAListMadeAgain(Exception error)
    {
        if (error.InnerException is ListGoneException gone)
        {
            _lists?.Uses(gone.Entity, gone.Id);
        }

        return _run?.Refused is not null || _lists?.IsAnyInDoubt == true;
    }

    private async ValueTask<bool> NextAsync()
    {
        _lists ??= new QueryLists(query, context.Metadata);
        _attempt ??= QueryExecutor.StreamAsync<TEntity>(query, context, sentBefore: Plan?.Requests ?? 0, Ended, cancellationToken).GetAsyncEnumerator(cancellationToken);
        var isThere = await _attempt.MoveNextAsync().ConfigureAwait(false);
        _hasGiven |= isThere;
        return isThere;
    }

    private void Ended(QueryRun run)
    {
        _run = run;
        foreach (var (entity, id) in run.Lists)
        {
            _lists?.Uses(entity, id);
        }

        Plan = run.Executed();
    }

    private async ValueTask StartOverAsync()
    {
        await DisposeAsync().ConfigureAwait(false);
        (_attempt, _lists, _run, _hasGiven) = (null, null, null, false);
        takeBack?.Invoke();
    }

    /// <summary>
    /// The error that names the List as the model does, if SharePoint has refused a step of the query since a List of that is gone; <c>null</c> if it is not, or if <paramref name="error"/>
    /// says so already.
    /// </summary>
    private InvalidOperationException? NoListBehind(Exception error, QueryLists.Found? found)
    {
        if (found is null || _run?.Refused is not { } step || error.InnerException is SharePointListNotFoundException)
        {
            return null;
        }

        return step.Joins.Select(join => join.Relationship.Referenced).Prepend(step.Entity).FirstOrDefault(found.Missing.Contains) is { } gone
            ? new InvalidOperationException(gone.NoList(step.Site), error)
            : null;
    }

    private string MadeAgainMeanwhile(EntityModel entity) =>
        $"List {entity.List} of Entity '{entity.Name}' (Site Role {entity.SiteRole}) on Site {context.SiteFor(entity.SiteRole)} was deleted and made again while a query read it. " +
        (_hasGiven ? "The items that the query has returned are from the List before. " : "") + "Run the query again.";
}
