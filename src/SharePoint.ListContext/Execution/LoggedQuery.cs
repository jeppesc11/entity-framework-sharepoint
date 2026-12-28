using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;
using SharePoint.Lists.Tracing;

namespace SharePoint.Lists.Execution;

/// <summary>
/// A query on its way to its caller. It counts the items, and the time that the caller waits for them, and has the <see cref="QueryLog"/> told once the query has ended, however it did.
/// What the caller does between two items takes no time of the query's. The query is an activity of its own too (<see cref="TracedOperation"/>), if the application wants to know.
/// </summary>
/// <typeparam name="TEntity">What the query gives: Entities, or what a <c>Select</c> makes of them.</typeparam>
internal sealed class LoggedQuery<TEntity> : IAsyncEnumerator<TEntity>
{
    private readonly QueryAttempts<TEntity> _entities;
    private readonly QueryLog _log;
    private readonly ListContext _context;
    private readonly EntityModel _root;
    private readonly CancellationToken _cancellationToken;

    private TracedOperation? _trace;
    private bool _hasBegun;
    private TimeSpan _waited;
    private int _items;
    private bool _hasEnded;

    /// <param name="query">The query. It is planned and run once its first item is asked for.</param>
    /// <param name="context">The List Context to run it in.</param>
    /// <param name="takeBack">Takes back the items given so far if the query starts over, for a caller that has shown them to nobody; <c>null</c> for one that cannot.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    public LoggedQuery(LogicalQuery query, ListContext context, Action? takeBack, CancellationToken cancellationToken)
    {
        _entities = new QueryAttempts<TEntity>(query, context, takeBack is null ? null : TakeBack, cancellationToken);
        _log = new QueryLog(context, query.Root);
        _context = context;
        _root = query.Root;
        _cancellationToken = cancellationToken;

        void TakeBack()
        {
            _items = 0;
            takeBack();
        }
    }

    /// <summary>The query's plan as it ran; <c>null</c> until the query has ended, and if it could not be planned.</summary>
    public QueryPlan? Plan => _entities.Plan;

    public TEntity Current => _entities.Current;

    public async ValueTask<bool> MoveNextAsync()
    {
        try
        {
            if (await WaitForNextAsync().ConfigureAwait(false))
            {
                _items++;
                return true;
            }
        }
        catch (Exception error)
        {
            End(_cancellationToken.Caused(error) ? new QueryEnd.Cancelled(_items) : new QueryEnd.Failed(error));
            throw;
        }

        End(new QueryEnd.Ran(_items));
        return false;
    }

    public async ValueTask DisposeAsync()
    {
        await _entities.DisposeAsync().ConfigureAwait(false);
        End(new QueryEnd.Left(_items));
    }

    private async ValueTask<bool> WaitForNextAsync()
    {
        var asked = _context.Clock.GetTimestamp();
        try
        {
            GoOnInTrace();
            return await _entities.MoveNextAsync().ConfigureAwait(false);
        }
        finally
        {
            _waited += _context.Clock.GetElapsedTime(asked);
        }
    }

    /// <summary>
    /// Has what is sent from here on belong to the query's activity, for every item anew: in between, .NET goes back to that of the caller, who may be in another one by now.
    /// </summary>
    private void GoOnInTrace()
    {
        if (_hasBegun)
        {
            _trace?.Resume();
            return;
        }

        _hasBegun = true;
        if (TracedOperation.IsListenedTo)
        {
            var list = _root.List.Name;
            _trace = TracedOperation.Start("query", list, [new("db.collection.name", list), new("db.namespace", _context.SiteFor(_root.SiteRole).ToString())]);
        }
    }

    private void End(QueryEnd end)
    {
        if (_hasEnded)
        {
            return;
        }

        _hasEnded = true;
        _trace?.Resume(); // So that the trace has the line of the log too.
        try
        {
            _log.Ended(end, _waited, Plan);
        }
        finally
        {
            EndTrace(end);
        }
    }

    private void EndTrace(QueryEnd end)
    {
        _trace?.Tell("db.response.returned_rows", _items);
        if (end is QueryEnd.Failed { Error: var error })
        {
            _trace?.Failed(error);
        }

        _trace?.End(end.GetType().Name, Plan?.Requests ?? 0);
    }
}
