using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// A query on its way to its caller. It counts the items, and the time that the caller waits for them, and has the <see cref="QueryLog"/> told once the query has ended, however it did.
/// What the caller does between two items takes no time of the query's.
/// </summary>
/// <typeparam name="TEntity">What the query gives: Entities, or what a <c>Select</c> makes of them.</typeparam>
internal sealed class LoggedQuery<TEntity> : IAsyncEnumerator<TEntity>
{
    private readonly QueryAttempts<TEntity> _entities;
    private readonly QueryLog _log;
    private readonly TimeProvider _clock;
    private readonly CancellationToken _cancellationToken;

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
        _clock = context.Clock;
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
        var asked = _clock.GetTimestamp();
        try
        {
            return await _entities.MoveNextAsync().ConfigureAwait(false);
        }
        finally
        {
            _waited += _clock.GetElapsedTime(asked);
        }
    }

    private void End(QueryEnd end)
    {
        if (!_hasEnded)
        {
            _hasEnded = true;
            _log.Ended(end, _waited, Plan);
        }
    }
}
