using System.Runtime.CompilerServices;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;

namespace SharePoint.Lists.Execution;

/// <summary>Runs a <see cref="QueryPlan"/> through the SharePoint gateway and materializes the results.</summary>
internal static class QueryExecutor
{
    public static async Task<List<TEntity>> ToListAsync<TEntity>(
        QueryPlan plan,
        ListMetadataSource metadata,
        ISharePointGateway gateway,
        ItemVersions versions,
        Action<QueryPlan> onCompleted,
        CancellationToken cancellationToken)
    {
        var entities = new List<TEntity>();
        await foreach (var entity in StreamAsync<TEntity>(plan, metadata, gateway, versions, onCompleted, cancellationToken).ConfigureAwait(false))
        {
            entities.Add(entity);
        }

        return entities;
    }

    /// <summary>
    /// Yields the query's Entities page by page: the next page is requested only once the caller has consumed the
    /// previous one, and no page is kept after it has been yielded. A page's Entities are yielded once the keyed steps
    /// for its navigations have filled them, so keys are chunked per page.
    /// </summary>
    /// <param name="plan">The plan to run.</param>
    /// <param name="metadata">The List ids and schemas, for the model the plan was made from.</param>
    /// <param name="gateway">The gateway to SharePoint.</param>
    /// <param name="versions">The List Context's Item Versions, where the version of every Entity the run materializes is recorded.</param>
    /// <param name="onCompleted">
    /// Called once when the run ends, however it ends, with the plan as it ran: each keyed step with the chunks it sent,
    /// and the number of item requests it sent.
    /// </param>
    /// <param name="cancellationToken">Cancels the run.</param>
    public static async IAsyncEnumerable<TEntity> StreamAsync<TEntity>(
        QueryPlan plan,
        ListMetadataSource metadata,
        ISharePointGateway gateway,
        ItemVersions versions,
        Action<QueryPlan> onCompleted,
        [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        var run = new QueryRun(plan, metadata, gateway, versions, cancellationToken);
        try
        {
            await foreach (var page in run.PagesAsync().ConfigureAwait(false))
            {
                // A Select runs once the page's navigations are filled.
                foreach (var item in page)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    yield return (TEntity)(plan.Projection is { } projection ? projection(item.Instance, item.LookupIds, run.Unfilled) : item.Instance)!;
                }
            }
        }
        finally
        {
            onCompleted(run.Executed());
        }
    }
}
