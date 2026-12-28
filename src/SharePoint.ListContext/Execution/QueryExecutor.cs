using System.Runtime.CompilerServices;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>Plans a query, runs its <see cref="QueryPlan"/> through the SharePoint gateway, and materializes the results.</summary>
internal static class QueryExecutor
{
    /// <summary>
    /// Yields the query's Entities page by page: the next page is requested only once the caller has consumed the
    /// previous one, and no page is kept after it has been yielded. A page's Entities are yielded once the keyed steps
    /// for its navigations have filled them, so keys are chunked per page.
    /// </summary>
    /// <param name="query">The query.</param>
    /// <param name="context">The List Context to run it in, which records the Item Version of every Entity that the run materializes.</param>
    /// <param name="sentBefore">The number of item requests that an earlier attempt has sent.</param>
    /// <param name="onEnded">
    /// Called once when the run ends, however it ends, with the run, which has the plan as it ran: each keyed step with the chunks it sent,
    /// and the number of item requests. A query that cannot be planned has no run.
    /// </param>
    /// <param name="cancellationToken">Cancels the query.</param>
    public static async IAsyncEnumerable<TEntity> StreamAsync<TEntity>(
        LogicalQuery query,
        ListContext context,
        int sentBefore,
        Action<QueryRun> onEnded,
        [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        var plan = await QueryPlanner.PlanAsync(query, context, isToRun: true, cancellationToken).ConfigureAwait(false);
        var failed = new FailedFormulas(context);
        var run = new QueryRun(plan, context.Metadata, context.Gateway, context.ItemVersions, new UnsendableKeys(context), failed, sentBefore, cancellationToken);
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
            failed.Warn();
            onEnded(run);
        }
    }
}
