using SharePoint.Lists.Gateway;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Fills the navigations a step fetched by key is for, a page of the query's items at a time. There is one kind for each
/// <see cref="Fill"/>: they differ in the keys they fetch by, and in how the items fetched find their place.
/// </summary>
/// <param name="step">The step.</param>
/// <param name="reader">Reads the step's List.</param>
internal abstract class NavigationFiller(KeyedStep step, StepReader reader)
{
    public KeyedStep Step { get; } = step;

    /// <summary>What the step does for a page. Every step of a round is asked before any of them fetches.</summary>
    public abstract Pass PassFor(ItemPage page);

    /// <summary>What the step does for a page, given the keys it holds that are to be fetched.</summary>
    /// <param name="keys">The keys.</param>
    /// <param name="fill">Fills the navigations from the rows fetched.</param>
    protected Pass PassBy(IReadOnlyList<object> keys, Action<IReadOnlyList<SharePointRow>> fill) =>
        PassBy(async cancellationToken =>
        {
            var rows = await RowsAsync(keys, cancellationToken).ConfigureAwait(false);
            return () => fill(rows);
        });

    /// <summary>What the step does for a page, given how it fetches.</summary>
    /// <param name="fetchAsync">Fetches, and gives what fills the navigations. Steps on other Sites may fetch at the same time, so it materializes nothing itself.</param>
    protected Pass PassBy(Func<CancellationToken, Task<Action>> fetchAsync) => new(Step.Site, fetchAsync);

    /// <summary>The rows of the step's List that hold one of these keys; no keys, and nothing is requested.</summary>
    protected async Task<IReadOnlyList<SharePointRow>> RowsAsync(IEnumerable<object> keys, CancellationToken cancellationToken)
    {
        var rows = new List<SharePointRow>();
        await foreach (var row in reader.RowsAsync(Step.KeyedFetch, keys, cancellationToken).ConfigureAwait(false))
        {
            rows.Add(row);
        }

        return rows;
    }

    /// <summary>What the step does for a page, if it fetches by the ids of items.</summary>
    /// <remarks>
    /// An item may be one of the page's own, as a task is that another one there is part of. If the query has read as much of those as the step
    /// would, the row is there already, and only the others are asked for. Of what the step has SharePoint join to its items, it says nothing.
    /// </remarks>
    /// <param name="page">The page.</param>
    /// <param name="ids">The ids.</param>
    /// <param name="fill">Fills the navigations from the rows of the items.</param>
    protected Pass PassById(ItemPage page, IReadOnlyCollection<int> ids, Action<IReadOnlyList<SharePointRow>> fill)
    {
        IReadOnlyList<SharePointRow> own = Step.Joins.Count > 0 ? [] : page.RowsWith(Step.Selection).IntersectBy(ids, row => row.Id).ToList();
        return PassBy(ids.Except(own.Select(row => row.Id)).Cast<object>().ToList(), rows => fill([.. own, .. rows]));
    }

    /// <summary>The error for an item an earlier step referenced but this one did not find.</summary>
    /// <param name="id">The item's id.</param>
    /// <param name="fetch">What fetched it.</param>
    /// <param name="referencedBy">What referenced it.</param>
    protected InvalidOperationException NoSuchItem(int id, string fetch, string referencedBy) =>
        new($"{fetch} found no item {id} in List {Step.Entity.List} on Site {Step.Site} (Site Role {Step.Entity.SiteRole}), " +
            $"though {referencedBy} referenced it. The item may have been deleted while the query ran, or whoever is signed in may have no access to it.");
}

/// <summary>What one step fetched by key does for one page: it fetches rows by the keys the page holds, and fills navigations from them.</summary>
/// <param name="site">The Site it fetches from.</param>
/// <param name="fetchAsync">Fetches the rows, and gives what fills the navigations from them.</param>
internal sealed class Pass(Uri site, Func<CancellationToken, Task<Action>> fetchAsync)
{
    private Action? _fill;

    /// <summary>The Site it fetches from.</summary>
    public Uri Site { get; } = site;

    public async Task FetchAsync(CancellationToken cancellationToken) => _fill = await fetchAsync(cancellationToken).ConfigureAwait(false);

    /// <summary>Fills the navigations, once the rows are fetched.</summary>
    public void Fill() => _fill?.Invoke();
}
