using SharePoint.Lists.Gateway;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// A page of the query's items, with the items its rows reach by each navigation path. The steps that fill its navigations start from
/// these, and not from what the navigations hold: on an instance an earlier page reached too, the caller may have changed them.
/// </summary>
/// <param name="rows">The page's rows.</param>
/// <param name="selection">What was read of the query's own items, with those rows.</param>
internal sealed class ItemPage(IReadOnlyList<SharePointRow> rows, Selection selection)
{
    private readonly Dictionary<string, List<QueryItem>> _reached = new(StringComparer.Ordinal);

    public IReadOnlyList<SharePointRow> Rows { get; } = rows;

    /// <summary>The item of each row.</summary>
    public IReadOnlyList<QueryItem> Items => ReachedBy(string.Empty);

    /// <summary>Notes that a row reaches an item.</summary>
    /// <param name="navigation">The navigation path to it from the query's Entity; empty for the row's own item.</param>
    /// <param name="item">The item.</param>
    public void Reach(string navigation, QueryItem item)
    {
        if (!_reached.TryGetValue(navigation, out var items))
        {
            _reached.Add(navigation, items = new(Rows.Count)); // Every path but a collection's leads a row to one item at most.
        }

        items.Add(item);
    }

    /// <summary>The page's rows, if they hold what a step would fetch of the same items; none, if they do not.</summary>
    /// <param name="wanted">What the step reads of an item.</param>
    public IReadOnlyList<SharePointRow> RowsWith(Selection wanted) => selection.Covers(wanted) ? Rows : [];

    /// <summary>The items reached by a navigation path from the query's Entity, in the order of the rows: one that several reach comes for each.</summary>
    public IReadOnlyList<QueryItem> ReachedBy(string navigation) => _reached.TryGetValue(navigation, out var items) ? items : [];

    /// <summary>Hands every item it reached to the caller, once its navigations are filled.</summary>
    public void PassOn()
    {
        foreach (var item in _reached.Values.SelectMany(items => items))
        {
            item.PassOn();
        }
    }
}
