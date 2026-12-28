using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Fills a Logical Relationship's navigation on the referencing items a page reached: the query's items, an
/// In-Memory Join's, or the navigation Entities of a Server Join from either. The referencing keys no earlier page
/// looked up are fetched from the Referenced List in chunks, and each item gets the referenced item holding its key,
/// or <c>null</c> if none does or no request can carry the key. Keys are compared as values of the key property, so a Number column's double matches
/// an int key, and text as SharePoint compares it (<see cref="KeyComparer.AsSharePoint"/>). Two items holding one key fail the query
/// rather than letting an arbitrary one win, and so does one holding none of the keys asked for, rather than be lost.
/// </summary>
internal sealed class LogicalJoinFiller(KeyedStep step, LogicalJoin join, StepReader reader, Materializer materializer, UnsendableKeys unsendable)
    : NavigationFiller(step, reader)
{
    /// <summary>
    /// The referenced item of every key looked up so far in this run, or <c>null</c> for a key no item holds: a key referenced
    /// on many pages is fetched once and yields one instance.
    /// </summary>
    private readonly Dictionary<object, QueryItem?> _matches = new(KeyComparer.ButForCase);

    public override Pass PassFor(ItemPage page)
    {
        var relationship = join.Relationship;
        var referencing = page.ReachedBy(join.Referencing).Distinct()
            .Select(item => (Item: item, Key: unsendable.LeaveOut(
                relationship.ReferencingKey.ValueOf(item.Instance), relationship.Referencing, item.Id, relationship.ReferencingKey.ColumnName)))
            .ToList();
        var pending = referencing
            .Select(reference => reference.Key)
            .OfType<object>()
            .Where(key => !_matches.ContainsKey(key))
            .Distinct(KeyComparer.ButForCase)
            .ToList();
        return PassBy(pending, rows =>
        {
            var holders = HoldersOf(pending, rows);
            foreach (var key in pending)
            {
                _matches[key] = holders.TryGetValue(key, out var row) ? materializer.Resolve(row, page) : null;
            }

            foreach (var (item, key) in referencing)
            {
                item.SetNavigation(join.Include, key is null ? null : _matches[key]?.Instance);
            }
        });
    }

    /// <summary>The row that holds each key, for the keys that one does.</summary>
    /// <exception cref="InvalidOperationException">Two items hold one of the keys, or an item holds none of them.</exception>
    private Dictionary<object, SharePointRow> HoldersOf(IReadOnlyList<object> keys, IReadOnlyList<SharePointRow> rows)
    {
        var wanted = keys.ToHashSet(KeyComparer.AsSharePoint);
        var holders = new Dictionary<object, SharePointRow>(KeyComparer.AsSharePoint);
        foreach (var row in rows)
        {
            // The materializer converts the row's key value the way it converts the key property, e.g. a double to an int.
            if (materializer.KeyOf(row, join.Relationship.ReferencedKey) is not { } key || !wanted.Contains(key))
            {
                throw KeyNotAskedFor(row);
            }

            if (!holders.TryAdd(key, row) && holders[key].Id != row.Id)
            {
                throw SharedKey(holders[key], row);
            }
        }

        return holders;
    }

    /// <summary>
    /// The error for an item that SharePoint found by one of the keys, though it holds none of them as the library compares them. Were it passed over,
    /// the items that point at it would seem to point at none. That still happens to a key that is asked for together with the item's own, since SharePoint
    /// does not say by which key it found an item. Nothing warns of it: only SharePoint knows whether the two are one to it.
    /// </summary>
    private InvalidOperationException KeyNotAskedFor(SharePointRow row)
    {
        var (related, referencedKey) = (Step.Entity, join.Relationship.ReferencedKey);
        return new InvalidOperationException(
            $"Logical Relationship '{join.Relationship}' got item {row.Id} of List {related.List} on Site {Step.Site} (Site Role {related.SiteRole}) from " +
            $"SharePoint, but its '{related.Name}.{referencedKey.Property.Name}', in column '{referencedKey.ColumnName}', is none of the keys asked for. " +
            $"SharePoint takes some texts for equal that the library does not, which only disregards {KeyComparer.Disregarded}. " +
            $"So it cannot be told which {join.Relationship.Referencing.Name} items point at this one. Write the key the same way in both Lists.");
    }

    private InvalidOperationException SharedKey(SharePointRow first, SharePointRow second)
    {
        var (related, referencedKey) = (Step.Entity, join.Relationship.ReferencedKey);
        return new InvalidOperationException(
            $"Logical Relationship '{join.Relationship}' found more than one item with the same key in List {related.List} on Site {Step.Site} " +
            $"(Site Role {related.SiteRole}): items {first.Id} and {second.Id} both hold it in column '{referencedKey.ColumnName}'. " +
            $"The referenced key '{related.Name}.{referencedKey.Property.Name}' must be unique on the Referenced List, and texts that differ only in " +
            $"{KeyComparer.Disregarded} are one key, as they are to SharePoint; " +
            "fix the duplicate in SharePoint, or enforce unique values on the column.");
    }
}
