using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Fills a Logical Relationship's navigation on the referencing items a page reached: the query's items, an
/// In-Memory Join's, or the navigation Entities of a Server Join from either. The referencing keys no earlier page
/// looked up are fetched from the Referenced List in chunks, and each item gets the referenced item holding its key,
/// or <c>null</c> if none does. Keys are compared as values of the key property, so a Number column's double matches
/// an int key, and text keys match regardless of case, as SharePoint compares them. Two items holding one key fail
/// the query rather than letting an arbitrary one win.
/// </summary>
internal sealed class LogicalJoinFiller(KeyedStep step, LogicalJoin join, StepReader reader, Materializer materializer)
    : NavigationFiller(step, reader)
{
    /// <summary>
    /// The referenced item of every key looked up so far in this run, or <c>null</c> for a key no item holds: a key referenced
    /// on many pages is fetched once and yields one instance.
    /// </summary>
    private readonly Dictionary<object, QueryItem?> _matches = new(KeyComparer.Instance);

    public override Pass PassFor(ItemPage page)
    {
        var relationship = join.Relationship;
        var referencing = page.ReachedBy(join.Referencing).Distinct()
            .Select(item => (Item: item, Key: relationship.ReferencingKey.ValueOf(item.Instance)))
            .ToList();
        var pending = referencing
            .Select(reference => reference.Key)
            .OfType<object>()
            .Where(key => !_matches.ContainsKey(key))
            .Distinct(KeyComparer.Instance)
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
                item.SetNavigation(relationship, key is null ? null : _matches[key]?.Instance);
            }
        });
    }

    /// <summary>The row that holds each key, for the keys that one does.</summary>
    /// <exception cref="InvalidOperationException">Two items hold one of the keys.</exception>
    private Dictionary<object, SharePointRow> HoldersOf(IReadOnlyList<object> keys, IReadOnlyList<SharePointRow> rows)
    {
        var wanted = keys.ToHashSet(KeyComparer.Instance);
        var holders = new Dictionary<object, SharePointRow>(KeyComparer.Instance);
        foreach (var row in rows)
        {
            // The materializer converts the row's key value the way it converts the key property, e.g. a double to an int.
            if (materializer.KeyOf(row, join.Relationship.ReferencedKey) is not { } key || !wanted.Contains(key))
            {
                continue;
            }

            if (!holders.TryAdd(key, row) && holders[key].Id != row.Id)
            {
                throw SharedKey(key, holders[key], row);
            }
        }

        return holders;
    }

    private InvalidOperationException SharedKey(object key, SharePointRow first, SharePointRow second)
    {
        var (related, referencedKey) = (Step.Entity, join.Relationship.ReferencedKey);
        return new InvalidOperationException(
            $"Logical Relationship '{join.Relationship}' found more than one item with key '{key}' in List {related.List} on Site {Step.Site} " +
            $"(Site Role {related.SiteRole}): items {first.Id} and {second.Id} both hold it in column '{referencedKey.ColumnName}'. " +
            $"The referenced key '{related.Name}.{referencedKey.Property.Name}' must be unique on the Referenced List; " +
            "fix the duplicate in SharePoint, or enforce unique values on the column.");
    }
}
