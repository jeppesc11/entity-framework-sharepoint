using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Fills a Logical Relationship's navigation on the referencing items a page reached: the query's items, an
/// In-Memory Join's, or the navigation Entities of a Server Join from either. The referencing keys no earlier page
/// looked up are fetched from the Referenced List in chunks, and each item gets the referenced item holding its key,
/// or <c>null</c> if none does or no query can carry the key. Keys are compared as values of the key property, so a Number column's double matches
/// an int key. Of text, it is SharePoint that says which item a key finds. Two items holding one key fail the query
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
        referencing.ForEach(reference => reference.Item.LeadsOnBy(relationship));
        var pending = referencing
            .Select(reference => reference.Key)
            .OfType<object>()
            .Where(key => !_matches.ContainsKey(key))
            .Distinct(KeyComparer.ButForCase)
            .ToList();
        return PassBy(async cancellationToken =>
        {
            var holders = await HoldersOfAsync(pending, cancellationToken).ConfigureAwait(false);
            return () =>
            {
                foreach (var key in pending)
                {
                    _matches[key] = holders.TryGetValue(key, out var row) ? materializer.Resolve(row, page) : null;
                }

                foreach (var (item, key) in referencing)
                {
                    item.SetNavigation(join.Include, key is null ? null : _matches[key]?.Instance);
                }
            };
        });
    }

    /// <summary>The row that each key leads to, for the keys that lead to one.</summary>
    /// <remarks>
    /// SharePoint does not say by which key it found an item, and which texts it takes for one depends on the language of the Site. So an item whose own key is
    /// among those asked for is that one's, and any other must be of a key that some Site takes for the item's own. If it may have been found by more than one of the
    /// keys, SharePoint is asked again, for each of them without the others. That takes two ways to write a key in one query, so an ordinary one sends no more.
    /// An item that was found only since SharePoint passes over some characters is of none of the keys: it has one of its own, by which others ask for it.
    /// </remarks>
    /// <exception cref="InvalidOperationException">One of the keys leads to two items, or an item was found by none that the library can tell.</exception>
    private async Task<Dictionary<object, SharePointRow>> HoldersOfAsync(IReadOnlyList<object> keys, CancellationToken cancellationToken)
    {
        var alike = keys.Distinct(KeyComparer.OnEverySite).ToLookup(key => key, KeyComparer.ButForIgnored);
        var rows = (await RowsAsync(keys, cancellationToken).ConfigureAwait(false)).Select(row => (Key: KeyOf(row, alike), Row: row)).ToList();

        var wanted = keys.ToHashSet(KeyComparer.OnEverySite);
        var holders = new Dictionary<object, SharePointRow>(KeyComparer.OnEverySite);
        foreach (var (key, row) in rows.Where(found => wanted.Contains(found.Key)))
        {
            Hold(holders, key, row);
        }

        var unclear = new List<(object Key, int Turn)>();
        foreach (var found in rows.ToLookup(found => found.Key, KeyComparer.ButForIgnored))
        {
            var ways = alike[found.Key].ToList();
            var ofItems = found.ToLookup(item => item.Key, item => item.Row, KeyComparer.OnSomeSite);
            var withoutOwn = ways.FindAll(key => !holders.ContainsKey(key) && ofItems.Contains(key));
            if (ways.Count > 1)
            {
                unclear.AddRange(withoutOwn.Select((key, turn) => (key, turn)));
            }
            else if (withoutOwn.Count == 1)
            {
                foreach (var row in ofItems[ways[0]])
                {
                    Hold(holders, ways[0], row);
                }
            }
        }

        // One request for the first of the keys that may be one, another for the second: so no item found can be of two keys in a request.
        foreach (var turn in unclear.GroupBy(key => key.Turn, key => key.Key))
        {
            var asked = turn.ToLookup(key => key, KeyComparer.ButForIgnored);
            foreach (var row in await RowsAsync(turn, cancellationToken).ConfigureAwait(false))
            {
                var ofItem = KeyOf(row, asked);
                var key = asked[ofItem].Single();
                if (KeyComparer.OnSomeSite.Equals(key, ofItem))
                {
                    Hold(holders, key, row);
                }
            }
        }

        return holders;
    }

    /// <summary>
    /// The key that a row holds, converted the way the key property is, e.g. a double to an int. An empty text is a key here: SharePoint may find one by a key of which it passes over every
    /// character.
    /// </summary>
    /// <exception cref="InvalidOperationException">No Site was seen to take one of the keys asked for as this one.</exception>
    private object KeyOf(SharePointRow row, ILookup<object, object> asked)
    {
        var key = materializer.KeyOf(row, join.Relationship.ReferencedKey) ?? "";
        return asked.Contains(key) ? key : throw KeyNotAskedFor(row);
    }

    private void Hold(Dictionary<object, SharePointRow> holders, object key, SharePointRow row)
    {
        if (!holders.TryAdd(key, row) && holders[key].Id != row.Id)
        {
            throw SharedKey(holders[key], row);
        }
    }

    /// <summary>
    /// The error for an item that SharePoint found by one of the keys, though it holds none that the library takes for the same on any Site. Were it passed
    /// over, the items that point at it would seem to point at none.
    /// </summary>
    private InvalidOperationException KeyNotAskedFor(SharePointRow row)
    {
        var (related, referencedKey) = (Step.Entity, join.Relationship.ReferencedKey);
        return new InvalidOperationException(
            $"Logical Relationship '{join.Relationship}' got item {row.Id} of List {related.List} on Site {Step.Site} (Site Role {related.SiteRole}) from " +
            $"SharePoint, but its '{related.Name}.{referencedKey.Property.Name}', in column '{referencedKey.ColumnName}', is none of the keys asked for. " +
            "SharePoint takes some texts for equal that the library does not know of. " +
            $"So it cannot be told which {join.Relationship.Referencing.Name} items point at this one. Write the key the same way in both Lists.");
    }

    private InvalidOperationException SharedKey(SharePointRow first, SharePointRow second)
    {
        var (related, referencedKey) = (Step.Entity, join.Relationship.ReferencedKey);
        return new InvalidOperationException(
            $"Logical Relationship '{join.Relationship}' found more than one item with the same key in List {related.List} on Site {Step.Site} " +
            $"(Site Role {related.SiteRole}): items {first.Id} and {second.Id} both hold it in column '{referencedKey.ColumnName}'. " +
            $"The referenced key '{related.Name}.{referencedKey.Property.Name}' must be unique on the Referenced List. To SharePoint, texts that differ only in case " +
            "or in spaces at the end are one key, and so are some others, such as those with ß and ss, or with characters that nobody sees; " +
            "fix the duplicate in SharePoint, or enforce unique values on the column.");
    }
}
