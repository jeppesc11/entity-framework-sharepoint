using System.Collections;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Fills a multi-value lookup's collection navigation on the referencing items a page reached (an In-Memory Join by id): the query's
/// items, those of an In-Memory Join, or the navigation Entities of a Server Join from either. The referenced items are fetched by id in
/// chunks, and each collection lists its items in the order of the lookup's values. An item met before, on an earlier page or through
/// any other step, is the same instance.
/// </summary>
internal sealed class MultiLookupJoinFiller(KeyedStep step, MultiLookupJoin join, StepReader reader, Materializer materializer, SelectedItems items)
    : NavigationFiller(step, reader)
{
    /// <summary>The ids that the step has asked for so far in this run.</summary>
    private readonly HashSet<int> _asked = [];

    public override Pass PassFor(ItemPage page)
    {
        var relationship = join.Relationship;
        var referencing = page.ReachedBy(join.Referencing).Distinct().Select(item => (Item: item, Ids: item.IdsIn(relationship))).ToList();
        referencing.ForEach(reference => reference.Item.LeadsOnBy(relationship));
        var wanted = referencing.SelectMany(reference => reference.Ids).Distinct().Where(IsWanted).ToList();
        _asked.UnionWith(wanted);
        return PassBy(async cancellationToken =>
        {
            var rows = await RowsByIdAsync(page, wanted, cancellationToken).ConfigureAwait(false);
            return () => Fill(rows);
        });

        void Fill(IReadOnlyList<SharePointRow> rows)
        {
            var pending = wanted.ToHashSet();
            foreach (var row in rows)
            {
                if (pending.Remove(row.Id))
                {
                    materializer.Resolve(row, page);
                }
            }

            if (pending.Count > 0)
            {
                throw NoSuchItem(pending.First(), $"The In-Memory Join for '{relationship}'", $"lookup column '{relationship.LookupColumn}'");
            }

            foreach (var (item, ids) in referencing)
            {
                item.SetNavigation(join.Include, CollectionOf(ids));
            }
        }
    }

    /// <summary>
    /// Whether an item has to be fetched. One that the query has met needs no fetch, unless the query goes on from the items of this step: it
    /// does so by the rows that the step itself has read.
    /// </summary>
    private bool IsWanted(int id) => join.LeadsOn ? !_asked.Contains(id) : items.Find(id) is null;

    /// <summary>The items with these ids, as a <see cref="List{T}"/> of their Entity, which any collection navigation accepts.</summary>
    private IList CollectionOf(IReadOnlyList<int> ids)
    {
        var collection = (IList)Activator.CreateInstance(typeof(List<>).MakeGenericType(Step.Entity.ClrType))!;
        foreach (var id in ids)
        {
            collection.Add(items.Find(id)?.Instance);
        }

        return collection;
    }
}
