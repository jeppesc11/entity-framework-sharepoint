using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Reverse Walks: a condition on a related List's columns that SharePoint cannot evaluate inside the query on the
/// Referencing List, because it crosses a Logical Relationship or a multi-value lookup, or asks something of a related column that a
/// Server Join does not tell, runs on the Referenced List first. The ids or keys of the items it finds are passed, in chunks of at most 500,
/// into the query on the Referencing List. Both requests filter on the server; no List is loaded whole.
/// </summary>
internal sealed partial class QueryPlanner
{
    /// <summary>A condition on the Referenced List of <paramref name="Relationship"/>, with its columns on that List.</summary>
    private sealed record ReverseWalkFilter(Relationship Relationship, Filter Filter);

    /// <summary>
    /// Splits the conditions joined by <c>And</c> at the top of the query's filter into those that run in the query on the
    /// Referencing List, and those that need a Reverse Walk, which must all cross one Relationship and are joined into one
    /// filter on its Referenced List. Over a Lookup Relationship, a condition runs inside the Server Join when all that it asks of
    /// related columns does (<see cref="FiltersThroughJoin"/>), told apart by the Referenced List's schema, and
    /// so does one on whether there is a related item, unless a Reverse Walk is needed anyway.
    /// </summary>
    private async Task<(Filter? Remaining, ReverseWalkFilter? Walk)> SplitOffReverseWalkAsync()
    {
        var (remaining, walked) = (new List<Filter>(), new List<Filter>());
        Relationship? crossed = null;
        foreach (var condition in _query.Filter?.Conditions ?? [])
        {
            if (!await NeedsReverseWalkAsync(condition).ConfigureAwait(false))
            {
                remaining.Add(condition);
                continue;
            }

            crossed = CrossedBy(condition, crossed);
            walked.Add(condition);
        }

        if (crossed is null)
        {
            return (AllOf(remaining), null);
        }

        // Whether there is an item, a walk tells as well as a Server Join does. After r.Customer != null && r.Customer.Cost != 5 the query then
        // goes by the lookup's id alone, which SharePoint answers on a List past the list view threshold too.
        var item = FilterColumn.ItemOf(crossed);
        walked.AddRange(remaining.Where(IsOnItem));
        remaining.RemoveAll(IsOnItem);
        return (AllOf(remaining), new ReverseWalkFilter(crossed, AllOf(walked.Select(OnItsOwnList))!));

        bool IsOnItem(Filter condition) => condition.Columns.All(column => column == item);
    }

    /// <summary>A condition on the items that a Relationship leads to as one on their own List.</summary>
    private static Filter OnItsOwnList(Filter condition) =>
        (condition is AnyItemFilter any ? any.Condition : condition).MapColumns(column => column with { Via = null, RelatedColumn = null });

    /// <summary>A filter matching what all of these match; <c>null</c> for none.</summary>
    private static Filter? AllOf(IEnumerable<Filter> filters) =>
        filters.Aggregate((Filter?)null, (all, filter) => all is null ? filter : new AndFilter(all, filter));

    /// <summary>The Relationship that a condition needing a Reverse Walk crosses, on its own and like the conditions before it.</summary>
    /// <param name="condition">The condition.</param>
    /// <param name="before">The Relationship that those before it cross; <c>null</c> for the first.</param>
    private Relationship CrossedBy(Filter condition, Relationship? before)
    {
        var related = condition.Columns.Where(c => c.Via is not null).ToList();
        var relationships = related.Select(c => c.Via!).Distinct().ToList();
        if (relationships.Count > 1 || related.Count < condition.Columns.Count())
        {
            throw new NotSupportedException(
                $"The filter on Entity '{_query.Root.Name}' combines a condition on {Describe(related)}, which needs a Reverse Walk, " +
                "with conditions on other columns or Relationships in one Or or negation. A Reverse Walk filters the " +
                "Referenced List on its own, so its condition must stand alone: join it to the rest of the filter with &&.");
        }

        var crossed = relationships[0];
        if (before is not null && before != crossed)
        {
            throw new NotSupportedException(
                $"The filter on Entity '{_query.Root.Name}' needs Reverse Walks across both '{before}' and '{crossed}', " +
                "but a query runs at most one Reverse Walk. Filter across one of them on a Text column of a Lookup " +
                "Relationship, or run two queries.");
        }

        return crossed is MultiLookupRelationship several && (before is not null || condition is not AnyItemFilter)
            ? throw SeveralItems(several)
            : crossed;
    }

    /// <summary>The error for a filter that asks more than once for an item of a multi-value lookup: each condition may be met by another item.</summary>
    private NotSupportedException SeveralItems(MultiLookupRelationship lookup)
    {
        var (navigation, id) = (lookup.Navigation.Name, lookup.Referenced.IdProperty.Name);
        return new(
            $"The filter on Entity '{_query.Root.Name}' asks more than once for an item of '{lookup}' that meets a condition. Another item may meet each, so " +
            $"each needs a Reverse Walk of its own, but a query runs at most one. If one item is to meet them all, put them in one {navigation}.Any(...). " +
            $"Otherwise find the ids of the items for one of them first, and ask for those with {navigation}.Any(i => ids.Contains(i.{id})).");
    }

    private async Task<bool> NeedsReverseWalkAsync(Filter condition)
    {
        foreach (var leaf in condition.Leaves.Where(l => l.Column.Via is not null))
        {
            var column = leaf.Column;
            if (column.Via is not SingleLookupRelationship lookup)
            {
                return true;
            }

            // Whether there is an item, the join tells.
            if (column == FilterColumn.ItemOf(lookup))
            {
                continue;
            }

            if (column.RelatedColumn is null || !FiltersThroughJoin(leaf, (await ReferencedColumnsAsync(lookup).ConfigureAwait(false))[column.RelatedColumn]))
            {
                return true;
            }
        }

        return false;
    }

    private static string Describe(IEnumerable<FilterColumn> related) =>
        string.Join(", ", related.Select(c => $"column '{c.ColumnName}' of List {c.Via!.Referenced.List} across '{c.Via}'").Distinct());

    /// <summary>
    /// The requests of a query after a Reverse Walk on the Referenced List: each keeps the items of the Referencing List whose
    /// lookup column (by id) or referencing key holds one of a chunk of the keys the walk found.
    /// </summary>
    /// <param name="walk">What the walk filters on.</param>
    /// <param name="filter">The rest of the query's filter; <c>null</c> for none.</param>
    /// <param name="segment">The query's own segment, whose joins the query makes.</param>
    private async Task<QueryRequests> RequestsAfterAsync(ReverseWalkFilter walk, Filter? filter, Segment segment)
    {
        var (relationship, referenced) = (walk.Relationship, walk.Relationship.Referenced);
        var walkFilter = await TypeAsync(walk.Filter, referenced).ConfigureAwait(false);
        var walkCaml = CamlView.Of(
            relationship is LookupRelationship ? CamlScope.ItemsAndFolders : CamlScope.Of(referenced),
            [new(EntityModel.KeyColumnName), new(relationship.ReferencedColumn)],
            walkFilter);
        var walkStep = new ReverseWalkStep(relationship, _context.SiteFor(referenced.SiteRole), walkCaml, _allowIncrementalResults);

        // The column of the Referencing List that holds the keys the walk collects.
        var key = relationship switch
        {
            SingleLookupRelationship lookup => FilterColumn.LookupIdOf(lookup, isNullable: true),
            MultiLookupRelationship lookup => FilterColumn.LookupIdsOf(lookup),
            LogicalRelationship logical => await SchemaTypes.KeyColumnAsync(_query.Root, logical.ReferencingKey, _context, _cancellationToken).ConfigureAwait(false),
            _ => throw new InvalidOperationException($"Unknown Relationship {relationship}."),
        };
        var fetch = new KeyedFetch(key, [])
        {
            Around = keys => Caml(filter, segment.Joins, keys, areKeysOfSeveral: key.HoldsSeveral),

            // Of a multi-value lookup that references nothing, no item meets the condition.
            FirstChunkAlso = relationship is not MultiLookupRelationship && MatchesMissingItem(walkFilter) ? await ResolveRelatedColumnsAsync(Unreferencing(relationship), segment).ConfigureAwait(false) : null,
        };
        return new QueryRequests.PerWalkedKeys(
            await WithinThresholdAsync(walkStep).ConfigureAwait(false), fetch, IsOrdered: _query.Orderings.Count > 0);
    }

    /// <summary>
    /// The items that reference nothing, for a filter that also matches those. A related column is empty when nothing is
    /// referenced, as through a Server Join's LEFT join, so a condition such as <c>!=</c> or <c>== null</c> matches them, but
    /// the walk cannot find them. Over a Lookup Relationship they are the items whose lookup leads to no item, which a Server Join
    /// tells. Over a Logical Relationship they include items whose key no item holds, which no request can ask for, so it throws.
    /// </summary>
    /// <param name="relationship">The Relationship the walk crosses.</param>
    private NullFilter Unreferencing(Relationship relationship)
    {
        if (relationship is LookupRelationship)
        {
            return new NullFilter(FilterColumn.ItemOf(relationship), IsNull: true);
        }

        var referenced = relationship.Referenced;
        throw new NotSupportedException(
            $"The filter on {referenced.Name} across Logical Relationship '{relationship}' also matches {_query.Root.Name} items that " +
            $"reference no {referenced.Name} item, since a missing item's columns are empty, but a Reverse Walk finds only the items " +
            $"of List {referenced.List} that exist, and the items whose key no item holds cannot be asked for. " +
            "Rewrite the condition so a missing item does not match it, e.g. compare with a value rather than null, or use < and > rather than !=.");
    }

    /// <summary>Whether a filter matches an item whose columns are all empty.</summary>
    private static bool MatchesMissingItem(Filter filter) =>
        filter switch
        {
            AndFilter and => MatchesMissingItem(and.Left) && MatchesMissingItem(and.Right),
            OrFilter or => MatchesMissingItem(or.Left) || MatchesMissingItem(or.Right),
            NullFilter isNull => isNull.IsNull,
            ComparisonFilter { Operator: ComparisonOperator.Neq, Column.NeqFindsEmpty: true } => true,
            _ => false,
        };
}
