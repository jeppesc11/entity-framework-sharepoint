using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Reverse Walks: a condition on a related List's columns that SharePoint cannot evaluate inside the query on the
/// Referencing List, because it crosses a Logical Relationship or a multi-value lookup, or asks something of a related column that a
/// Server Join does not tell, runs on the Referenced List first. The ids or keys of the items it finds are passed, in chunks,
/// into the query on the Referencing List. Both requests filter on the server; no List is loaded whole.
/// </summary>
internal sealed partial class QueryPlanner
{
    /// <summary>
    /// A condition on the Referenced List of <paramref name="Relationship"/>, with its columns on that List, and <see cref="HeldId"/> for the id that the
    /// lookup to it holds.
    /// </summary>
    private sealed record ReverseWalkFilter(Relationship Relationship, Filter Filter);

    /// <summary>
    /// The id that the lookup to the walked List holds, as in <c>o.Customer!.Stage == "New" || ids.Contains(o.CustomerId)</c>. On that List it is the item's own
    /// id. But a lookup also keeps the id of an item that is gone, which no walk finds.
    /// </summary>
    private static readonly FilterColumn HeldId = new("the id that the lookup holds", ValueKind.Lookup) { LookupId = true };

    /// <summary>
    /// Splits the conditions joined by <c>And</c> at the top of the query's filter into those that run in the query on the
    /// Referencing List, and those that need a Reverse Walk, which must all cross one Relationship and are joined into one
    /// filter on its Referenced List. Over a Lookup Relationship, a condition runs inside the Server Join when all that it asks of
    /// related columns does (<see cref="FiltersThroughJoin"/>), told apart by the Referenced List's schema, and
    /// so does one on whether there is a related item, unless a Reverse Walk is needed anyway. One on a column more than one Relationship
    /// away runs inside the Server Joins, or is refused.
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
        (condition is AnyItemFilter any ? any.Condition : condition).MapColumns(column => column.Via is null ? HeldId : column with { Via = null, RelatedColumn = null });

    /// <summary>
    /// Whether a condition compares the id that the lookup of a Relationship holds with others. Whether it holds any is not one of them: SharePoint tells
    /// that only of a view that reads the lookup by its id (<see cref="CamlWhere.ReadById"/>).
    /// </summary>
    private static bool IsOnHeldId(ColumnFilter condition, Relationship relationship) =>
        relationship is SingleLookupRelationship lookup && condition is not NullFilter && condition.Column == FilterColumn.LookupIdOf(lookup);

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
        var far = related.Find(c => c.Before is not null);
        var others = condition.Leaves.Where(leaf => leaf.Column.Via is null && !IsOnHeldId(leaf, relationships[0])).ToList();
        if (relationships is [SingleLookupRelationship lookup] && far is null && others is [NullFilter whether, ..]
            && others.TrueForAll(other => other is NullFilter && other.Column == FilterColumn.LookupIdOf(lookup)))
        {
            throw WhetherItHoldsAnId(lookup, whether.IsNull, related);
        }

        if (relationships.Count > 1 || far is not null || others.Count > 0)
        {
            throw new NotSupportedException(
                $"The filter on Entity '{_query.Root.Name}' combines a condition on {Describe(related)} with conditions on other columns or relationships, by || or in a negation. " +
                "The library finds the related items first, in a query of their own, so what it asks of them must stand alone, but for the id that a lookup to that List holds: " +
                $"join it to the rest of the filter with &&, or {SeveralRelationships.Instead(far?.Followed.First() ?? relationships[0])}.");
        }

        var crossed = relationships[0];
        if (before is not null && before != crossed)
        {
            throw new NotSupportedException(
                $"The filter on Entity '{_query.Root.Name}' has conditions across both '{before}' and '{crossed}' for which " +
                "the library finds the related items first, but it does so across one relationship in a query. Filter across one of them on a line of text, if it is a lookup, " +
                $"or {SeveralRelationships.Instead(crossed)}.");
        }

        return crossed is MultiLookupRelationship several && (before is not null || condition is not AnyItemFilter)
            ? throw SeveralItems(several)
            : crossed;
    }

    /// <summary>
    /// The error for <c>o.CustomerId == null || o.Customer.City == "Aarhus"</c>. SharePoint tells whether a lookup holds an id only of a view that reads it by that
    /// (<see cref="IsOnHeldId"/>), but of any whether there is an item.
    /// </summary>
    private NotSupportedException WhetherItHoldsAnId(SingleLookupRelationship lookup, bool isNull, IEnumerable<FilterColumn> related)
    {
        var (item, asked) = ($"i.{lookup.Navigation.Name}", isNull ? "== null" : "!= null");
        return new(
            $"The filter on Entity '{_query.Root.Name}' combines a condition on {Describe(related)} with one on whether the lookup holds an id, by || or in a negation. " +
            "The library finds the related items first, in a query of their own, and beside that it can only ask whether there is an item: write " +
            $"{item} {asked} in place of {(lookup.IdProperty is { } id ? $"i.{id.Name}" : $"{item}!.{lookup.Referenced.IdProperty.Name}")} {asked}. An item that is deleted then counts as none.");
    }

    /// <summary>The error for a filter that asks more than once for an item of a multi-value lookup: each condition may be met by another item.</summary>
    private NotSupportedException SeveralItems(MultiLookupRelationship lookup)
    {
        var (navigation, id) = (lookup.Navigation.Name, lookup.Referenced.IdProperty.Name);
        return new(
            $"The filter on Entity '{_query.Root.Name}' asks more than once for an item of '{lookup}' that meets a condition. Another item may meet each, so " +
            $"the library would have to find the items for each of them first, but it does so once in a query. If one item is to meet them all, put them in one {navigation}.Any(...). " +
            $"Otherwise find the ids of the items for one of them first, and ask for those with {navigation}.Any(i => ids.Contains(i.{id})).");
    }

    private async Task<bool> NeedsReverseWalkAsync(Filter condition)
    {
        foreach (var column in condition.Columns.Where(c => c.Via is not null))
        {
            if (column.Via is not SingleLookupRelationship lookup)
            {
                return true;
            }

            // Whether there is an item, the join tells.
            if (column == FilterColumn.ItemOf(lookup))
            {
                continue;
            }

            if (column.RelatedColumn is { } related && FiltersThroughJoin((await ColumnTypesAsync(lookup).ConfigureAwait(false))[related]))
            {
                continue;
            }

            if (column.Before is not null)
            {
                throw new NotSupportedException(
                    $"The filter on Entity '{_query.Root.Name}' has a condition on {Describe([column])}, but {SeveralRelationships.Limit}. " +
                    $"Instead, {SeveralRelationships.Instead(column.Followed.First())}.");
            }

            return true;
        }

        return false;
    }

    private static string Describe(IEnumerable<FilterColumn> related) =>
        string.Join(", ", related.Select(c => $"column '{c.ColumnName}' of List {c.Via!.Referenced.List} across '{string.Join("' and '", c.Followed)}'").Distinct());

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
        Unreferencing(relationship, walk.Filter); // Refuses what it can tell without the columns, before their List is asked for them.
        var (asked, lacked) = await TypeAsync(walk.Filter, referenced).ConfigureAwait(false);
        var walkCaml = CamlView.Of(
            relationship is LookupRelationship ? CamlScope.ItemsAndFolders : CamlScope.Of(referenced),
            [new(EntityModel.KeyColumnName), new(relationship.ReferencedColumn)],
            asked.MapColumns(column => column == HeldId ? FilterColumn.Id : column));
        var filteredOn = asked.Columns.Select(column => column.ColumnName).ToHashSet(StringComparer.Ordinal);
        var walkStep = new ReverseWalkStep(relationship, _context.SiteFor(referenced.SiteRole), walkCaml, filteredOn, _allowIncrementalResults) { LackedChoices = lacked };

        // The column of the Referencing List that holds the keys the walk collects.
        var key = relationship switch
        {
            SingleLookupRelationship lookup => FilterColumn.LookupIdOf(lookup),
            MultiLookupRelationship lookup => FilterColumn.LookupIdsOf(lookup),
            LogicalRelationship logical => await SchemaTypes.KeyColumnAsync(_query.Root, logical.ReferencingKey, _context, _cancellationToken).ConfigureAwait(false),
            _ => throw new InvalidOperationException($"Unknown Relationship {relationship}."),
        };
        var isOrdered = _query.Orderings.Count > 0;
        var fetch = new KeyedFetch(key, [])
        {
            KeysPerRequest = OrderLimit.KeysPerRequest(key, isOrdered),
            Around = keys => Caml(filter, segment.Joins, keys, areKeysOfSeveral: key.HoldsSeveral),

            FirstChunkAlso = Unreferencing(relationship, asked) is { } unreferencing ? await ResolveRelatedColumnsAsync(unreferencing, segment).ConfigureAwait(false) : null,
        };
        var requests = new QueryRequests.PerWalkedKeys(await WithinThresholdAsync(walkStep).ConfigureAwait(false), fetch, isOrdered)
        {
            Known = MetById(asked).ToList(),
        };
        return isOrdered && requests.Known.Count > fetch.KeysPerRequest
            ? throw OrderLimit.Passed(_query.Root, segment.Site, requests, found: null, requests.Known.Count)
            : requests;
    }

    /// <summary>
    /// The items that reference nothing and that a filter matches too; <c>null</c> for none. A related column is empty when nothing is
    /// referenced, as through a Server Join's LEFT join, so a condition such as <c>!=</c> or <c>== null</c> matches them, but
    /// the walk cannot find them. Over a Lookup Relationship they are the items whose lookup leads to no item, which a Server Join
    /// tells. Over a Logical Relationship they include items whose key no item holds, which no request can ask for, so it throws.
    /// </summary>
    /// <param name="relationship">The Relationship the walk crosses.</param>
    /// <param name="asked">The filter, on the Referenced List.</param>
    private Filter? Unreferencing(Relationship relationship, Filter asked)
    {
        // Of a multi-value lookup that references nothing, no item meets the condition.
        var missing = relationship is MultiLookupRelationship ? Filter.Nothing : AskedOfMissingItem(asked);
        var known = MetById(asked);
        if (missing == Filter.Nothing || missing.Implies(leaf => leaf.Column == HeldId && MetById(leaf) is { Count: > 0 } ids && ids.IsSubsetOf(known)))
        {
            return null;
        }

        if (relationship is SingleLookupRelationship lookup)
        {
            var held = FilterColumn.LookupIdOf(lookup);
            return Filter.Both(new NullFilter(FilterColumn.ItemOf(relationship), IsNull: true), missing.MapColumns(column => column == HeldId ? held : column));
        }

        var referenced = relationship.Referenced;
        throw new NotSupportedException(
            $"The filter on {referenced.Name} across Logical Relationship '{relationship}' also matches {_query.Root.Name} items that " +
            $"reference no {referenced.Name} item, since a missing item's columns are empty. But the library finds the related items first, and so only the items " +
            $"of List {referenced.List} that exist, and the items whose key no item holds cannot be asked for. " +
            "Rewrite the condition so a missing item does not match it, e.g. compare with a value rather than null, or use < and > rather than !=.");
    }

    /// <summary>What a filter asks of an item that is missing. Its columns are all empty, but the lookup may still hold its id.</summary>
    private static Filter AskedOfMissingItem(Filter filter) =>
        filter switch
        {
            AndFilter and => Filter.Both(AskedOfMissingItem(and.Left), AskedOfMissingItem(and.Right)),
            OrFilter or => Filter.Either(AskedOfMissingItem(or.Left), AskedOfMissingItem(or.Right)),
            ColumnFilter { Column: var column } when column == HeldId => filter,
            NullFilter { IsNull: true } or ComparisonFilter { Operator: ComparisonOperator.Neq, Column.NeqFindsEmpty: true } => Filter.Everything,
            _ => Filter.Nothing,
        };

    /// <summary>The ids of which a lookup has only to hold one for the filter to match, whatever the item is, and whether there still is one or not.</summary>
    private static HashSet<object> MetById(Filter filter) =>
        filter switch
        {
            AndFilter and => [.. MetById(and.Left).Intersect(MetById(and.Right))],
            OrFilter or => [.. MetById(or.Left).Union(MetById(or.Right))],
            ComparisonFilter { Operator: ComparisonOperator.Eq } one when one.Column == HeldId => [one.Value],
            InFilter some when some.Column == HeldId => [.. some.Values],
            _ => [],
        };
}
