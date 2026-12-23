using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// The requests of a query filtered on more ids than one CAML <c>In</c> takes: one per <see cref="CamlWhere.MaxInValues"/> ids.
/// One request with an <c>Or</c> of <c>In</c>s gives the same items several times slower (1,000 ids of 10,000 items: 1.2 s
/// against 0.4 s, measured on a tenant), and of a column that holds several ids it gives the wrong ones (<see cref="CamlWhere"/>).
/// </summary>
/// <remarks>
/// Only ids are split this way. They are whole numbers and every item has one, so no item matches two requests, and with the
/// lowest first the items come in the order one request gives them. An item whose column holds several ids may match two, and is returned
/// once (<see cref="QueryPlanStep.MayRepeatItems"/>). Of text SharePoint may find two values equal that .NET does not.
/// </remarks>
internal static class IdChunks
{
    /// <summary>
    /// The condition, among those of a filter that must all hold, that asks for more ids than one <c>In</c> takes; <c>null</c> if none does.
    /// Of two, the one on a column that holds several: an <c>Or</c> does for the other.
    /// </summary>
    public static InFilter? ManyIn(Filter filter) =>
        filter.Conditions.OfType<InFilter>().Where(IsManyIds).OrderByDescending(many => many.Column.HoldsSeveral).FirstOrDefault();

    /// <summary>The requests of a query with a filter that asks for many ids.</summary>
    /// <param name="filter">The query's filter.</param>
    /// <param name="many">Its condition that asks for them (<see cref="ManyIn"/>).</param>
    /// <param name="caml">The CAML of the query with another filter.</param>
    public static QueryRequests.PerIds Of(Filter filter, InFilter many, Func<Filter, string> caml)
    {
        var ids = many.Values.Distinct().Order().ToList();
        return new QueryRequests.PerIds(
            ids.Chunk(CamlWhere.MaxInValues)
                .Select(chunk => many with { Values = chunk })
                .Select(some => caml(filter.MapLeaves(leaf => ReferenceEquals(leaf, many) ? some : leaf)))
                .ToList(),
            many.Column,
            ids.Count);
    }

    private static bool IsManyIds(InFilter filter) =>
        (filter.Column == FilterColumn.Id || filter.Column.IsOfSeveralIds) && filter.Values.Distinct().Count() > CamlWhere.MaxInValues;
}
