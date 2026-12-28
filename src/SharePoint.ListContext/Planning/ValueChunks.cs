using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// The requests of a query filtered on more values than one takes. Of the items' own ids, or of a column that holds several, there is one per <see cref="CamlWhere.MaxInValues"/>.
/// One request with an <c>Or</c> of <c>In</c>s gives the same items several times slower (1,000 ids of 10,000 items: 1.2 s
/// against 0.4 s, measured on a tenant), and of a column that holds several ids it gives the wrong ones (<see cref="CamlWhere"/>).
/// Of any other column there is one per <see cref="CamlWhere.MostValues"/>, so that nobody who asks for fewer pays more requests.
/// </summary>
/// <remarks>
/// No item has two ids, nor a lookup or a person two of them, so none matches two requests, and with the lowest first the items come in the order one request gives them. Any
/// other item may match two, and is returned once (<see cref="QueryPlanStep.MayRepeatItems"/>): one whose column holds several ids, or one with a text, as SharePoint may find
/// two texts equal that .NET does not.
/// </remarks>
internal static class ValueChunks
{
    /// <summary>
    /// The condition, among those of a filter that must all hold, that asks for more values than one request takes; <c>null</c> if none does.
    /// Of two, the one on a column that holds several, or else on the items' own ids: an <c>Or</c> does for the other.
    /// </summary>
    public static InFilter? ManyIn(Filter filter) =>
        filter.Conditions.OfType<InFilter>()
            .Where(some => some.Column.IsOfSeveralIds || !some.Column.HoldsSeveral)
            .Where(some => some.Values.Distinct().Count() > PerRequest(some.Column))
            .OrderByDescending(many => many.Column.HoldsSeveral).ThenByDescending(many => many.Column == FilterColumn.Id)
            .FirstOrDefault();

    /// <summary>How many values of a column one request asks for. What a formula gives may be asked for as a text and as a number.</summary>
    public static int PerRequest(FilterColumn column) =>
        column switch
        {
            _ when column == FilterColumn.Id || column.IsOfSeveralIds => CamlWhere.MaxInValues,
            { Kind: ValueKind.Calculated } => CamlWhere.MostValues / 2,
            _ => CamlWhere.MostValues,
        };

    /// <summary>The requests of a query with a filter that asks for many values.</summary>
    /// <param name="filter">The query's filter.</param>
    /// <param name="many">Its condition that asks for them (<see cref="ManyIn"/>).</param>
    /// <param name="caml">The CAML of the query with another filter.</param>
    public static QueryRequests.PerValues Of(Filter filter, InFilter many, Func<Filter, string> caml)
    {
        var column = many.Column;
        List<object> values = [.. QueryRequests.PerValues.AreIds(column) ? many.Values.Distinct().Order() : many.Values.Distinct()];
        return new QueryRequests.PerValues(
            values.Chunk(PerRequest(column))
                .Select(chunk => many with { Values = chunk })
                .Select(some => caml(filter.MapLeaves(leaf => ReferenceEquals(leaf, many) ? some : leaf)))
                .ToList(),
            column,
            values.Count);
    }
}
