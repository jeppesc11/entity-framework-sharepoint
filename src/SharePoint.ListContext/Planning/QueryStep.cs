using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>The query on the List the query starts from, with any Server Joins.</summary>
internal sealed class QueryStep(EntityModel entity, Uri site, QueryRequests requests, bool allowIncrementalResults)
    : QueryPlanStep(entity, site, requests.Caml, allowIncrementalResults)
{
    public override QueryPlanStepKind Kind => QueryPlanStepKind.Query;

    /// <summary>The requests that start it.</summary>
    public QueryRequests Requests { get; } = requests;

    /// <summary>What its items are filled with: all the query reads of their Entity.</summary>
    public required Selection Selection { get; init; }

    /// <summary>The most rows it returns, from <c>Take</c>; a run stops paging once it has them. <c>null</c> for every one.</summary>
    public int? RowLimit { get; init; }

    /// <summary>Its order, if SharePoint refuses that once the List has more than 5,000 items; <c>null</c> if it does not, or if the List's columns are not known.</summary>
    public RefusedOrder? RefusedOrder { get; init; }

    internal override KeyedFetch? KeyedFetch => (Requests as QueryRequests.PerWalkedKeys)?.Fetch;

    internal override bool MayRepeatItems => Requests.AskedInParts is { } column && (column.HoldsSeveral || !QueryRequests.PerValues.AreIds(column)) || AsksTwiceForItemThatIsGone;

    /// <summary>Whether the id of an item that is gone is asked for by name in one request, while the first asks for all whose lookup leads to no item.</summary>
    private bool AsksTwiceForItemThatIsGone => Requests is QueryRequests.PerWalkedKeys { Known.Count: > 0, Fetch.FirstChunkAlso: not null };

    private protected override string? Remark =>
        RefusedOrder is { } order ? $"Order: SharePoint refuses it once the List has more than 5,000 items, since {order.Why}. {order.Instead}" : null;

    private protected override string Description =>
        $"Query List {List} ({Entity.Name}) on Site {Site} ({SiteRole}){WithServerJoins}" + Requests switch
        {
            QueryRequests.PerValues some => $", in {some.Camls.Count} requests, each with at most {some.PerRequest} of the {some.Values} {some.What} it is filtered on",
            QueryRequests.PerWalkedKeys walked =>
                $", keeping items whose {KeyField} holds a key the Reverse Walk found{(walked.Fetch.FirstChunkAlso is null ? "" : ", or leads to no item")}, {InChunks}" +
                (walked.IsOrdered
                    ? $"; the query is ordered, so it is refused if there are more than {walked.Fetch.KeysPerRequest} keys, since SharePoint orders the items of each request on its own"
                    : string.Empty),
            _ => string.Empty,
        };
}

/// <summary>The requests that start a query: one, or one for each chunk of the values it is filtered on that are too many for one.</summary>
internal abstract record QueryRequests
{
    private QueryRequests(string caml) => Caml = caml;

    /// <summary>The CAML the Query Plan shows for them.</summary>
    public string Caml { get; }

    /// <summary>How many there are; <c>null</c> when only running the query tells.</summary>
    public abstract int? Count { get; }

    /// <summary>The column of which each asks for some of the values; <c>null</c> for a single request.</summary>
    public abstract FilterColumn? AskedInParts { get; }

    /// <summary>A single request.</summary>
    public sealed record One(string Caml) : QueryRequests(Caml)
    {
        public override int? Count => 1;

        public override FilterColumn? AskedInParts => null;
    }

    /// <summary>One for each chunk of the values the query is filtered on (<see cref="ValueChunks"/>).</summary>
    /// <param name="Camls">The CAML of each request.</param>
    /// <param name="Column">The column that holds the values.</param>
    /// <param name="Values">How many different values there are.</param>
    public sealed record PerValues(IReadOnlyList<string> Camls, FilterColumn Column, int Values) : QueryRequests(Camls[0])
    {
        /// <summary>The most of the values that one asks for.</summary>
        public int PerRequest => ValueChunks.PerRequest(Column);

        /// <summary>What the values are, as the log says it.</summary>
        public string What => AreIds(Column) ? "ids" : "values";

        /// <summary>Whether a column holds ids, of which an item has one, unless the column holds several.</summary>
        public static bool AreIds(FilterColumn column) => column == FilterColumn.Id || column.LookupId;

        public override int? Count => Camls.Count;

        public override FilterColumn AskedInParts => Column;
    }

    /// <summary>One for each chunk of the keys a Reverse Walk finds.</summary>
    /// <param name="Walk">The Reverse Walk, which runs first.</param>
    /// <param name="Fetch">The query on the Referencing List, for a chunk of the keys.</param>
    /// <param name="IsOrdered">Whether the query is ordered, which SharePoint does per request, so only within one chunk.</param>
    public sealed record PerWalkedKeys(ReverseWalkStep Walk, KeyedFetch Fetch, bool IsOrdered) : QueryRequests(Fetch.CamlTemplate)
    {
        /// <summary>Keys that the filter names itself, and that belong to what it matches whatever the walk finds.</summary>
        public IReadOnlyList<object> Known { get; init; } = [];

        public override int? Count => null;

        public override FilterColumn AskedInParts => Fetch.Key;
    }
}
