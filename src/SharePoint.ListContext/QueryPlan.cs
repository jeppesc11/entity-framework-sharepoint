using System.Globalization;
using System.Text;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists;

/// <summary>
/// The strategy chosen for one query: which Sites and Lists it hits and the CAML sent for each step.
/// Inspect it without running the query through <see cref="ListQueryableExtensions.ToQueryPlanAsync{TEntity}"/>.
/// The plan logged when a query runs is the same plan with what only running it can tell, such as each step's
/// chunk count and the number of requests it sent.
/// </summary>
public sealed class QueryPlan
{
    internal QueryPlan(EntityModel root, QueryStep? query, IReadOnlyList<KeyedStep> keyed)
    {
        Root = root;
        Query = query;
        Keyed = keyed;
        Steps = new QueryPlanStep?[] { (query?.Requests as QueryRequests.PerWalkedKeys)?.Walk, query }.OfType<QueryPlanStep>().Concat(keyed).ToList();
    }

    /// <summary>The Entity the query starts from, whatever a <c>Select</c> projects it to.</summary>
    internal EntityModel Root { get; }

    /// <summary>The steps, in the order they run.</summary>
    public IReadOnlyList<QueryPlanStep> Steps { get; }

    /// <summary>The step that queries the List the query starts from; <c>null</c> for a query that needs no request at all.</summary>
    internal QueryStep? Query { get; }

    /// <summary>The steps that fill the navigations of the query's items, fetched by key once a page's items are known.</summary>
    internal IReadOnlyList<KeyedStep> Keyed { get; }

    /// <summary>
    /// The number of item (CAML) requests the query is expected to send, when every step's requests are known before it
    /// runs: one per step, or one per 500 ids for a query filtered on more of them, or per 1,500 values of another column, and one more for each further page of a
    /// step whose items SharePoint returns in several pages, or finds in several parts of a List past the list view threshold.
    /// <c>null</c> when a step is fetched by key, such as a follow-up fetch, an In-Memory Join or the query after a
    /// Reverse Walk: it sends one request per chunk of keys, and the keys come from the data. Also <c>null</c> when a step
    /// fetches what lookups show separately, by the ids of its items once those are known: past SharePoint's lookup column threshold, or
    /// if the filter has the step read only their id. The plan logged when the query runs reports the requests it actually sent.
    /// </summary>
    public int? ExpectedRequests =>
        Steps.Any(step => step.KeyedFetch is not null || step.FetchedApart.Any()) ? null : Query?.Requests.Count ?? 0;

    /// <summary>The number of item requests the query sent, pages and chunks included; <c>null</c> until it has run.</summary>
    internal int? Requests { get; private init; }

    /// <summary>The plan as it ran.</summary>
    /// <param name="chunks">The number of chunks that each step fetched by key sent; one that sent none may be missing.</param>
    /// <param name="fetchedApart">The steps that fetched columns by the ids of their items.</param>
    /// <param name="requests">The number of item requests sent in all.</param>
    internal QueryPlan Executed(IReadOnlyDictionary<QueryPlanStep, int> chunks, IReadOnlySet<QueryPlanStep> fetchedApart, int requests)
    {
        TStep Ran<TStep>(TStep step) where TStep : QueryPlanStep =>
            QueryPlanStep.AsRun(step, step.KeyedFetch is null ? null : chunks.GetValueOrDefault(step), fetchedApart.Contains(step));
        return new(Root, Query is null ? null : Ran(Query), Keyed.Select(Ran).ToList())
        {
            Projection = Projection,
            Requests = requests,
        };
    }

    /// <summary>
    /// The <c>Select</c> selector, run on each item once its navigations are filled, with the ids its row's lookups hold
    /// (<see cref="Execution.QueryItem.LookupIds"/>) and where the navigations lead that only the selector goes by; <c>null</c> to return the items.
    /// </summary>
    internal Func<object, IReadOnlyList<int?>, UnfilledNavigations, object?>? Projection { get; init; }

    /// <inheritdoc />
    public override string ToString()
    {
        var text = new StringBuilder();
        for (var i = 0; i < Steps.Count; i++)
        {
            text.AppendLine(CultureInfo.InvariantCulture, $"{i + 1}. {Steps[i]}");
        }

        // Once run, the requests sent take the place of an estimate the plan could not make.
        if (ExpectedRequests is { } expected)
        {
            var perValues = Query?.Requests is QueryRequests.PerValues some ? $", one per {some.PerRequest} {some.What}," : ",";
            var parts = Query is { AllowIncrementalResults: true } ? ", or 5,000 items to look through" : "";
            text.AppendLine(
                CultureInfo.InvariantCulture, $"Expected requests: {expected} (one per step{perValues} and one per further page of a step's items{parts})");
        }
        else if (Requests is null)
        {
            text.AppendLine(Steps.Any(s => s.KeyedFetch is not null)
                ? "Expected requests: determined at run time (a step fetched by key sends one per chunk of keys)"
                : "Expected requests: determined at run time (a step that fetches lookups by ID sends more for each page of its items)");
        }

        if (Requests is { } requests)
        {
            text.AppendLine(CultureInfo.InvariantCulture, $"Requests sent: {requests}");
        }

        return text.ToString();
    }
}

/// <summary>What a <see cref="QueryPlanStep"/> does.</summary>
public enum QueryPlanStepKind
{
    /// <summary>The query on the List the query starts from, with any Server Joins.</summary>
    Query,

    /// <summary>
    /// A follow-up fetch: the columns of an included Entity that are not Projectable Columns, its lookups among them, fetched
    /// by id from the Referenced List in chunks once the ids are known, and merged into the navigation instances.
    /// </summary>
    FollowUpFetch,

    /// <summary>
    /// An In-Memory Join: the items of an included Entity fetched from the Referenced List of a Logical Relationship,
    /// on any Site, by their key values in chunks once the keys are known, and matched to the items by key in the library.
    /// A multi-value lookup always runs as one too, fetching the referenced items by id.
    /// </summary>
    InMemoryJoin,

    /// <summary>
    /// A Reverse Walk: the Referenced List of a Relationship filtered first, for a filter SharePoint cannot run inside
    /// the query on the Referencing List (across a Logical Relationship or a multi-value lookup, or on a column that is not a
    /// Projectable Column). The ids or keys of the items it finds are passed, in chunks, into the query that follows it.
    /// </summary>
    ReverseWalk,
}

/// <summary>One CAML query, or one chunked series of CAML queries, against one List on one Site.</summary>
public abstract class QueryPlanStep
{
    private protected QueryPlanStep(EntityModel entity, Uri site, string caml, bool allowIncrementalResults)
    {
        Entity = entity;
        Site = site;
        Caml = caml;
        AllowIncrementalResults = allowIncrementalResults;
    }

    /// <summary>What the step does.</summary>
    public abstract QueryPlanStepKind Kind { get; }

    /// <summary>The Site Role the List lives in.</summary>
    public string SiteRole => Entity.SiteRole;

    /// <summary>The Site bound to <see cref="SiteRole"/> in the List Context.</summary>
    public Uri Site { get; }

    /// <summary>
    /// The List, as the model identifies it: its web-relative URL, e.g. <c>Lists/ProjectRequests</c>,
    /// or its title, e.g. <c>title 'Employee Tasks'</c>.
    /// </summary>
    public string List => Entity.List.ToString();

    /// <summary>
    /// The CAML view sent to SharePoint. For a step fetched by key, the CAML of one chunk, with a comment in place of
    /// the chunk's key values. For a query filtered on more than 500 ids, the CAML of the first of its requests, which
    /// differ only in the ids.
    /// </summary>
    public string Caml { get; private set; }

    /// <summary>
    /// Whether SharePoint may answer the step in parts, in a request for every 5,000 items it looks through, rather than refuse it past the list
    /// view threshold (<see cref="ListQueryableExtensions.AllowIncrementalResults{TEntity}"/>).
    /// </summary>
    public bool AllowIncrementalResults { get; }

    /// <summary>
    /// The navigation path, from the Entity the query starts from, whose Entities the step fills, or for a Reverse Walk
    /// the navigation the filter crosses, e.g. <c>Customer</c>; <c>null</c> for the query itself.
    /// </summary>
    public virtual string? Navigation => null;

    /// <summary>
    /// The internal name of the column a step fetched by key matches its keys against, e.g. <c>ID</c>; <c>null</c> for
    /// a step that is not fetched by key.
    /// </summary>
    public string? KeyField => KeyedFetch?.Key.ColumnName;

    /// <summary>The most key values a step fetched by key sends in one request; <c>null</c> for a step that is not fetched by key.</summary>
    public int? ChunkSize => KeyedFetch?.KeysPerRequest;

    /// <summary>
    /// The number of chunks (requests, one per at most <see cref="ChunkSize"/> keys) a step fetched by key sent.
    /// The keys come from the data, so the count is only known once the query has run: it is <c>null</c> in the plan
    /// <see cref="ListQueryableExtensions.ToQueryPlanAsync{TEntity}"/> returns and filled in the plan logged when the
    /// query runs. Always <c>null</c> for a step that is not fetched by key.
    /// </summary>
    public int? Chunks { get; private set; }

    /// <summary>
    /// The Relationships this step follows inside SharePoint as Server Joins, by navigation path from the step's
    /// Entity, e.g. <c>Customer</c>, or <c>Employee.Office</c> for a join continued with <c>ThenInclude</c>, parent first.
    /// Empty for a query on one List alone.
    /// </summary>
    public IReadOnlyList<string> ServerJoins => Joins.Select(j => j.Path).ToList();

    /// <summary>The Entity whose List the step reads.</summary>
    internal EntityModel Entity { get; }

    internal IReadOnlyList<ServerJoin> Joins { get; init; } = [];

    /// <summary>How the step fetches by key; <c>null</c> for a step whose requests are known before the query runs.</summary>
    internal virtual KeyedFetch? KeyedFetch => null;

    /// <summary>
    /// The columns the step reads otherwise to stay within SharePoint's lookup column threshold: by their id, or by the ids of each page's
    /// items once those are known. <c>null</c> when its requests are within it.
    /// </summary>
    internal LookupSplit? LookupSplit { get; private set; }

    /// <summary>
    /// Whether an item may come back for more than one of the step's requests: where each asks for some of the ids that a column with several
    /// values may hold, or for some texts, of which SharePoint may take two for one, or where an item that leads to nothing is asked for by its id too. The run takes it once.
    /// </summary>
    internal virtual bool MayRepeatItems => false;

    /// <summary>
    /// The lookups that the step's requests read only the id of, for its filter (<see cref="CamlWhere.ReadById"/>), although a property
    /// holds what they show. That is fetched by id once each page's items are known.
    /// </summary>
    internal IReadOnlyList<string> ShownApart { get; init; } = [];

    /// <summary>The choice columns that the step's filter asks for none of the choices of; empty also where their List's columns are not known.</summary>
    internal IReadOnlyList<LackedChoice> LackedChoices { get; init; } = [];

    /// <summary>The columns fetched by the ids of each page's items, in groups of those that one request takes.</summary>
    internal IEnumerable<IReadOnlyList<string>> FetchedApart => ShownApart.Concat(LookupSplit?.Apart ?? []).Chunk(LookupColumnThreshold.Limit);

    /// <summary>Whether the step has fetched those columns, which it does once it finds items; <c>false</c> until the query has run.</summary>
    internal bool HasFetchedApart { get; private set; }

    /// <summary>What the step does, to which List, as the first line of its text.</summary>
    private protected abstract string Description { get; }

    /// <summary>What there is to put right about the step, as a line of its text; <c>null</c> for nothing.</summary>
    private protected virtual string? Remark => null;

    /// <summary>The Server Joins the step makes, as its description names them.</summary>
    private protected string WithServerJoins => Joins.Count > 0 ? $" with Server Join over {string.Join(", ", ServerJoins)}" : string.Empty;

    /// <summary>The chunks a step fetched by key sends, as its description tells them.</summary>
    private protected string InChunks =>
        $"in chunks of at most {ChunkSize} keys: " +
        (Chunks is { } chunks ? $"{chunks} {(chunks == 1 ? "chunk" : "chunks")}" : "number of chunks determined at run time");

    /// <summary>A step as it ran.</summary>
    /// <param name="step">The step.</param>
    /// <param name="chunks">The number of chunks it sent; <c>null</c> for one that is not fetched by key.</param>
    /// <param name="hasFetchedApart">Whether it fetched columns by the ids of its items.</param>
    internal static TStep AsRun<TStep>(TStep step, int? chunks, bool hasFetchedApart) where TStep : QueryPlanStep
    {
        var ran = (TStep)step.MemberwiseClone();
        ran.Chunks = chunks;
        ran.HasFetchedApart = hasFetchedApart;
        return ran;
    }

    /// <summary>A step reading some columns as <paramref name="split"/> has it.</summary>
    internal static TStep WithLookupSplit<TStep>(TStep step, LookupSplit split) where TStep : QueryPlanStep
    {
        var splitStep = (TStep)step.MemberwiseClone();
        splitStep.Caml = split.AppliedTo(step.Caml);
        splitStep.LookupSplit = split;
        return splitStep;
    }

    /// <inheritdoc />
    public override string ToString() =>
        Description +
        (LookupSplit is { } split
            ? $"{Environment.NewLine}   Lookup column threshold: SharePoint would look up as many as {split.AtMost} columns for the step, more than its " +
              $"limit of {LookupColumnThreshold.Limit}, so {string.Join(", and ", ReadOtherwise(split))}"
            : string.Empty) +
        (ShownApart.Count > 0
            ? $"{Environment.NewLine}   Filter on empty lookups: the step reads {string.Join(", ", ShownApart)} by id, so what " +
              $"{(ShownApart.Count == 1 ? "it shows" : "they show")} is fetched by ID once its items are known, per chunk of at most {Planning.KeyedFetch.ChunkSize} items"
            : string.Empty) +
        (Remark is { } remark ? $"{Environment.NewLine}   {remark}" : string.Empty) +
        string.Concat(LackedChoices.Select(lacked =>
            $"{Environment.NewLine}   Filter: {lacked.Property} is compared with no choice that column '{lacked.ColumnName}' has. Those are: {string.Join(", ", lacked.Choices)}")) +
        $"{Environment.NewLine}   Incremental results: {(AllowIncrementalResults ? "allowed" : "not allowed")}" +
        $"{Environment.NewLine}   {Caml}";

    private static IEnumerable<string> ReadOtherwise(LookupSplit split)
    {
        if (split.UserIds.Count > 0)
        {
            yield return $"{string.Join(", ", split.UserIds)} {(split.UserIds.Count == 1 ? "is" : "are")} read by id";
        }

        if (split.Apart.Count > 0)
        {
            yield return
                $"{string.Join(", ", split.Apart)} {(split.Apart.Count == 1 ? "is" : "are")} fetched by ID once its items are known, " +
                $"per chunk of at most {Planning.KeyedFetch.ChunkSize} items";
        }
    }
}
