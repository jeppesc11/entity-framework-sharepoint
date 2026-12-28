using System.Collections.Concurrent;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>One run of a <see cref="QueryPlan"/>: the query's items page by page, each page with its navigations filled.</summary>
/// <remarks>
/// A page's keyed steps run in rounds: a step runs in the round after the steps whose results it needs. In a round,
/// different Sites are queried in parallel, but the requests to one Site run one after another, as a
/// <c>PnPContext</c> is not thread-safe. The keys are gathered and the fetched rows materialized one step at a time,
/// in plan order, so materialization never runs concurrently.
/// </remarks>
/// <param name="plan">The plan to run.</param>
/// <param name="metadata">The List ids and schemas, for the model the plan was made from.</param>
/// <param name="gateway">The gateway to SharePoint.</param>
/// <param name="versions">The List Context's Item Versions, where the version of every Entity the run materializes is recorded.</param>
/// <param name="unsendable">Leaves out the keys that no request can carry.</param>
/// <param name="sentBefore">The number of item requests that an earlier attempt has sent, which count too.</param>
/// <param name="cancellationToken">Cancels the run.</param>
internal sealed class QueryRun(
    QueryPlan plan, ListMetadataSource metadata, ISharePointGateway gateway, ItemVersions versions, UnsendableKeys unsendable, int sentBefore,
    CancellationToken cancellationToken)
{
    private readonly QueryItems _items = new(versions);
    private readonly Sent _sent = new(sentBefore);
    private readonly ConcurrentDictionary<EntityModel, Guid> _lists = [];

    /// <summary>Where the navigations lead that it follows for the <c>Select</c> alone.</summary>
    public UnfilledNavigations Unfilled => _items.Unfilled;

    /// <summary>The Lists that it has read, or was about to, by the ids that it asks for them by.</summary>
    public IReadOnlyDictionary<EntityModel, Guid> Lists => _lists;

    /// <summary>The step that SharePoint has refused, other than for a threshold; <c>null</c> for none.</summary>
    public QueryPlanStep? Refused => _sent.Refused;

    /// <summary>The plan as it has run so far: each keyed step with the chunks it sent, and the number of item requests sent.</summary>
    public QueryPlan Executed() => plan.Executed(_sent.Chunks, _sent.FetchedApart, _sent.Requests);

    /// <summary>The query's items, a page at a time. A page is requested only once the caller asks for it, and is not kept.</summary>
    public async IAsyncEnumerable<IReadOnlyList<QueryItem>> PagesAsync()
    {
        // A plan without steps (Take(0)) sends no request.
        if (plan.Query is not { } query)
        {
            yield break;
        }

        var camls = await CamlsAsync(query).ConfigureAwait(false);
        if (camls.Count == 0)
        {
            yield break;
        }

        var (schema, reader, materializer) = await PrepareAsync(query, query.Selection).ConfigureAwait(false);

        // SharePoint would give the items in no order, without an error (verified on a tenant).
        if (plan.OrderedByText.FirstOrDefault(column => schema.FindColumn(column.ColumnName)?.Type is FieldType.Note) is { } lines)
        {
            throw QueryTranslator.LinesOrdering(plan.Root, lines);
        }

        var rounds = await RoundsAsync().ConfigureAwait(false);
        Func<SharePointRow, ItemPage, QueryItem> materialize = ReachesItsOwnItems(query) ? materializer.Resolve : materializer.Materialize;
        await foreach (var rows in RowsAsync(query, reader, camls).ConfigureAwait(false))
        {
            var page = new ItemPage(rows, query.Selection);
            foreach (var row in rows)
            {
                materialize(row, page);
            }

            foreach (var round in rounds)
            {
                await FillAsync(page, round).ConfigureAwait(false);
            }

            page.PassOn();
            yield return page.Items;
        }
    }

    /// <summary>The CAML of each request that starts the query, in order; none, if a Reverse Walk found nothing to query for.</summary>
    private async Task<IReadOnlyList<string>> CamlsAsync(QueryStep query) =>
        query.Requests switch
        {
            QueryRequests.PerIds perIds => perIds.Camls,
            QueryRequests.PerWalkedKeys walked => CamlsFor([.. (await WalkAsync(walked.Walk).ConfigureAwait(false)).Union(walked.Known, KeyComparer.ButForCase)], walked, query),
            var one => [one.Caml],
        };

    /// <summary>
    /// The CAML of the query for each chunk of the keys a Reverse Walk found. No keys, no request, unless the first chunk also
    /// matches items that reference nothing.
    /// </summary>
    private static List<string> CamlsFor(IReadOnlyList<object> keys, QueryRequests.PerWalkedKeys walked, QueryStep query)
    {
        var chunks = keys.Chunk(KeyedFetch.ChunkSize).ToList();
        if (chunks.Count == 0 && walked.Fetch.FirstChunkAlso is not null)
        {
            chunks.Add([]);
        }

        if (chunks.Count > 1 && walked.IsOrdered)
        {
            throw OrderedAcrossChunks(walked.Walk, query, keys.Count);
        }

        return chunks.Select((chunk, i) => walked.Fetch.Caml(chunk, first: i == 0)).ToList();
    }

    /// <summary>
    /// Runs a Reverse Walk: every page of the filtered query on the Referenced List, collecting the distinct ids or key
    /// values of the items it finds, in the order found. Only the key column is read, so the items are never
    /// materialized; an empty key references nothing, nor does one that no request can carry, and text keys that differ only in case are one key, as
    /// SharePoint compares them.
    /// </summary>
    private async Task<IReadOnlyList<object>> WalkAsync(ReverseWalkStep walk)
    {
        var (_, list, schema) = await ListOfAsync(walk.Entity).ConfigureAwait(false);
        walk.CheckColumns(schema);
        var keys = new List<object>();
        var seen = new HashSet<object>(KeyComparer.ButForCase);
        await foreach (var page in new StepReader(gateway, walk, list.Id, _sent).PagesAsync(walk.Caml, cancellationToken).ConfigureAwait(false))
        {
            keys.AddRange(page.Rows.Select(KeyIn).OfType<object>().Where(seen.Add));
        }

        return keys;

        object? KeyIn(SharePointRow row) => unsendable.LeaveOut(walk.KeyIn(row), walk.Entity, row.Id, walk.Relationship.ReferencedColumn);
    }

    /// <summary>
    /// The error for an ordered query whose Reverse Walk found more keys than one request carries: SharePoint orders
    /// each request's items on its own, so the items of several chunks cannot come back in one order. Ids or keys that the filter names itself go in
    /// one request, however many there are, but for those that a multi-value lookup holds (<see cref="IdChunks"/>).
    /// </summary>
    private static NotSupportedException OrderedAcrossChunks(ReverseWalkStep walk, QueryStep query, int keys) =>
        new($"The query on List {query.List} on Site {query.Site} is ordered, but its filter across '{walk.Relationship}' has the library find the related items first, " +
            $"and it found {keys} keys in List {walk.List} on Site {walk.Site}, more than the {KeyedFetch.ChunkSize} one request carries then. " +
            "SharePoint orders the items of each request on its own, so the items of several cannot be returned in one order. " +
            (walk.Relationship is MultiLookupRelationship
                ? "Narrow the filter so it matches fewer related items, or remove OrderBy and order the items in memory."
                : $"Instead, {SeveralRelationships.Instead(walk.Relationship)}: what a filter names itself goes in one request, in order, however much it is. " +
                  "Or narrow the filter so it matches fewer related items."));

    /// <summary>
    /// Whether a navigation path of the query shares the instances of the items it starts from (<see cref="SharedItems"/>). Only then are those
    /// kept; otherwise a streamed page is not kept alive for the rest of the run.
    /// </summary>
    private bool ReachesItsOwnItems(QueryStep query) =>
        plan.Keyed.Select(step => step.Selection)
            .Concat(plan.Keyed.Prepend<QueryPlanStep>(query).SelectMany(step => step.Joins).Select(join => join.Include?.Selection))
            .Any(selection => ReferenceEquals(selection, query.Selection));

    /// <summary>The query's rows, page by page, up to its row limit, which spans every request.</summary>
    private async IAsyncEnumerable<IReadOnlyList<SharePointRow>> RowsAsync(QueryStep query, StepReader reader, IReadOnlyList<string> camls)
    {
        var remaining = query.RowLimit ?? int.MaxValue;
        foreach (var caml in camls)
        {
            if (query.KeyedFetch is not null)
            {
                _sent.CountChunk(query);
            }

            await foreach (var page in reader.PagesAsync(caml, cancellationToken).ConfigureAwait(false))
            {
                IReadOnlyList<SharePointRow> rows = page.Rows.Count > remaining ? page.Rows.Take(remaining).ToList() : page.Rows;
                remaining -= rows.Count;
                yield return rows;

                // SharePoint still reports a next page when the limit is met mid-List, and the next chunk may match more.
                if (remaining == 0)
                {
                    yield break;
                }
            }
        }
    }

    /// <summary>The fillers of the query's navigations, in the rounds they run in.</summary>
    private async Task<IReadOnlyList<IReadOnlyList<NavigationFiller>>> RoundsAsync()
    {
        var fillers = new List<NavigationFiller>(plan.Keyed.Count);
        foreach (var step in plan.Keyed)
        {
            fillers.Add(await FillerAsync(step).ConfigureAwait(false));
        }

        return fillers.GroupBy(filler => filler.Step.Fills.Round).OrderBy(round => round.Key).Select(round => round.ToList()).ToList();
    }

    private async Task<NavigationFiller> FillerAsync(KeyedStep step)
    {
        var (_, reader, materializer) = await PrepareAsync(step, step.Selection).ConfigureAwait(false);
        return step.Fills switch
        {
            FollowUp followUp => new FollowUpFiller(step, followUp, reader, materializer),
            LogicalJoin logical => new LogicalJoinFiller(step, logical, reader, materializer, unsendable),
            MultiLookupJoin multiLookup => new MultiLookupJoinFiller(step, multiLookup, reader, materializer, _items.Of(step.Selection)),
            _ => throw new InvalidOperationException($"Unknown fill {step.Fills}."),
        };
    }

    /// <summary>What a step needs to run: a reader of its List, and a materializer checked against the schema of every List it reads.</summary>
    /// <param name="step">The step.</param>
    /// <param name="selection">What its items are filled with.</param>
    private async Task<(ListSchema Schema, StepReader Reader, Materializer Materializer)> PrepareAsync(QueryPlanStep step, Selection selection)
    {
        var found = await ListOfAsync(step.Entity).ConfigureAwait(false);
        var readsDays = step.Entity.HasDays || step.Joins.Any(join => join.Relationship.Referenced.HasDays);
        var zone = readsDays ? await gateway.GetTimeZoneAsync(step.Site, cancellationToken).ConfigureAwait(false) : null;
        var materializer = new Materializer(step, selection, found, _items, zone);

        // Joins come parent first, so a join continued with ThenInclude goes to its parent join's materializer.
        // Keyed by path, which is unique per join and survives the planner copying a join record.
        var joined = new Dictionary<string, Materializer>(StringComparer.Ordinal);
        foreach (var join in step.Joins)
        {
            // The Referenced List is on the same Site (one Site Role), so it comes with its schema from the same cache.
            var referenced = await ListOfAsync(join.Relationship.Referenced).ConfigureAwait(false);
            var from = join.Parent is null ? materializer : joined[join.Parent.Path];
            joined.Add(join.Path, from.AddJoin(join, referenced));
        }

        return (found.Schema, new StepReader(gateway, step, found.List.Id, _sent), materializer);
    }

    private async Task<ListMetadata> ListOfAsync(EntityModel entity)
    {
        var found = await metadata.GetAsync(entity, cancellationToken).ConfigureAwait(false);
        _lists[entity] = found.List.Id;
        return found;
    }

    /// <summary>
    /// Runs a round for a page: every step gathers its keys, different Sites then fetch in parallel, and the steps fill their
    /// navigations one after another.
    /// </summary>
    private async Task FillAsync(ItemPage page, IReadOnlyList<NavigationFiller> round)
    {
        var passes = round.Select(filler => filler.PassFor(page)).ToList();
        await Task.WhenAll(passes.GroupBy(pass => pass.Site).Select(FetchInTurnAsync)).ConfigureAwait(false);
        foreach (var pass in passes)
        {
            pass.Fill();
        }
    }

    /// <summary>Fetches for the steps on one Site, one after another in plan order, as a <c>PnPContext</c> is not thread-safe.</summary>
    private async Task FetchInTurnAsync(IEnumerable<Pass> onOneSite)
    {
        foreach (var pass in onOneSite)
        {
            await pass.FetchAsync(cancellationToken).ConfigureAwait(false);
        }
    }
}
