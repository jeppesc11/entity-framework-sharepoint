using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using PnP.Core;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Reads one step's rows from its List: the pages of a CAML query, or of one query per chunk of keys. How SharePoint has to be
/// asked stays in here: its paging, its limit on the values of an <c>In</c>, its lookup column threshold and what its refusals mean.
/// </summary>
/// <param name="gateway">The gateway to SharePoint.</param>
/// <param name="step">The step.</param>
/// <param name="list">The step's List on its Site.</param>
/// <param name="sent">Where every chunk and request sent is counted.</param>
internal sealed class StepReader(ISharePointGateway gateway, QueryPlanStep step, ListMetadata list, Sent sent)
{
    /// <summary>The ids of the items returned so far, for a step whose requests may each give the same one; <c>null</c> for any other.</summary>
    private readonly HashSet<int>? _returned = step.MayRepeatItems ? [] : null;

    /// <summary>
    /// The chunked fetch by key: the rows of the step's List whose key column holds one of <paramref name="keys"/>,
    /// one CAML query (and its pages) per chunk of at most <see cref="KeyedFetch.KeysPerRequest"/> distinct keys. No keys,
    /// no request. The caller matches the rows to its keys: a row holds its key as a PnP.Core-typed value (a Number
    /// column's as a double, a lookup's as a lookup value), which only the caller knows how to compare.
    /// </summary>
    public async IAsyncEnumerable<SharePointRow> RowsAsync(
        KeyedFetch fetch, IEnumerable<object> keys, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        fetch = fetch.From(list.Schema);
        foreach (var chunk in keys.Distinct().Chunk(fetch.KeysPerRequest))
        {
            sent.CountChunk(step);
            await foreach (var page in PagesAsync(fetch.Caml(chunk), cancellationToken).ConfigureAwait(false))
            {
                foreach (var row in page.Rows)
                {
                    yield return row;
                }
            }
        }
    }

    /// <summary>
    /// Every page of one CAML query, each requested once the caller asks for it: a caller that stops early, such as
    /// one whose row limit is met, never requests the rest. The columns that a step cannot get with the query, its
    /// <see cref="QueryPlanStep.FetchedApart"/>, are fetched by id for each page, and merged into the page's rows before they are
    /// returned, so every kind of step materializes its rows as if one request had brought them. So is an item that an earlier request
    /// brought left out.
    /// </summary>
    public async IAsyncEnumerable<CamlQueryPage> PagesAsync(string caml, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        var request = step.LookupSplit?.AppliedTo(caml) ?? caml;
        var apart = step.FetchedApart.ToList();
        await foreach (var answer in RequestPagesAsync(request, cancellationToken).ConfigureAwait(false))
        {
            var page = _returned is null ? answer : answer with { Rows = [.. answer.Rows.Where(row => _returned.Add(row.Id))] };
            yield return apart.Count == 0 ? page : await WithLookupsAsync(page, apart, cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>A page with some columns fetched by the ids of its rows: each group of them in requests of its own.</summary>
    private async Task<CamlQueryPage> WithLookupsAsync(CamlQueryPage page, List<IReadOnlyList<string>> groups, CancellationToken cancellationToken)
    {
        var values = page.Rows.ToDictionary(row => row.Id, row => new Dictionary<string, object?>(row.Values, StringComparer.Ordinal));
        foreach (var group in groups)
        {
            var lookups = await LookupsAsync(group, values.Keys, cancellationToken).ConfigureAwait(false);
            foreach (var (id, row) in values)
            {
                var found = lookups.GetValueOrDefault(id) ?? throw GoneBeforeItsLookups(id, group);
                foreach (var column in group)
                {
                    row[column] = found.GetValueOrDefault(column);
                }
            }
        }

        return page with { Rows = [.. page.Rows.Select(row => row with { Values = values[row.Id] })] };
    }

    /// <summary>The values some columns have in each of these items, by item id, fetched in chunks of ids.</summary>
    private async Task<Dictionary<int, IReadOnlyDictionary<string, object?>>> LookupsAsync(
        IReadOnlyList<string> columns, IReadOnlyCollection<int> ids, CancellationToken cancellationToken)
    {
        var fetch = new KeyedFetch(FilterColumn.Id, [new(EntityModel.KeyColumnName), .. columns.Select(column => new ViewField(column))]);
        var lookups = new Dictionary<int, IReadOnlyDictionary<string, object?>>(ids.Count);
        foreach (var chunk in ids.Cast<object>().Chunk(fetch.KeysPerRequest))
        {
            sent.FetchesApart(step);
            await foreach (var page in RequestPagesAsync(fetch.Caml(chunk), cancellationToken).ConfigureAwait(false))
            {
                foreach (var row in page.Rows)
                {
                    lookups[row.Id] = row.Values;
                }
            }
        }

        return lookups;
    }

    private InvalidOperationException GoneBeforeItsLookups(int id, IReadOnlyList<string> columns) =>
        new($"Item {id} of List {step.List} on Site {step.Site} was gone when some of its lookups ({string.Join(", ", columns)}) were " +
            "fetched, just after its other columns: it was deleted, or moved out of reach, while the query ran. Run the query again.");

    /// <summary>The pages of one CAML query exactly as given, each requested once the caller asks for it.</summary>
    private async IAsyncEnumerable<CamlQueryPage> RequestPagesAsync(string caml, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        string? pagingInfo = null;
        do
        {
            // The Site may not be open yet, since what its Lists are like is kept for the process. If it does not open, or the caller has gone, there is no request to count.
            await gateway.ConnectAsync(step.Site, cancellationToken).ConfigureAwait(false);
            sent.CountRequest();
            var page = await FetchPageAsync(caml, pagingInfo, cancellationToken).ConfigureAwait(false);
            yield return page;
            pagingInfo = page.NextPagingInfo;
        }
        while (pagingInfo is not null);
    }

    /// <summary>
    /// Fetches one page of a step's CAML query, turning the gateway's signals into errors that name the List, the Site and the Entity, and saying of a query
    /// with many conditions that SharePoint may have refused it for them.
    /// Every CAML request goes through here.
    /// </summary>
    private async Task<CamlQueryPage> FetchPageAsync(string caml, string? pagingInfo, CancellationToken cancellationToken)
    {
        try
        {
            return await gateway.ExecuteCamlQueryAsync(
                new CamlQueryRequest(step.Site, list.List.Id, caml, pagingInfo, step.AllowIncrementalResults, list.Schema.KnownSince),
                cancellationToken).ConfigureAwait(false);
        }
        catch (SharePointThresholdException threshold)
        {
            throw new ListViewThresholdException(step.List, step.Site, step.AllowIncrementalResults, threshold.InnerException ?? threshold);
        }
        catch (SharePointListNotFoundException missing)
        {
            sent.IsRefused(step);
            throw new InvalidOperationException(step.Entity.NoList(step.Site), missing);
        }
        catch (SharePointAnswerMissingException missing)
        {
            throw new InvalidOperationException(
                $"SharePoint's answer to a query on List {step.List} on Site {step.Site} (Entity '{step.Entity.Name}') is missing: {SharePointAnswerMissingException.Explanation}", missing);
        }
        catch (SharePointLookupColumnThresholdException lookups)
        {
            throw new NotSupportedException(
                $"SharePoint refused a query on List {step.List} on Site {step.Site} (Entity '{step.Entity.Name}') because it would look up " +
                $"more columns for it than its lookup column threshold of {LookupColumnThreshold.Limit}. " +
                (step.Joins.Any(join => join.Parent is not null)
                    ? "It may look up the lookup that a ThenInclude follows twice. Include fewer navigations in one query."
                    : "The library counted no more than that: the List has a column SharePoint looks up that the library does not count. Read fewer " +
                      "lookup, person or managed metadata columns in this query, and please report this with the List's column types."),
                lookups.InnerException ?? lookups);
        }
        catch (PnPException error) when (PnPCoreQueryRefusals.IsRefusal(error))
        {
            sent.IsRefused(step);
            if (ConditionLimit.MayBeWhy(error, step, caml) is { } manyConditions)
            {
                throw manyConditions;
            }

            throw;
        }
    }
}

/// <summary>
/// What a run sent, for the plan as it ran: the chunks of each step fetched by key, the steps that fetched columns by the ids of their
/// items, and every item (CAML) request, pages included. Steps on different Sites send in parallel, so they are counted atomically.
/// </summary>
/// <param name="before">The number of requests that were sent before it.</param>
internal sealed class Sent(int before)
{
    private readonly ConcurrentDictionary<QueryPlanStep, int> _chunks = [];
    private readonly ConcurrentDictionary<QueryPlanStep, bool> _apart = [];
    private int _requests = before;
    private QueryPlanStep? _refused;

    public IReadOnlyDictionary<QueryPlanStep, int> Chunks => _chunks;

    public IReadOnlySet<QueryPlanStep> FetchedApart => _apart.Keys.ToHashSet();

    public int Requests => Volatile.Read(ref _requests);

    /// <summary>The first step that SharePoint has refused, other than for a threshold; <c>null</c> for none.</summary>
    public QueryPlanStep? Refused => Volatile.Read(ref _refused);

    public void CountChunk(QueryPlanStep step) => _chunks.AddOrUpdate(step, 1, (_, sent) => sent + 1);

    public void FetchesApart(QueryPlanStep step) => _apart[step] = true;

    public void IsRefused(QueryPlanStep step) => Interlocked.CompareExchange(ref _refused, step, null);

    public void CountRequest() => Interlocked.Increment(ref _requests);
}
