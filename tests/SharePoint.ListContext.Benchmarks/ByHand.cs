using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.Benchmarks;

/// <summary>
/// Hand-written PnP.Core on one <see cref="PnPContext"/>: loads a List once, sends the CAML, follows the paging cursor and copies out the values. It lets go of the items after
/// each query, so a context that is kept does not fill up.
/// </summary>
internal sealed class ByHand(PnPContext context, Uri site) : IDisposable
{
    public const int PageSize = 5000;

    /// <summary>As many ids as SharePoint takes in one <c>In</c>.</summary>
    private const int MostIds = 500;

    private readonly Dictionary<string, IList> _lists = [];

    public static async Task<ByHand> OpenAsync(IPnPContextFactory pnp, Uri site) => new(await pnp.CreateAsync(site), site);

    public Uri Site => site;

    public async Task<List<Row>> QueryAsync(string listUrl, string viewXml)
    {
        var list = await ListAsync(listUrl);
        var rows = new List<Row>();
        string? paging = null;
        do
        {
            var page = await PageAsync(list, viewXml, paging);
            rows.AddRange(page.Items.Select(RowOf));
            paging = viewXml.Contains("Paged=\"TRUE\"") ? page.PagingInfo : null;
            list.Items.Clear();
        }
        while (paging is not null);

        return rows;
    }

    /// <summary>The items with these ids, with a query for each 500, one after another.</summary>
    public async Task<List<Row>> QueryByIdAsync(string listUrl, string fields, IEnumerable<int> ids)
    {
        var rows = new List<Row>();
        foreach (var some in ids.Distinct().Order().Chunk(MostIds))
        {
            rows.AddRange(await QueryAsync(listUrl, Caml.View(fields, where: Caml.IdIn(some), paged: PageSize)));
        }

        return rows;
    }

    /// <summary>
    /// The items with these ids, with a query for each, one after another. They are sent as all others, since <c>GetByIdAsync</c> asks for the columns of the List too, for each item.
    /// </summary>
    public async Task<List<Row>> QueryEachAsync(string listUrl, string fields, IEnumerable<int> ids)
    {
        var rows = new List<Row>();
        foreach (var id in ids)
        {
            rows.AddRange(await QueryAsync(listUrl, Caml.View(fields, where: Caml.IdIn([id]), rowLimit: 1)));
        }

        return rows;
    }

    /// <summary>Adds an item for each of these values with <c>AddBatchAsync</c>. PnP.Core sends them 100 in a request.</summary>
    public async Task AddAsync(string listUrl, IEnumerable<Dictionary<string, object>> items)
    {
        var list = await ListAsync(listUrl);
        var batch = context.NewBatch();
        foreach (var values in items)
        {
            await list.Items.AddBatchAsync(batch, values);
        }

        await context.ExecuteAsync(batch);
        list.Items.Clear();
    }

    /// <summary>Reads the items of a view that fits on one page, changes them, and saves them with <c>UpdateBatchAsync</c>, which overwrites what others have saved meanwhile.</summary>
    public async Task UpdateAsync(string listUrl, string viewXml, Action<IListItem> change)
    {
        var list = await ListAsync(listUrl);
        var batch = context.NewBatch();
        foreach (var item in (await PageAsync(list, viewXml, paging: null)).Items)
        {
            change(item);
            await item.UpdateBatchAsync(batch);
        }

        await context.ExecuteAsync(batch);
        list.Items.Clear();
    }

    public void Dispose() => context.Dispose();

    private async Task<IList> ListAsync(string listUrl)
    {
        if (!_lists.TryGetValue(listUrl, out var list))
        {
            list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{site.AbsolutePath.TrimEnd('/')}/{listUrl}", l => l.Id);
            _lists.Add(listUrl, list);
        }

        return list;
    }

    private static Task<ICamlQueryCsomResult> PageAsync(IList list, string viewXml, string? paging) =>
        list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
        {
            ViewXml = viewXml,
            PagingInfo = paging,
            AllowIncrementalResults = true,
            DatesInUtc = true,
        });

    private static Row RowOf(IListItem item) => new(item.Id, new Dictionary<string, object?>(item.Values));

    public sealed record Row(int Id, Dictionary<string, object?> Values)
    {
        public string? Text(string field) =>
            Values.GetValueOrDefault(field) switch
            {
                IFieldLookupValue lookup => lookup.LookupValue,
                var value => value?.ToString(),
            };

        public double? Number(string field) => Values.GetValueOrDefault(field) is { } value ? Convert.ToDouble(value) : null;

        public DateTime? Date(string field) => Values.GetValueOrDefault(field) as DateTime?;

        public int? LookupId(string field) =>
            Values.GetValueOrDefault(field) is IFieldLookupValue { LookupId: > 0 } lookup ? lookup.LookupId : null;

        public IReadOnlyList<int> LookupIds(string field) =>
            Values.GetValueOrDefault(field) is IFieldValueCollection several ? several.Values.OfType<IFieldLookupValue>().Select(lookup => lookup.LookupId).ToList() : [];
    }
}
