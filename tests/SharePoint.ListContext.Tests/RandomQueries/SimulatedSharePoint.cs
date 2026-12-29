using System.Globalization;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// A SharePoint that answers the CAML it is sent from the items it holds, so that what a query returns can be held against them,
/// however it was planned. <see cref="FakeSharePointGateway"/> returns the rows a test gives it, and heeds little of what the CAML says.
/// </summary>
internal sealed class SimulatedSharePoint : ISharePointGateway
{
    private readonly List<SimulatedList> _lists = [];

    /// <summary>The most items it answers with at a time; <c>null</c> for as many as a view asks for.</summary>
    public int? PageSize { get; init; }

    /// <summary>The most items it looks through for one request that allows incremental results, whether it finds any or none among them; <c>null</c> for all.</summary>
    public int? LooksThrough { get; init; }

    /// <summary>SharePoint's id of the time zone of its Sites: UTC, unless a test says otherwise.</summary>
    public int TimeZone { get; init; } = 93;

    /// <summary>How its Sites compare text: as English ones do, unless a test says otherwise.</summary>
    public SharePointText Language { get; init; } = SharePointText.English;

    /// <summary>How many requests for items it has had.</summary>
    public int Requests { get; private set; }

    /// <summary>What happens before it answers each request for items, such as that somebody changes one.</summary>
    public Action? BeforeRequest { get; set; }

    public object MetadataScope => _lists;

    public TimeSpan LongestWait => TimeSpan.FromSeconds(100);

    /// <summary>Makes a List for each Entity of a model, on the Site of its Site Role, that holds its random items.</summary>
    public void Hold(RandomItems items, ListModel model, Func<string, Uri> siteFor) =>
        Hold(model, siteFor, entity => items.Of(entity).Select(instance => ItemOf(entity, instance, items, new SiteTimeZone(siteFor(entity.SiteRole), TimeZone))));

    /// <summary>
    /// Makes a List for each Entity of a model, on the Site of its Site Role, that holds these items. A column that an item has no value for is empty on it.
    /// </summary>
    public void Hold(ListModel model, Func<string, Uri> siteFor, Func<EntityModel, IEnumerable<SimulatedItem>> itemsOf)
    {
        var lists = model.Entities.ToDictionary(entity => entity, entity => new SimulatedList(siteFor(entity.SiteRole), entity.List, Language));
        foreach (var (entity, list) in lists)
        {
            foreach (var column in RandomItems.OwnColumnsOf(entity))
            {
                list.AddColumn(column.ColumnName, RandomItems.TypeOf(column), dateOnly: PropertyTypes.IsDay(column.Property.PropertyType), PropertyTypes.IsIdList(column.Property.PropertyType));
            }

            foreach (var lookup in entity.Lookups)
            {
                list.AddLookup(lookup, lists[lookup.Referenced]);
            }

            list.Items.AddRange(itemsOf(entity).Select(list.Completed));
            _lists.Add(list);
        }
    }

    public Task<IDisposable> ConnectAsync(Uri site, CancellationToken cancellationToken) =>
        Task.FromResult<IDisposable>(new FakeSharePointGateway.FakeConnection(site));

    public Task<IReadOnlyList<ResolvedList>> ResolveListsAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken) =>
        Task.FromResult<IReadOnlyList<ResolvedList>>(
            _lists.Where(list => list.Site == site && lists.Contains(list.Identity)).Select(list => new ResolvedList(list.Id, list.Identity)).ToList());

    public Task<ListSchema?> LoadSchemaAsync(Uri site, ResolvedList list, bool again, ListSchema? kept, CancellationToken cancellationToken) =>
        Task.FromResult<ListSchema?>(new ListSchema(ListWith(list.Id).Columns));

    public ListSchema? FindSchemaAtHand(Uri site, ResolvedList list, ListSchema? kept) => null;

    public void Forget(Uri site) => throw new NotSupportedException("Its Lists are never made again.");

    public Task<SiteTimeZone> GetTimeZoneAsync(Uri site, CancellationToken cancellationToken) =>
        Task.FromResult(new SiteTimeZone(site, TimeZone));

    public Task<CamlQueryPage> ExecuteCamlQueryAsync(CamlQueryRequest request, CancellationToken cancellationToken)
    {
        Requests++;
        BeforeRequest?.Invoke();
        var view = new SimulatedView(ListWith(request.ListId), request.ViewXml);
        var items = view.Items();
        var size = Math.Min(view.RowLimit, PageSize ?? int.MaxValue);
        var most = request.AllowIncrementalResults ? LooksThrough ?? int.MaxValue : int.MaxValue;

        // Its paging info is the place of the next item to look at. SharePoint gives one also where the view's row limit is met.
        var next = int.Parse(request.PagingInfo ?? "0", CultureInfo.InvariantCulture);
        var found = new List<SharePointRow>();
        for (var looked = 0; next < items.Count && looked < most && found.Count < size; looked++, next++)
        {
            if (view.Finds(items[next]))
            {
                found.Add(view.Read(items[next]));
            }
        }

        // Without incremental results, it knows whether it would find any more.
        var isDone = most == int.MaxValue ? !items.Skip(next).Any(view.Finds) : next == items.Count;
        return Task.FromResult(new CamlQueryPage(found, isDone ? null : next.ToString(CultureInfo.InvariantCulture)));
    }

    public Task<IReadOnlyList<int?>> EnsureUsersAsync(Uri site, IReadOnlyList<string> names, CancellationToken cancellationToken) => throw OnlyReads();

    public Task<IReadOnlyList<WriteResponse>> SendWriteBatchAsync(Uri site, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken) =>
        throw OnlyReads();

    private static SimulatedItem ItemOf(EntityModel entity, object instance, RandomItems items, SiteTimeZone zone)
    {
        var values = RandomItems.OwnColumnsOf(entity).ToDictionary(
            column => column.ColumnName,
            column => RandomItems.TypeOf(column) switch
            {
                FieldType.Calculated => AgencyContext.ResultOf(instance),
                _ when items.IsEmpty(instance, column.Property.Name) => null,
                var type => Stored(column.Property.GetValue(instance), type, zone),
            });
        foreach (var lookup in entity.Lookups)
        {
            values.Add(lookup.LookupColumn, lookup is SingleLookupRelationship single ? items.IdIn(instance, single) : items.IdsIn(instance, lookup).ToArray());
        }

        return new SimulatedItem(entity.IdOf(instance), items.VersionOf(entity, instance), values);
    }

    /// <summary>A property's value as a column of a type holds it.</summary>
    public static object? Stored(object? value, FieldType type, SiteTimeZone zone) =>
        (type, value) switch
        {
            (_, null) => null,
            (FieldType.Number or FieldType.Currency, _) => Convert.ToDouble(value, CultureInfo.InvariantCulture),
            (FieldType.Choice, _) => value.ToString(),
            (FieldType.MultiChoice, IEnumerable<string> choices) => choices.ToArray(),
            (FieldType.User, IEnumerable<int> people) => people.ToArray(),
            (FieldType.DateTime, DateOnly day) => zone.StartOf(day),
            _ => value,
        };

    /// <summary>The List of an Entity on a Site.</summary>
    public SimulatedList ListOf(EntityModel entity, Uri site) => _lists.Single(list => list.Site == site && list.Identity == entity.List);

    private SimulatedList ListWith(Guid id) => _lists.Single(list => list.Id == id);

    private static InvalidOperationException OnlyReads() => new("The simulated SharePoint only answers queries.");
}

internal sealed class SimulatedList(Uri site, ListIdentity identity, SharePointText language)
{
    private readonly List<ColumnSchema> _columns = [];

    public Guid Id { get; } = Guid.NewGuid();

    public Uri Site { get; } = site;

    public ListIdentity Identity { get; } = identity;

    /// <summary>How its Site compares text.</summary>
    public SharePointText Language { get; } = language;

    public IReadOnlyList<ColumnSchema> Columns => _columns;

    /// <summary>The List each lookup column points at, by the column's name.</summary>
    public Dictionary<string, SimulatedList> LookupTargets { get; } = [];

    public List<SimulatedItem> Items { get; } = [];

    /// <summary>Its items by their ids, once all are there, and until one is changed.</summary>
    private Dictionary<int, SimulatedItem>? _byId;

    /// <summary>The item with an id; <c>null</c> for one that is gone.</summary>
    public SimulatedItem? Find(int id) => (_byId ??= Items.ToDictionary(item => item.Id)).GetValueOrDefault(id);

    /// <summary>Puts another version of an item in its place.</summary>
    public void Change(SimulatedItem item)
    {
        Items[Items.FindIndex(held => held.Id == item.Id)] = item;
        _byId = null;
    }

    public void AddColumn(string name, FieldType type, bool dateOnly, bool holdsSeveral) =>
        _columns.Add(new ColumnSchema(name, type, holdsSeveral) { IsDateOnly = dateOnly });

    public void AddLookup(LookupRelationship lookup, SimulatedList target)
    {
        _columns.Add(new ColumnSchema(lookup.LookupColumn, FieldType.Lookup, lookup.HoldsSeveral));
        LookupTargets.Add(lookup.LookupColumn, target);
    }

    public ColumnSchema Column(string name) => _columns.Single(column => column.InternalName == name);

    /// <summary>An item with every column of the List, those it has no value for empty.</summary>
    public SimulatedItem Completed(SimulatedItem item) => item with
    {
        Values = _columns.ToDictionary(
            column => column.InternalName,
            column => item.Values.GetValueOrDefault(column.InternalName) ?? (column.AllowsMultipleValues ? Array.Empty<int>() : null)),
    };

    /// <summary>Where the database keeps a column that holds an id: among those of its List, in the order they were made, so as another List's of the same number.</summary>
    public object PlaceOf(string name) => _columns.Where(column => column.IsLookedUp).ToList().FindIndex(column => column.InternalName == name);
}

/// <summary>
/// An item, with the value of each column by its name: a number as a <c>double</c>, a lookup or a person by id, several of them as an
/// <c>int[]</c>, several choices as a <c>string[]</c>, and an empty one as <c>null</c>. A calculated column holds what its formula gives: a text, a <c>double</c>, a <c>bool</c>, or a
/// <see cref="FailedFormula"/>.
/// </summary>
internal sealed record SimulatedItem(int Id, int Version, IReadOnlyDictionary<string, object?> Values);
