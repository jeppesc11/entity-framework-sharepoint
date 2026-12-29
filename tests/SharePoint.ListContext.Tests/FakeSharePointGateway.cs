using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Serves canned List schemas and rows per Site, and records every request it receives.
/// </summary>
internal sealed class FakeSharePointGateway : ISharePointGateway
{
    private readonly List<FakeList> _lists;
    private readonly List<object> _requests;
    private readonly List<FakeConnection> _connections;

    public FakeSharePointGateway()
        : this([], [], [])
    {
    }

    private FakeSharePointGateway(List<FakeList> lists, List<object> requests, List<FakeConnection> connections)
    {
        _connections = connections;
        _lists = lists;
        _requests = requests;
    }

    /// <summary>Every instance over the same Lists shares one metadata cache, like gateways over one tenant.</summary>
    public object MetadataScope => _lists;

    public TimeSpan LongestWait => TimeSpan.FromSeconds(100);

    public IReadOnlyList<object> Requests => _requests;

    /// <summary>
    /// Another gateway instance over the same tenant, the way the production gateway is created per List Context:
    /// it serves the same Lists and records into the same request log.
    /// </summary>
    public FakeSharePointGateway ForAnotherListContext() => new(_lists, _requests, _connections);

    /// <summary>Every connection opened to a Site (a PnPContext, in production), in the order they were opened.</summary>
    public IReadOnlyList<FakeConnection> Connections => _connections;

    public IEnumerable<ResolveListsRequest> ResolveRequests => _requests.OfType<ResolveListsRequest>();

    public IEnumerable<LoadSchemaRequest> SchemaRequests => _requests.OfType<LoadSchemaRequest>();

    public IEnumerable<CamlQueryRequest> CamlRequests => _requests.OfType<CamlQueryRequest>();

    /// <summary>When set, the next connection fails as a transient SharePoint error.</summary>
    public bool FailNextConnect { get; set; }

    /// <summary>When set, the next resolve request fails as a transient SharePoint error.</summary>
    public bool FailNextResolve { get; set; }

    /// <summary>When set, the next schema request fails as a transient SharePoint error.</summary>
    public bool FailNextSchema { get; set; }

    /// <summary>
    /// When set, every request completes asynchronously after this long, like a real round trip, so requests the List
    /// Context sends in parallel overlap and are counted in <see cref="MostRequestsInFlight"/>.
    /// </summary>
    public TimeSpan? Latency { get; set; }

    /// <summary>
    /// When set, the first request of these is answered only once a second one is in flight too, and fails if none comes: of two that the List Context sends in parallel, a busy machine may
    /// otherwise have the one answered before the other is sent, whatever the <see cref="Latency"/>. It is asked for each CAML query and each write batch.
    /// </summary>
    public Func<object, bool>? AnswersInCompany { get; set; }

    /// <summary>The most requests, to any Sites, that were in flight at once.</summary>
    public int MostRequestsInFlight { get; private set; }

    /// <summary>The most requests to one Site that were in flight at once: a PnPContext is not thread-safe.</summary>
    public int MostRequestsInFlightToOneSite { get; private set; }

    private readonly TaskCompletionSource _company = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private int _needCompany;
    private readonly Dictionary<Uri, int> _inFlight = [];
    private readonly Dictionary<Guid, ListSchema> _keptSchemas = [];

    /// <summary>The List with this id.</summary>
    public FakeList ListWith(Guid id) => _lists.Single(l => l.Id == id);

    /// <summary>The List with this URL, which only one Site has.</summary>
    public FakeList ListAt(string webRelativeUrl) => _lists.Single(l => l.WebRelativeUrl == webRelativeUrl);

    public FakeList AddList(string siteUrl, string webRelativeUrl, string? title = null)
    {
        var list = new FakeList(new Uri(siteUrl), webRelativeUrl, title ?? webRelativeUrl.Split('/')[^1], Guid.NewGuid());
        _lists.Add(list);
        return list;
    }

    /// <summary>Deletes a List. One that is added at its address after that has another id, as in SharePoint.</summary>
    public void DeleteList(FakeList list) => _lists.Remove(list);

    /// <summary>When set, a Site opens only once this has completed, as over a slow or throttled connection.</summary>
    public Task? OpensAfter { get; set; }

    /// <summary>When set, a Site for which it gives an error does not open, and fails with that.</summary>
    public Func<Uri, Exception?>? RefusesToOpen { get; set; }

    public async Task<IDisposable> ConnectAsync(Uri site, CancellationToken cancellationToken)
    {
        if (FailNextConnect)
        {
            FailNextConnect = false;
            throw new HttpRequestException($"Cannot connect to {site}.");
        }

        var connection = new FakeConnection(site);
        lock (_connections)
        {
            _connections.Add(connection);
        }

        await (OpensAfter ?? Task.CompletedTask);
        return RefusesToOpen?.Invoke(site) is { } refusal ? throw refusal : connection;
    }

    public async Task<IReadOnlyList<ResolvedList>> ResolveListsAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken)
    {
        await (ResolvesListsAfter ?? Task.CompletedTask);
        return await Serve(site, () => ResolveLists(site, lists));
    }

    private Task<IReadOnlyList<ResolvedList>> ResolveLists(Uri site, IReadOnlyList<ListIdentity> lists)
    {
        EnsureConnected(site);
        Record(new ResolveListsRequest(site, lists));
        if (FailNextResolve)
        {
            FailNextResolve = false;
            return Task.FromException<IReadOnlyList<ResolvedList>>(new HttpRequestException("SharePoint is unavailable."));
        }

        IReadOnlyList<ResolvedList> resolved = lists
            .Select(list => (List: list, Match: _lists.SingleOrDefault(l => l.Site == site && Matches(l, list))))
            .Where(r => r.Match is not null && r.Match.WebRelativeUrl != HiddenList)
            .Select(r => new ResolvedList(r.Match!.Id, r.List))
            .ToList();
        return Task.FromResult(resolved);
    }

    private static bool Matches(FakeList fake, ListIdentity list) =>
        list.Name == (list.Kind == ListIdentityKind.Url ? fake.WebRelativeUrl : fake.Title);

    /// <summary>When set, the user of this List Context may not see this List, by its URL: SharePoint answers as if there were none.</summary>
    public string? HiddenList { get; set; }

    /// <summary>When set, Lists are resolved only once this has completed.</summary>
    public Task? ResolvesListsAfter { get; set; }

    /// <summary>When set, a schema is loaded only once this has completed, and is not if this fails.</summary>
    public Task? LoadsSchemaAfter { get; set; }

    public async Task<ListSchema?> LoadSchemaAsync(Uri site, ResolvedList list, bool again, ListSchema? kept, CancellationToken cancellationToken)
    {
        await (LoadsSchemaAfter ?? Task.CompletedTask);
        return await Serve(site, () => LoadSchema(site, list, again));
    }

    /// <summary>Its connections know a Site by its address alone.</summary>
    public void Forget(Uri site)
    {
    }

    /// <summary>None: a test sees by <see cref="SchemaRequests"/> when the library asks for one.</summary>
    public ListSchema? FindSchemaAtHand(Uri site, ResolvedList list, ListSchema? kept) => null;

    private Task<ListSchema?> LoadSchema(Uri site, ResolvedList list, bool again)
    {
        EnsureConnected(site);
        Record(new LoadSchemaRequest(site, list, again));
        if (FailNextSchema)
        {
            FailNextSchema = false;
            return Task.FromException<ListSchema?>(new HttpRequestException("SharePoint is unavailable."));
        }

        // Like the PnP.Core gateway, one List Context's gateway keeps a List as it was when it first loaded it.
        lock (_keptSchemas)
        {
            if (again || !_keptSchemas.TryGetValue(list.Id, out var schema))
            {
                if (Find(site, list.Id) is not { } found)
                {
                    return Task.FromResult<ListSchema?>(null);
                }

                schema = new ListSchema([.. found.Columns]) { ItemCount = found.ItemCount, ContentTypes = [.. found.ContentTypes] };
                _keptSchemas.TryAdd(list.Id, schema);
            }

            return Task.FromResult<ListSchema?>(schema);
        }
    }

    /// <summary>SharePoint's id of each Site's time zone; UTC (93) unless set.</summary>
    public Dictionary<string, int> TimeZones { get; } = [];

    /// <summary>The users SharePoint finds, by name whatever its case, with their ids on every Site.</summary>
    public Dictionary<string, int> Users { get; } = new(StringComparer.OrdinalIgnoreCase);

    public IEnumerable<EnsureUsersRequest> EnsureUsersRequests => _requests.OfType<EnsureUsersRequest>();

    public Task<IReadOnlyList<int?>> EnsureUsersAsync(Uri site, IReadOnlyList<string> names, CancellationToken cancellationToken)
    {
        EnsureConnected(site);
        Record(new EnsureUsersRequest(site, names));
        return Task.FromResult<IReadOnlyList<int?>>(names.Select(name => Users.TryGetValue(name, out var id) ? id : (int?)null).ToList());
    }

    public Task<SiteTimeZone> GetTimeZoneAsync(Uri site, CancellationToken cancellationToken)
    {
        EnsureConnected(site);
        return Task.FromResult(new SiteTimeZone(site, TimeZones.GetValueOrDefault(site.ToString(), 93)));
    }

    /// <summary>Called with every CAML query before it is served, e.g. to delete an item between two requests.</summary>
    public Action<CamlQueryRequest>? OnCamlQuery { get; set; }

    /// <summary>When set, a CAML query is answered only once this has completed, and is not if this fails.</summary>
    public Task? AnswersQueriesAfter { get; set; }

    public async Task<CamlQueryPage> ExecuteCamlQueryAsync(CamlQueryRequest request, CancellationToken cancellationToken)
    {
        await (AnswersQueriesAfter ?? Task.CompletedTask);
        return await Serve(request.Site, () => ExecuteCamlQuery(request), request);
    }

    private Task<CamlQueryPage> ExecuteCamlQuery(CamlQueryRequest request)
    {
        EnsureConnected(request.Site);
        Record(request);
        OnCamlQuery?.Invoke(request);
        if (Find(request.Site, request.ListId) is not { } list)
        {
            return Task.FromException<CamlQueryPage>(new SharePointListNotFoundException(request.ListId, request.Site));
        }

        list.RefuseNamesInUse(request.ViewXml);
        if (list.RefusesQuery?.Invoke(request) is { } refusal)
        {
            return Task.FromException<CamlQueryPage>(refusal);
        }

        if (list.FailsOverThreshold?.Invoke(request) == true)
        {
            return Task.FromException<CamlQueryPage>(new SharePointThresholdException(
                new InvalidOperationException("The attempted operation is prohibited because it exceeds the list view threshold.")));
        }

        if (list.ServesLikeSharePoint && list.ExceedsLookupColumnThreshold(request.ViewXml))
        {
            return Task.FromException<CamlQueryPage>(new SharePointLookupColumnThresholdException(
                new InvalidOperationException("The query cannot be completed because the number of lookup columns it contains exceeds the lookup column threshold.")));
        }

        // A list of its own for each answer, as SharePoint's is: another List Context may save while this one reads it.
        var view = System.Xml.Linq.XElement.Parse(request.ViewXml);
        var found = list.Rows.Where(row => list.Finds(row, view)).Select(row => WithVersion(row, view));
        var rows = WithIdsShown(list.ServesLikeSharePoint ? found.Select(r => list.OnlyViewFields(r, request.ViewXml)) : found, view).ToList();

        // The fake's paging info is simply the offset of the next page, which is below 0 as long as it finds nothing.
        var offset = request.PagingInfo is null ? -list.EmptyPagesFirst : int.Parse(request.PagingInfo);
        if (offset < 0)
        {
            return Task.FromResult(new CamlQueryPage([], (offset + 1).ToString()));
        }

        var pageSize = list.PageSize ?? rows.Count;
        var next = offset + pageSize < rows.Count ? (offset + pageSize).ToString() : null;
        return Task.FromResult(new CamlQueryPage(WithVersionsOfJoined(rows.Skip(offset).Take(pageSize), view), next));
    }

    /// <summary>A row with its Item Version, if the view reads that: 1, unless the row has another.</summary>
    private static SharePointRow WithVersion(SharePointRow row, System.Xml.Linq.XElement view) =>
        row.Values.ContainsKey(EntityModel.VersionColumnName) || !view.Elements("ViewFields").Elements("FieldRef").Any(field => (string)field.Attribute("Name")! == EntityModel.VersionColumnName)
            ? row
            : row with { Values = row.Values.Append(new(EntityModel.VersionColumnName, 1)).ToDictionary(value => value.Key, value => value.Value) };

    /// <summary>Rows in which each lookup and person that the view reads by its id has that id in place of what it shows, as SharePoint gives it.</summary>
    private static IEnumerable<SharePointRow> WithIdsShown(IEnumerable<SharePointRow> rows, System.Xml.Linq.XElement view)
    {
        var byId = view.Elements("ViewFields").Elements("FieldRef").Where(f => f.Attribute("LookupId") is not null).Select(f => (string)f.Attribute("Name")!).ToHashSet();
        return byId.Count == 0
            ? rows
            : rows.Select(row => row with { Values = row.Values.ToDictionary(v => v.Key, v => byId.Contains(v.Key) ? WithIdShown(v.Value) : v.Value) });
    }

    private static object? WithIdShown(object? value) =>
        value switch
        {
            IFieldUserValue { LookupId: > 0 and var id } => new StubPersonValue(id, $"{id}"),
            IFieldLookupValue { LookupId: > 0 and var id } => new Projected(id, $"{id}"),
            _ => value,
        };

    /// <summary>
    /// Rows with the Item Version of every item that a join of the view finds, as SharePoint projects it: 1, unless the row has another.
    /// A row says that its lookup points at an item that is gone by holding <c>null</c> for it.
    /// </summary>
    private static List<SharePointRow> WithVersionsOfJoined(IEnumerable<SharePointRow> rows, System.Xml.Linq.XElement view)
    {
        var projected = view.Elements("ProjectedFields").Elements("Field")
            .Select(f => (Name: (string)f.Attribute("Name")!, List: (string)f.Attribute("List")!, ShowField: (string)f.Attribute("ShowField")!))
            .ToList();

        // What holds the id of the item: the lookup in a join from the List itself, and the projected ID in one from a joined List.
        var versions = projected.Where(f => f.ShowField == EntityModel.VersionColumnName).ToDictionary(f => f.Name, version =>
        {
            var lookup = view.Elements("Joins").Elements("Join").Single(j => (string)j.Attribute("ListAlias")! == version.List).Descendants("FieldRef").First();
            return lookup.Attribute("List") is null
                ? (string)lookup.Attribute("Name")!
                : projected.Single(f => f.List == version.List && f.ShowField == EntityModel.KeyColumnName).Name;
        });
        return rows.Select(row => versions.Keys.All(row.Values.ContainsKey) ? row : row with { Values = Completed(row.Values) }).ToList();

        Dictionary<string, object?> Completed(IReadOnlyDictionary<string, object?> held)
        {
            var values = held.ToDictionary(v => v.Key, v => v.Value);
            foreach (var (version, id) in versions)
            {
                if (held.GetValueOrDefault(id) is IFieldLookupValue { LookupId: > 0 and var joined })
                {
                    values.TryAdd(version, new Projected(joined, "1"));
                }
            }

            return values;
        }
    }

    public IEnumerable<WriteBatchRequest> WriteBatches => _requests.OfType<WriteBatchRequest>();

    /// <summary>Called with every write batch before it is served, e.g. to cancel a save between batches.</summary>
    public Action<WriteBatchRequest>? OnWriteBatch { get; set; }

    /// <summary>
    /// When set, what the gateway answers a write batch with, given what SharePoint answered: e.g. fewer responses than
    /// requests, as a faulty gateway might.
    /// </summary>
    public Func<IReadOnlyList<WriteResponse>, IReadOnlyList<WriteResponse>>? AnswerWith { get; set; }

    /// <summary>
    /// Serves a write batch as SharePoint does: each request on its own, an Add creating an item with the next id and
    /// Item Version 1, unless its List refuses it (<see cref="FakeList.RefusesAdd"/>), which leaves the others alone.
    /// </summary>
    public Task<IReadOnlyList<WriteResponse>> SendWriteBatchAsync(Uri site, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken)
    {
        var batch = new WriteBatchRequest(site, requests);
        return Serve(site, () => SendWriteBatch(batch), batch);
    }

    private Task<IReadOnlyList<WriteResponse>> SendWriteBatch(WriteBatchRequest batch)
    {
        EnsureConnected(batch.Site);
        Record(batch);
        OnWriteBatch?.Invoke(batch);
        IReadOnlyList<WriteResponse> responses = batch.Requests.Select(request => Find(batch.Site, request.ListId)?.Write(request) ?? NoList).ToList();
        responses = AnswerWith?.Invoke(responses) ?? responses;
        return Task.FromResult(responses);
    }

    /// <summary>Like the production gateway, the fake serves a Site only over an open connection to it.</summary>
    private void EnsureConnected(Uri site)
    {
        lock (_connections)
        {
            if (!_connections.Any(c => c.Site == site && !c.Disposed))
            {
                throw new InvalidOperationException($"Fake has no open connection to {site}.");
            }
        }
    }

    private void Record(object request)
    {
        lock (_requests)
        {
            _requests.Add(request);
        }
    }

    private Task<T> Serve<T>(Uri site, Func<Task<T>> respond, object? request = null)
    {
        var needsCompany = request is not null && AnswersInCompany?.Invoke(request) == true;
        return Latency is null && !needsCompany ? respond() : ServeLateAsync(site, Latency ?? TimeSpan.Zero, needsCompany, respond);
    }

    /// <summary>Serves a request after <see cref="Latency"/>, and in the company that it needs, counting it as in flight to its Site meanwhile.</summary>
    private async Task<T> ServeLateAsync<T>(Uri site, TimeSpan latency, bool needsCompany, Func<Task<T>> respond)
    {
        lock (_inFlight)
        {
            _inFlight[site] = _inFlight.GetValueOrDefault(site) + 1;
            MostRequestsInFlightToOneSite = Math.Max(MostRequestsInFlightToOneSite, _inFlight[site]);
            MostRequestsInFlight = Math.Max(MostRequestsInFlight, _inFlight.Values.Sum());
        }

        try
        {
            if (needsCompany)
            {
                await CompanyAsync();
            }

            await Task.Delay(latency);
            return await respond();
        }
        finally
        {
            lock (_inFlight)
            {
                _inFlight[site]--;
            }
        }
    }

    private Task CompanyAsync()
    {
        if (Interlocked.Increment(ref _needCompany) == 2)
        {
            _company.SetResult();
        }

        return _company.Task.WaitAsync(TimeSpan.FromSeconds(60));
    }

    /// <summary>The answer to a change of a List that is gone, with the status and the number that SharePoint gives every kind of change then (verified on a tenant).</summary>
    private static WriteResponse NoList => new WriteResponse.Failed(new SharePointError(404, "-2130575322, System.IO.FileNotFoundException", "The list does not exist."));

    private FakeList? Find(Uri site, Guid id) => _lists.SingleOrDefault(l => l.Site == site && l.Id == id);

    public sealed class FakeConnection(Uri site) : IDisposable
    {
        private readonly TaskCompletionSource _disposal = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public Uri Site { get; } = site;

        public int DisposeCount { get; private set; }

        public bool Disposed => DisposeCount > 0;

        /// <summary>Completes once the connection is disposed.</summary>
        public Task Disposal => _disposal.Task;

        public void Dispose()
        {
            DisposeCount++;
            _disposal.TrySetResult();
        }
    }

    public sealed record ResolveListsRequest(Uri Site, IReadOnlyList<ListIdentity> Lists);

    public sealed record LoadSchemaRequest(Uri Site, ResolvedList List, bool Again);

    public sealed record EnsureUsersRequest(Uri Site, IReadOnlyList<string> Names);

    public sealed record WriteBatchRequest(Uri Site, IReadOnlyList<WriteRequest> Requests);

    public sealed class FakeList(Uri site, string webRelativeUrl, string title, Guid id)
    {
        public Uri Site { get; } = site;
        public string WebRelativeUrl { get; } = webRelativeUrl;
        public string Title { get; set; } = title;
        public Guid Id { get; } = id;
        public List<ColumnSchema> Columns { get; } = [];
        public List<SharePointRow> Rows { get; } = [];

        /// <summary>How many items SharePoint says it has, whatever <see cref="Rows"/> it serves.</summary>
        public int ItemCount { get; set; }

        /// <summary>The List's content types, the default one first.</summary>
        public List<ContentTypeSchema> ContentTypes { get; } = [];

        /// <summary>
        /// When it returns an error for an Add's values, SharePoint refuses that Add with it, the way it refuses a value
        /// breaking a rule it owns (a unique column, a column's validation).
        /// </summary>
        public Func<JsonObject, SharePointError?>? RefusesAdd { get; set; }

        /// <summary>When it returns an error for an item's id, SharePoint refuses to change that item with it.</summary>
        public Func<int, SharePointError?>? RefusesChange { get; set; }

        /// <summary>
        /// The terms its managed metadata columns may hold, by id, with each term's own label, which SharePoint stores
        /// whatever label a write sends (verified on a tenant).
        /// </summary>
        public Dictionary<Guid, string> Terms { get; } = [];

        // SharePoint never reuses an item id, even of a deleted item.
        private int _lastId;

        /// <summary>Serves one write request, as SharePoint does inside a batch.</summary>
        internal WriteResponse Write(WriteRequest request) =>
            request switch
            {
                WriteRequest.Add add => Add(add.Body),
                WriteRequest.Update update => Change(update.ItemId, update.Body, update.Version),
                WriteRequest.Overwrite overwrite => Change(overwrite.ItemId, overwrite.Body, readAt: null),
                WriteRequest.Recycle recycle => Recycle(recycle.ItemId),
                WriteRequest.Delete delete => Delete(delete.ItemId, delete.Version),
                _ => throw new NotSupportedException($"The fake does not serve {request.GetType().Name}."),
            };

        private WriteResponse Add(string body)
        {
            var values = JsonNode.Parse(body)!.AsObject();
            if (RefusesAdd?.Invoke(values) is { } error)
            {
                return new WriteResponse.Failed(error);
            }

            Dictionary<string, object?> row;
            try
            {
                row = values.ToDictionary(v => StoredAs(v.Key), v => ValueOf(v.Key, v.Value));
            }
            catch (RefusedValueException refused)
            {
                // An Add with a value SharePoint refuses creates no item (verified on a tenant).
                return new WriteResponse.Failed(refused.Error);
            }

            // SharePoint gives a column an Add does not send its default (verified on a tenant).
            foreach (var column in Columns.Where(c => c.DefaultValue is not null && !row.ContainsKey(c.InternalName)))
            {
                row[column.InternalName] = column.DefaultValue;
            }

            GiveContentType(row);

            var id = Math.Max(_lastId, Rows.Select(r => r.Id).DefaultIfEmpty().Max()) + 1;
            _lastId = id;
            row[EntityModel.VersionColumnName] = 1;
            Rows.Add(new SharePointRow(id, row));
            return new WriteResponse.Succeeded(id, new ItemVersion(1));
        }

        /// <summary>
        /// Writes values over the item's, if the Item Version it was read at is still the item's (a row without
        /// <c>owshiddenversion</c> is at version 1), and raises the version by one, as SharePoint does (verified live). An
        /// overwrite gives no version, and is not told the new one.
        /// </summary>
        private WriteResponse Change(int itemId, string body, ItemVersion? readAt)
        {
            var index = Rows.FindIndex(r => r.Id == itemId);
            if (index < 0)
            {
                return new WriteResponse.Failed(ItemDoesNotExist());
            }

            if (RefusesChange?.Invoke(itemId) is { } error)
            {
                return new WriteResponse.Failed(error);
            }

            var row = Rows[index];
            var version = VersionOf(row);
            if (readAt is { } read && Conflict(read, row) is { } conflict)
            {
                return new WriteResponse.Failed(conflict);
            }

            var values = row.Values.ToDictionary(v => v.Key, v => v.Value);
            try
            {
                foreach (var (column, value) in JsonNode.Parse(body)!.AsObject())
                {
                    values[StoredAs(column)] = ValueOf(column, value);
                }
            }
            catch (RefusedValueException refused)
            {
                return new WriteResponse.Failed(refused.Error);
            }

            GiveContentType(values);
            values[EntityModel.VersionColumnName] = version.Next.Value;
            Rows[index] = row with { Values = values };
            return new WriteResponse.Succeeded(row.Id, readAt is null ? null : version.Next);
        }

        /// <summary>The items recycled from the List: the Site's recycle bin, as far as this List goes.</summary>
        public List<SharePointRow> Recycled { get; } = [];

        /// <summary>
        /// Moves the item to the recycle bin, whatever its Item Version: SharePoint cannot version-check a recycle. A
        /// missing item is refused with <c>400</c>, as SharePoint does (verified live).
        /// </summary>
        private WriteResponse Recycle(int itemId)
        {
            var index = Rows.FindIndex(r => r.Id == itemId);
            if (index < 0)
            {
                return new WriteResponse.Failed(new SharePointError(400, "-2147024809, System.ArgumentException", "Item does not exist. It may have been deleted by another user."));
            }

            Recycled.Add(Rows[index]);
            Forget(index);
            return new WriteResponse.Succeeded(itemId, Version: null);
        }

        /// <summary>Deletes the item for good, if the Item Version it carries is the item's.</summary>
        private WriteResponse Delete(int itemId, ItemVersion readAt)
        {
            var index = Rows.FindIndex(r => r.Id == itemId);
            if (index < 0)
            {
                return new WriteResponse.Failed(ItemDoesNotExist());
            }

            if (Conflict(readAt, Rows[index]) is { } conflict)
            {
                return new WriteResponse.Failed(conflict);
            }

            Forget(index);
            return new WriteResponse.Succeeded(itemId, Version: null);
        }

        private void Forget(int index)
        {
            _lastId = Math.Max(_lastId, Rows[index].Id);
            Rows.RemoveAt(index);
        }

        private static SharePointError ItemDoesNotExist() =>
            new(404, "-2130575338, System.ArgumentException", "Item does not exist. It may have been deleted by another user.");

        /// <summary>SharePoint's <c>412</c> for a request whose Item Version is not the item's.</summary>
        private static SharePointError? Conflict(ItemVersion readAt, SharePointRow row)
        {
            var version = VersionOf(row);
            return readAt == version
                ? null
                : new SharePointError(
                    412,
                    "-1, Microsoft.SharePoint.Client.ClientServiceException",
                    $"The request ETag value '\"{readAt}\"' does not match the object's ETag value '\"{version}\"'.");
        }

        private static ItemVersion VersionOf(SharePointRow row) =>
            new(row.Values.TryGetValue(EntityModel.VersionColumnName, out var version) && version is int known ? known : 1);

        /// <summary>Changes an item as someone else would, between a read and a save: raises its Item Version.</summary>
        public FakeList ChangeElsewhere(int id, params (string Column, object? Value)[] values)
        {
            var index = Rows.FindIndex(r => r.Id == id);
            var changed = Rows[index].Values.ToDictionary(v => v.Key, v => v.Value);
            foreach (var (column, value) in values)
            {
                changed[column] = value;
            }

            changed[EntityModel.VersionColumnName] = VersionOf(Rows[index]).Next.Value;
            Rows[index] = Rows[index] with { Values = changed };
            return this;
        }

        /// <summary>
        /// Gives an item the List's own content type for the one written: the one with that id, or made from it, or else, without
        /// an error, the default (verified on a tenant).
        /// </summary>
        private void GiveContentType(Dictionary<string, object?> values)
        {
            if (ContentTypes.Count > 0)
            {
                var written = values.GetValueOrDefault(EntityModel.ContentTypeColumnName) as string;
                values[EntityModel.ContentTypeColumnName] =
                    (ContentTypes.FirstOrDefault(c => written is not null && c.Id.StartsWith(written, StringComparison.OrdinalIgnoreCase)) ?? ContentTypes[0]).Id;
            }
        }

        /// <summary>
        /// The Person or lookup column a <c>&lt;Column&gt;Id</c> key writes, if any: none if another column has that name, which
        /// is then the one written (verified on a tenant).
        /// </summary>
        private ColumnSchema? IdColumnOf(string key) =>
            FindColumn(key) is null && key.EndsWith("Id", StringComparison.Ordinal) && FindColumn(key[..^2]) is { Type: FieldType.User or FieldType.Lookup } column ? column : null;

        private string StoredAs(string key) => IdColumnOf(key)?.InternalName ?? key;

        /// <summary>
        /// A JSON value as PnP.Core reads it back from a CAML query, per column type, as verified on a tenant:
        /// text as a string, a Number or Currency as a double, an Integer as an int, a DateTime as a UTC DateTime of whole
        /// seconds, a MultiChoice as a list of text (null for none), a lookup as a lookup value (id -1 for none), several as a
        /// collection of them (empty for none), people as person values (id -1 for none, for a multi-person column too).
        /// A value SharePoint refuses is refused with its 400.
        /// </summary>
        private object? ValueOf(string key, JsonNode? value)
        {
            if (IdColumnOf(key) is { } idColumn)
            {
                return IdsOf(idColumn, value);
            }

            var column = FindColumn(key);
            return (column?.Type, value?.GetValueKind()) switch
            {
                (FieldType.MultiChoice, null or JsonValueKind.Null) => throw Refused($"A null value was found for the property named '{key}', which has the expected type 'Collection(Edm.String)[Nullable=False]'."),
                (FieldType.MultiChoice, JsonValueKind.Array) => value!.AsArray().Count == 0 ? null : value.AsArray().Select(c => c!.GetValue<string>()).ToList(),
                (FieldType.MultiChoice, _) => throw Refused("An unexpected 'PrimitiveValue' node was found when reading from the JSON reader. A 'StartArray' node was expected."),
                (FieldType.URL, null or JsonValueKind.Null) => new StubUrlValue(null, null),
                (FieldType.URL, JsonValueKind.Object) => HyperlinkOf(value!.AsObject()),
                (FieldType.Invalid, null or JsonValueKind.Null) when column!.IsTaxonomy => new StubTermValue(Guid.Empty, null),
                (FieldType.Invalid, JsonValueKind.Object) when column!.IsTaxonomy => TermOf(value!.AsObject()),
                (_, null or JsonValueKind.Null) => null,
                (FieldType.Integer, JsonValueKind.Number) => value!.GetValue<double>() % 1 == 0
                    ? (int)value.GetValue<double>()
                    : throw Refused("Cannot convert a primitive value to the expected type 'Edm.Int32'. See the inner exception for more details."),
                (FieldType.Boolean, JsonValueKind.True or JsonValueKind.False) => value!.GetValue<bool>(),
                (FieldType.DateTime, JsonValueKind.String) => WholeSeconds(DateTime.Parse(value!.GetValue<string>(), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal)),
                (_, JsonValueKind.String) => value!.GetValue<string>(),
                (_, JsonValueKind.Number) => value!.GetValue<double>(),
                var (type, kind) => throw new NotSupportedException($"The fake does not store {kind} values in {type} column '{key}'."),
            };
        }

        private static object IdsOf(ColumnSchema column, JsonNode? value)
        {
            var ids = value switch
            {
                null when column.AllowsMultipleValues => throw Refused($"A null value was found for the property named '{column.InternalName}Id', which has the expected type 'Collection(Edm.Int32)[Nullable=False]'."),
                null => [],
                JsonArray array when column.AllowsMultipleValues => array.Select(id => id!.GetValue<int>()).ToArray(),
                JsonValue id when !column.AllowsMultipleValues => [id.GetValue<int>()],
                _ => throw Refused($"SharePoint refuses {value.ToJsonString()} for column '{column.InternalName}'."),
            };
            // A lookup is read with what it shows of its item, which the fake makes up.
            IFieldValue Value(int id) => (column.Type, id) switch
            {
                (FieldType.User, _) => new FieldUserValue(id),
                (_, > 0) => new Projected(id, $"Item {id}"),
                _ => new FieldLookupValue(id),
            };
            return (column.Type, column.AllowsMultipleValues, ids.Length) switch
            {
                (FieldType.Lookup, true, _) => new FieldValueCollection(ids.Select(Value)),
                (_, true, > 0) => new FieldValueCollection(ids.Select(Value)),
                (_, _, 0) => Value(-1),
                _ => Value(ids[0]),
            };
        }


        /// <summary>
        /// A hyperlink as SharePoint stores it: an absolute URL is required (400 otherwise), and a missing or empty
        /// description is stored as the URL (verified on a tenant).
        /// </summary>
        private static FieldUrlValue HyperlinkOf(JsonObject link)
        {
            var url = link["Url"]?.GetValue<string>();
            if (!Uri.TryCreate(url, UriKind.Absolute, out _))
            {
                throw new RefusedValueException(new SharePointError(400, "Microsoft.SharePoint.SPFieldValueException", $"Invalid URL: {url}."));
            }

            var description = link["Description"]?.GetValue<string>();
            return new FieldUrlValue(url!, string.IsNullOrEmpty(description) ? url : description);
        }

        /// <summary>
        /// A term as SharePoint stores it: by its id, with the term's own label whatever label was sent; an id the term store
        /// does not hold is refused with 400 (verified on a tenant).
        /// </summary>
        private FieldTaxonomyValue TermOf(JsonObject term)
        {
            var id = Guid.Parse(term["TermGuid"]!.GetValue<string>());
            return Terms.TryGetValue(id, out var label)
                ? new FieldTaxonomyValue(id, label)
                : throw new RefusedValueException(new SharePointError(400, "Microsoft.SharePoint.SPFieldValueException", "The given guid does not exist in the term store"));
        }
        private static DateTime WholeSeconds(DateTime instant) =>
            new(instant.Ticks - instant.Ticks % TimeSpan.TicksPerSecond, DateTimeKind.Utc);

        private static RefusedValueException Refused(string message) =>
            new(new SharePointError(400, "-1, Microsoft.SharePoint.Client.InvalidClientQueryException", message));

        private sealed class RefusedValueException(SharePointError error) : Exception(error.Message)
        {
            public SharePointError Error { get; } = error;
        }

        private ColumnSchema? FindColumn(string internalName) =>
            Columns.FirstOrDefault(c => c.InternalName.Equals(internalName, StringComparison.OrdinalIgnoreCase));

        /// <summary>When set, rows are served in pages of this size.</summary>
        public int? PageSize { get; set; }

        /// <summary>How many pages without an item come before the first with one, as when SharePoint answers in parts, and finds nothing in the first of them.</summary>
        public int EmptyPagesFirst { get; set; }

        /// <summary>When it gives an error for a request, SharePoint refuses that request with it.</summary>
        public Func<CamlQueryRequest, Exception?>? RefusesQuery { get; set; }

        /// <summary>When it returns true for a request, SharePoint refuses that request for exceeding the list view threshold.</summary>
        public Func<CamlQueryRequest, bool>? FailsOverThreshold { get; set; }

        /// <summary>
        /// When set, the List serves a request as SharePoint does in two more respects: each row holds only
        /// the fields the request's ViewFields name, and a request for which it would look up too many columns
        /// (<see cref="SharePointLookups"/>) is refused.
        /// </summary>
        public bool ServesLikeSharePoint { get; set; }

        /// <summary>SharePoint's lookup column threshold as this List applies it, when it serves like SharePoint.</summary>
        public int LookupColumnThreshold { get; set; } = SharePointLookups.Limit;

        /// <summary>
        /// SharePoint refuses a view with two joins or two projected fields of one name, or a projected field named like a column
        /// of the List. For two names that differ only in case it gives both the same value (verified on a tenant): refused
        /// here too, since no query may do it.
        /// </summary>
        internal void RefuseNamesInUse(string viewXml)
        {
            var view = System.Xml.Linq.XElement.Parse(viewXml);
            var aliases = view.Descendants("Join").Select(j => (string)j.Attribute("ListAlias")!);
            var fields = view.Descendants("ProjectedFields").Elements("Field").Select(f => (string)f.Attribute("Name")!).Concat(Columns.Select(c => c.InternalName));
            foreach (var names in new[] { aliases, fields })
            {
                if (names.GroupBy(n => n, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1) is { } twice)
                {
                    throw new InvalidOperationException($"Value does not fall within the expected range: the view has '{twice.Key}' twice.");
                }
            }
        }

        /// <summary>
        /// Whether the List takes two texts for one. That is what was seen on an English Site, unless a test says that it is of another, or something that
        /// nobody has seen: nobody knows all that SharePoint takes for one text.
        /// </summary>
        public Func<string, string, bool> AreOneText { get; set; } = SharePointText.English.Equals;

        /// <summary>
        /// Whether a view finds an item, as far as its <c>In</c>s say, with which the library asks for items by key, and the <c>Eq</c>s beside them for what a formula gives: SharePoint
        /// finds none that holds none of the values, and none without an id, which the library asks for to find nothing. Any other condition counts as met, so a test gives the
        /// List only the items that meet it.
        /// </summary>
        internal bool Finds(SharePointRow row, XElement view) => view.Elements("Query").Elements("Where").Elements().All(condition => Meets(row, condition));

        private bool Meets(SharePointRow row, XElement condition) =>
            condition.Name.LocalName switch
            {
                "And" => condition.Elements().All(part => Meets(row, part)),
                "Or" => condition.Elements().Any(part => Meets(row, part)),
                "In" => HoldsOneOf(row, condition),
                "Eq" when Columns.Any(column => column.Type is FieldType.Calculated && column.InternalName == NameOf(condition)) => HoldsOneOf(row, condition),
                "IsNull" => NameOf(condition) != EntityModel.KeyColumnName,
                _ => true,
            };

        private static string NameOf(XElement condition) => (string)condition.Element("FieldRef")!.Attribute("Name")!;

        private bool HoldsOneOf(SharePointRow row, XElement condition)
        {
            var name = NameOf(condition);
            var held = name == EntityModel.KeyColumnName ? row.Id : row.Values.GetValueOrDefault(name);
            return condition.Descendants("Value").Any(value => Holds(held, value, byId: condition.Element("FieldRef")!.Attribute("LookupId") is not null));
        }

        /// <summary>Whether what an item holds is what a view asks for: of a lookup or a person its id, or what a join projects.</summary>
        private bool Holds(object? held, XElement asked, bool byId) =>
            held switch
            {
                null or FailedFormula => false, // Whatever it is compared with (verified on a tenant).
                string text => AreOneText(text, asked.Value),
                IFieldLookupValue lookup => byId ? lookup.LookupId == int.Parse(asked.Value, CultureInfo.InvariantCulture) : Holds(lookup.LookupValue, asked, byId),
                IFieldValueCollection several => several.Values.Any(one => Holds(one, asked, byId)),
                int or double when (string)asked.Attribute("Type")! == "Text" => false, // A number that a formula gives is no text (verified on a tenant).
                int or double => Convert.ToDouble(held, CultureInfo.InvariantCulture) == double.Parse(asked.Value, CultureInfo.InvariantCulture),
                _ => throw new NotSupportedException($"The fake does not compare a {held.GetType().Name} with '{asked.Value}'."),
            };

        internal bool ExceedsLookupColumnThreshold(string viewXml) =>
            SharePointLookups.LookedUpFor(System.Xml.Linq.XElement.Parse(viewXml), Columns) > LookupColumnThreshold;

        internal SharePointRow OnlyViewFields(SharePointRow row, string viewXml)
        {
            var names = System.Xml.Linq.XElement.Parse(viewXml).Element("ViewFields")?.Elements("FieldRef").Select(f => (string)f.Attribute("Name")!).ToHashSet() ?? [];
            return row with { Values = row.Values.Where(v => names.Contains(v.Key)).ToDictionary(v => v.Key, v => v.Value) };
        }

        /// <param name="internalName">The column's internal name.</param>
        /// <param name="type">The column's type.</param>
        /// <param name="allowsMultipleValues">Whether the column holds several values, like a multi-value lookup or person column.</param>
        /// <param name="typeAsString">The column's type by name, e.g. <c>TaxonomyFieldType</c>; <c>null</c> if unknown.</param>
        /// <param name="required">Whether the column must hold a value.</param>
        /// <param name="choices">A Choice or MultiChoice column's choices; <c>null</c> if unknown.</param>
        /// <param name="fillInChoice">Whether a Choice or MultiChoice column takes values not among its choices.</param>
        /// <param name="readOnlyField">Whether SharePoint marks the column read-only, like <c>Created</c>.</param>
        /// <param name="hidden">Whether the column is hidden from the List's forms.</param>
        /// <param name="defaultValue">The value SharePoint gives the column when an Add does not send it; <c>null</c> for none.</param>
        /// <param name="dateOnly">Whether a DateTime column holds days.</param>
        /// <param name="dependentLookup">Whether a lookup only shows more of the item that another one leads to.</param>
        /// <param name="indexed">Whether SharePoint has an index of it.</param>
        public FakeList Column(
            string internalName,
            FieldType type,
            bool allowsMultipleValues = false,
            string? typeAsString = null,
            bool required = false,
            string[]? choices = null,
            bool fillInChoice = false,
            bool readOnlyField = false,
            bool hidden = false,
            string? defaultValue = null,
            bool dateOnly = false,
            bool dependentLookup = false,
            bool indexed = false)
        {
            Columns.Add(new ColumnSchema(internalName, type, allowsMultipleValues, typeAsString)
            {
                Required = required,
                Choices = choices,
                FillInChoice = fillInChoice,
                ReadOnlyField = readOnlyField,
                Hidden = hidden,
                DefaultValue = defaultValue,
                IsDateOnly = dateOnly,
                IsDependentLookup = dependentLookup,
                Indexed = indexed,
            });
            return this;
        }

        /// <summary>Gives the List content types, the default one first, and the column that holds an item's, as SharePoint marks it.</summary>
        public FakeList WithContentTypes(params (string Id, string Name)[] contentTypes)
        {
            ContentTypes.AddRange(contentTypes.Select(c => new ContentTypeSchema(c.Id, c.Name)));
            return Column(EntityModel.ContentTypeColumnName, FieldType.ContentTypeId, readOnlyField: true, hidden: true);
        }

        public FakeList Row(int id, params (string Column, object? Value)[] values)
        {
            Rows.Add(new SharePointRow(id, values.ToDictionary(v => v.Column, v => v.Value)));
            return this;
        }

        /// <summary>Adds an item that is a folder, or a document set. The fake does not know what is in it.</summary>
        public FakeList Folder(int id, params (string Column, object? Value)[] values)
        {
            Rows.Add(new SharePointRow(id, values.ToDictionary(v => v.Column, v => v.Value)) { IsFolder = true });
            return this;
        }
    }
}
