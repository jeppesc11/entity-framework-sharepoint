using System.Collections.Concurrent;
using System.Linq.Expressions;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The production gateway: SharePoint through PnP.Core (ADR 0001), reusing its authentication, throttling and retry
/// handling. One instance serves one List Context and holds that List Context's <see cref="PnPContext"/>s, one per
/// connected Site. Every item fetch runs through <see cref="IList.LoadItemsByCamlQueryViaCsomAsync"/>. Resolving Lists, writing
/// and looking up users are modules of their own, <see cref="PnPCoreListResolution"/>, <see cref="PnPCoreWriteBatch"/> and
/// <see cref="PnPCoreUsers"/>, given the context of the Site.
/// </summary>
/// <remarks>
/// The unit tests replace this gateway with a fake. Its writes and user lookups are tested with PnP.Core over a stubbed connection;
/// how it reads Lists and items is verified by the integration suite, against a tenant.
/// </remarks>
/// <param name="contextFactory">Returns PnP.Core's <see cref="IPnPContextFactory"/>; called only when a Site is connected.</param>
/// <param name="metadataScope">The singleton of the service provider: the scope of the metadata cache and of the Site templates.</param>
internal sealed class PnPCoreSharePointGateway(Func<IPnPContextFactory> contextFactory, PnPCoreMetadataScope metadataScope) : ISharePointGateway
{
    /// <summary>
    /// What every List is loaded with: its id, its content types, and the field properties PnP.Core needs to read CAML results,
    /// which are also the List's schema. With the fields loaded up front, reading the first page costs no extra Fields request.
    /// </summary>
    private static readonly Expression<Func<IList, object>>[] ListProperties =
    [
        l => l.Id,
        l => l.ContentTypes.QueryProperties(c => c.StringId, c => c.Name),
        l => l.Fields.QueryProperties(
            f => f.InternalName, f => f.FieldTypeKind, f => f.TypeAsString, f => f.Title,
            f => f.Required, f => f.ReadOnlyField, f => f.Hidden, f => f.DefaultValue, f => f.Choices, f => f.FillInChoice,
            f => f.DisplayFormat, f => f.IsDependentLookup),
    ];

    private readonly ConcurrentDictionary<Uri, SiteConnection> _sites = new();

    public object MetadataScope => metadataScope;

    public async Task<IDisposable> ConnectAsync(Uri site, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        // The query's token is deliberately not passed to PnP.Core: it keeps the token given to CreateAsync for every
        // later request on the context, so one cancelled query would fail every later query on the Site. Cancellation is
        // checked between requests instead. Nor does opening stop for it: the List Context shares one connection per
        // Site among its concurrent queries. A Site the process has opened before is cloned, sending no request.
        var context = await PnPContextTemplates.CreateAsync(contextFactory(), site, metadataScope).ConfigureAwait(false);
        var connection = new SiteConnection(this, site, context);
        if (!_sites.TryAdd(site, connection))
        {
            context.Dispose();
            throw new InvalidOperationException($"The SharePoint gateway is already connected to Site {site}.");
        }

        return connection;
    }

    /// <summary>
    /// Resolves the Lists in one batch that also loads each with its fields, and keeps them on the connection: a Site
    /// new to the process costs one batched request for all its Lists, not one more per List for its schema and items.
    /// </summary>
    /// <remarks>
    /// A List Context that finds a Site's List ids and schemas already in the process-wide metadata cache never resolves
    /// them, so it still loads each List it queries once, by id, on its own connection: PnP.Core lists belong to one
    /// <see cref="PnPContext"/>, and the cache holds only ids and schemas.
    /// </remarks>
    public async Task<IReadOnlyList<ResolvedList>> ResolveListsAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken)
    {
        var connection = Connected(site);
        var resolved = await PnPCoreListResolution.ResolveListsAsync(connection.Context, lists, ListProperties, cancellationToken)
            .ConfigureAwait(false);
        foreach (var (_, list) in resolved)
        {
            connection.Loaded(list);
        }

        return resolved.Select(r => r.Resolved).ToList();
    }

    public async Task<ListSchema> LoadSchemaAsync(Uri site, ResolvedList list, bool again, CancellationToken cancellationToken)
    {
        var connection = Connected(site);
        if (!again || !connection.Has(list.Id))
        {
            return SchemaOf(await connection.GetListAsync(list.Id, cancellationToken).ConfigureAwait(false));
        }

        // Through a context of its own, which knows nothing of the List yet: the connection's list keeps the fields it was
        // loaded with, and may be in use by a query still streaming. Opening it is a clone of the Site's template.
        cancellationToken.ThrowIfCancellationRequested();
        using var context = await PnPContextTemplates.CreateAsync(contextFactory(), site, metadataScope).ConfigureAwait(false);
        return SchemaOf(await LoadListAsync(context, site, list.Id).ConfigureAwait(false));
    }

    private static async Task<IList> LoadListAsync(PnPContext context, Uri site, Guid id) =>
        await context.Web.Lists.GetByIdAsync(id, ListProperties).ConfigureAwait(false)
        ?? throw new InvalidOperationException($"List {id} does not exist on Site {site}.");

    private static ListSchema SchemaOf(IList list) =>
        new(list.Fields.AsRequested()
            .Select(f => new ColumnSchema(f.InternalName, f.FieldTypeKind, AllowsMultipleValues(f.TypeAsString), f.TypeAsString)
            {
                Required = f.Required,
                ReadOnlyField = f.ReadOnlyField,
                Hidden = f.Hidden,
                DefaultValue = f.DefaultValue is string value && value.Length > 0 ? value : null,
                Choices = IsChoice(f) ? f.Choices ?? [] : null,
                FillInChoice = IsChoice(f) && f.FillInChoice,
                IsDateOnly = f.FieldTypeKind == FieldType.DateTime && f.DisplayFormat == (int)DateTimeFieldFormatType.DateOnly,
                IsDependentLookup = f.FieldTypeKind == FieldType.Lookup && f.IsDependentLookup, // PnP.Core throws on reading it of another column.
            })
            .ToList())
        {
            ContentTypes = list.ContentTypes.AsRequested().Select(c => new ContentTypeSchema(c.StringId, c.Name)).ToList(),
        };

    /// <summary>
    /// Whether a column is a Choice or MultiChoice column, the only ones SharePoint returns choices and FillInChoice for:
    /// PnP.Core throws on reading either of another column (verified on a tenant).
    /// </summary>
    private static bool IsChoice(IField field) => field.FieldTypeKind is FieldType.Choice or FieldType.MultiChoice;

    /// <summary>
    /// Whether a column holds several values, told by its <c>TypeAsString</c>: <c>FieldTypeKind</c> is the same for a single
    /// and a multi-value lookup or person column, and PnP.Core itself tells them apart this way.
    /// <c>AllowMultipleValues</c> is not loaded: whether REST accepts it in the fields' <c>$select</c> is unverified against a
    /// live tenant.
    /// </summary>
    private static bool AllowsMultipleValues(string? typeAsString) =>
        typeAsString is "LookupMulti" or "UserMulti" or ColumnSchema.MultiTaxonomyType;

    public async Task<IReadOnlyList<int?>> EnsureUsersAsync(Uri site, IReadOnlyList<string> names, CancellationToken cancellationToken) =>
        await PnPCoreUsers.EnsureAsync(Connected(site).Context, names, cancellationToken).ConfigureAwait(false);

    /// <remarks>PnP.Core reads a Web's regional settings when it opens a context, and copies them to its clones.</remarks>
    public Task<SiteTimeZone> GetTimeZoneAsync(Uri site, CancellationToken cancellationToken)
    {
        var zone = Connected(site).Context.Web.RegionalSettings.TimeZone;
        return Task.FromResult(new SiteTimeZone(site, zone.Id, zone.GetTimeZoneInfo));
    }

    public async Task<CamlQueryPage> ExecuteCamlQueryAsync(CamlQueryRequest request, CancellationToken cancellationToken)
    {
        var list = await Connected(request.Site).GetListAsync(request.ListId, cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();

        // PnP.Core merges every page into the list's Items and never removes values from an item, so each page starts
        // from an empty collection and the collection is emptied again once read: only one page is ever kept alive.
        list.Items.Clear();
        ICamlQueryCsomResult result;

        // Without it PnP.Core loses the terms of a multi-value managed metadata column.
        using var terms = list.Fields.AsRequested().Any(f => f.TypeAsString == ColumnSchema.MultiTaxonomyType) ? TermCollectionScope.Begin() : null;
        try
        {
            result = await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
            {
                ViewXml = request.ViewXml,
                PagingInfo = request.PagingInfo,
                AllowIncrementalResults = request.AllowIncrementalResults ? true : null,
                DatesInUtc = true,
            }).ConfigureAwait(false);
        }
        catch (PnPException error) when (PnPCoreQueryRefusals.Of(error) is { } refusal)
        {
            list.Items.Clear();
            throw refusal;
        }

        var rows = result.Items.Select(item => new SharePointRow(item.Id, Snapshot(item.Values))).ToList();
        list.Items.Clear();
        return new CamlQueryPage(rows, result.PagingInfo);
    }

    public async Task<IReadOnlyList<WriteResponse>> SendWriteBatchAsync(Uri site, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return await PnPCoreWriteBatch.SendAsync(() => Connected(site).Context, requests).ConfigureAwait(false);
    }

    /// <summary>
    /// A copy of an item's values, keyed by internal name and, like PnP.Core's, case-insensitive. Sized up front: every
    /// item carries about a dozen columns SharePoint adds to those the view asks for, so a growing copy would be
    /// reallocated several times per item.
    /// </summary>
    private static Dictionary<string, object?> Snapshot(Dictionary<string, object> values)
    {
        var snapshot = new Dictionary<string, object?>(values.Count, StringComparer.OrdinalIgnoreCase);
        foreach (var (key, value) in values)
        {
            snapshot[key] = ContentTypeIdOf(value) ?? value;
        }

        return snapshot;
    }

    /// <summary>
    /// The text of a content type id, or <c>null</c> for any other value: PnP.Core does not know the type, and leaves it as the
    /// object CSOM answers with (verified on a tenant).
    /// </summary>
    private static string? ContentTypeIdOf(object? value) =>
        value is System.Dynamic.ExpandoObject and IDictionary<string, object?> csom &&
        csom.TryGetValue("_ObjectType_", out var type) && type?.ToString() == "SP.ContentTypeId" &&
        csom.TryGetValue("StringValue", out var id)
            ? id?.ToString()
            : null;

    private SiteConnection Connected(Uri site) =>
        _sites.TryGetValue(site, out var connection)
            ? connection
            : throw new InvalidOperationException($"The SharePoint gateway is not connected to Site {site}.");

    /// <summary>One Site's <see cref="PnPContext"/>, and the PnP.Core lists loaded through it.</summary>
    private sealed class SiteConnection(PnPCoreSharePointGateway gateway, Uri site, PnPContext context) : IDisposable
    {
        // A PnP.Core list belongs to the context it was loaded through, so lists are kept per connection, never shared.
        private readonly ConcurrentDictionary<Guid, IList> _lists = new();

        public PnPContext Context { get; } = context;

        /// <summary>
        /// Keeps a list loaded with <see cref="ListProperties"/> through this connection's context, if its fields and content
        /// types came back: a list without them would yield an empty schema, which the metadata cache would keep. One without them is
        /// loaded again by id when first used.
        /// </summary>
        public void Loaded(IList list)
        {
            if (list.IsPropertyAvailable(l => l.Fields) && list.Fields.Requested &&
                list.IsPropertyAvailable(l => l.ContentTypes) && list.ContentTypes.Requested)
            {
                _lists.TryAdd(list.Id, list);
            }
        }

        /// <summary>Whether the connection has loaded the list, and so would return it as it was then.</summary>
        public bool Has(Guid id) => _lists.ContainsKey(id);

        public async Task<IList> GetListAsync(Guid id, CancellationToken cancellationToken)
        {
            if (_lists.TryGetValue(id, out var list))
            {
                return list;
            }

            cancellationToken.ThrowIfCancellationRequested();
            list = await LoadListAsync(Context, site, id).ConfigureAwait(false);
            return _lists.GetOrAdd(id, list);
        }

        public void Dispose()
        {
            gateway._sites.TryRemove(new KeyValuePair<Uri, SiteConnection>(site, this));
            _lists.Clear();
            Context.Dispose();
        }
    }
}
