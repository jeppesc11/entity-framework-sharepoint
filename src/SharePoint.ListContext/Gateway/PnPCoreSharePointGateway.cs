using System.Collections.Concurrent;
using System.Linq.Expressions;
using System.Runtime.CompilerServices;
using System.Text.Json;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The production gateway: SharePoint through PnP.Core (ADR 0001), reusing its authentication, throttling and retry
/// handling. One instance serves one List Context and holds the <see cref="PnPCoreSite"/>s that List Context has open, one per
/// connected Site. Every item fetch runs through <see cref="IList.LoadItemsByCamlQueryViaCsomAsync"/>. Resolving Lists, writing
/// and looking up users are modules of their own, <see cref="PnPCoreListResolution"/>, <see cref="PnPCoreWriteBatch"/> and
/// <see cref="PnPCoreUsers"/>, given the context of the Site.
/// Whatever has PnP.Core send something does so in an <see cref="OwnRequestScope"/>: without it, a request whose answer stalls would never end, and one that
/// waits since SharePoint throttles would still be sent for a caller who has gone. It also has PnP.Core do the same in every culture.
/// </summary>
/// <remarks>
/// Most unit tests replace this gateway with a fake. Its own have PnP.Core read and write over a stubbed connection. That SharePoint answers as the stub does is
/// verified by the integration suite, against a tenant.
/// </remarks>
/// <param name="contextFactory">Returns PnP.Core's <see cref="IPnPContextFactory"/>; called only when a Site is connected.</param>
/// <param name="metadataScope">The singleton of the service provider: the scope of the metadata cache, of the Site templates and of the idle Sites.</param>
internal sealed class PnPCoreSharePointGateway(Func<IPnPContextFactory> contextFactory, PnPCoreMetadataScope metadataScope) : ISharePointGateway
{
    /// <summary>
    /// The most Sites kept open while no List Context uses them: enough for a busy server to find one each time. One takes some 0.2 MB for each List
    /// loaded (measured on a tenant, with 86 columns).
    /// </summary>
    private const int MostIdle = 64;

    private static readonly ConditionalWeakTable<PnPCoreMetadataScope, IdleConnections<PnPCoreSite>> IdleSites = new();

    /// <summary>What tells whether an item is a folder, by which PnP.Core is asked whether it has that. Kept, since it is asked for every row.</summary>
    private static readonly Expression<Func<IListItem, object>> FileOrFolder = item => item.FileSystemObjectType;

    private readonly ConcurrentDictionary<Uri, SiteConnection> _sites = new();

    public object MetadataScope => metadataScope;

    public TimeSpan LongestWait => metadataScope.LongestWait;

    public async Task<IDisposable> ConnectAsync(Uri site, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        // The query's token is deliberately not passed to PnP.Core: it keeps the token given to CreateAsync for every
        // later request on the context, so one cancelled query would fail every later query on the Site. The scope of each
        // request has it instead. A Site that has been opened with the same provider before is idle or cloned,
        // sending no request.
        var factory = contextFactory();
        var provider = PnPContextTemplates.ProviderOf(factory);
        var idle = IdleSites.GetValue(metadataScope, scope => new(PnPContextTemplates.Lifetime, MostIdle, scope.Clock));
        var forgotten = metadataScope.TimesForgotten(site); // Before it is opened: if it is forgotten meanwhile, this may be what is to be forgotten.
        var opened = await idle.TakeAsync(site, provider, () => OpenAsync(cancellationToken)).ConfigureAwait(false);
        var connection = new SiteConnection(this, idle, OpenAsync, opened, forgotten);
        if (!_sites.TryAdd(site, connection))
        {
            idle.GiveBack(opened);
            throw new InvalidOperationException($"The SharePoint gateway is already connected to Site {site}.");
        }

        return connection;

        async Task<PnPCoreSite> OpenAsync(CancellationToken nobodyWaits)
        {
            try
            {
                return new PnPCoreSite(await PnPContextTemplates.CreateAsync(factory, provider, site, metadataScope, nobodyWaits).ConfigureAwait(false), metadataScope.Clock);
            }
            catch (Exception error) when (error is JsonException or ClientException { Error.Type: ErrorType.PropertyNotLoaded })
            {
                // PnP.Core passes over an answer without anything in it, and then finds that it lacks the Site's address or id.
                throw new InvalidOperationException($"Opening Site {site} failed: SharePoint's answer is missing: {SharePointAnswerMissingException.Cause} Try again.", error);
            }
        }
    }

    /// <summary>
    /// Resolves the Lists in one batch that also loads each with its fields, and keeps them on the connection: a Site
    /// new to the process costs one batched request for all its Lists, or two if the model names them in both ways, not one more per List for its schema and items.
    /// </summary>
    /// <remarks>
    /// A List Context that finds a Site's List ids and schemas already in the process-wide metadata cache never resolves
    /// them. If no idle connection was left for it, it loads each List it queries once, by id, on its own: PnP.Core lists belong to one
    /// <see cref="PnPContext"/>, and the cache holds only ids and schemas.
    /// </remarks>
    public async Task<IReadOnlyList<ResolvedList>> ResolveListsAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken)
    {
        var open = await Connected(site).ReadyAsync(cancellationToken).ConfigureAwait(false);
        var askedAt = metadataScope.Clock.GetUtcNow();
        var resolved = await PnPCoreListResolution.ResolveListsAsync(open.Context, lists, PnPCoreSite.ListProperties, cancellationToken)
            .ConfigureAwait(false);
        foreach (var (_, list) in resolved)
        {
            open.Loaded(list, askedAt);
        }

        return resolved.Select(r => r.Resolved).ToList();
    }

    public async Task<ListSchema?> LoadSchemaAsync(Uri site, ResolvedList list, bool again, ListSchema? kept, CancellationToken cancellationToken)
    {
        var begun = metadataScope.Clock.GetUtcNow();
        var connection = Connected(site);
        if (again || connection.Site.HasOutdated(list.Id))
        {
            cancellationToken.ThrowIfCancellationRequested();
            await connection.LetGoOfAsync(list.Id, cancellationToken).ConfigureAwait(false);
        }

        var open = await connection.ReadyAsync(cancellationToken).ConfigureAwait(false);
        IList? found;
        try
        {
            found = await open.FindListAsync(list.Id, cancellationToken).ConfigureAwait(false);
        }
        catch (SharePointAnswerMissingException missing)
        {
            throw new InvalidOperationException($"Reading List {list.Identity} on Site {site} failed: SharePoint's answer is missing: {SharePointAnswerMissingException.Explanation}", missing);
        }

        if (found is null || open.SchemaOf(list.Id) is not { } schema)
        {
            return null;
        }

        if (again && kept?.HasSameColumnsAs(schema) != true)
        {
            // Only now, and not before it was asked for: a value that the library refuses has the schema read again, and so has a user who may not read it. Then nothing has changed for others.
            connection.ForgetBefore(begun);
        }

        return KnownAs(schema, kept);
    }

    public ListSchema? FindSchemaAtHand(Uri site, ResolvedList list, ListSchema? kept) =>
        Connected(site) is { IsForgotten: false, Site: var open } && !open.HasOutdated(list.Id) && open.SchemaOf(list.Id) is { } schema ? KnownAs(schema, kept) : null;

    /// <summary>A schema that has just been read: known for as long as the kept one, if the List has the same columns still.</summary>
    private static ListSchema KnownAs(ListSchema schema, ListSchema? kept) => kept?.HasSameColumnsAs(schema) == true ? schema with { KnownSince = kept.KnownSince } : schema;

    public void Forget(Uri site)
    {
        // In this order: what is opened from now on is new.
        PnPContextTemplates.Forget(site, metadataScope);
        if (IdleSites.TryGetValue(metadataScope, out var idle))
        {
            idle.Forget(site, metadataScope.Clock.GetUtcNow());
        }

        metadataScope.Forget(site);
    }

    /// <summary>The schema of a list that PnP.Core has loaded. Nobody else may use the list meanwhile.</summary>
    internal static ListSchema SchemaOf(IList list) =>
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
                ResultType = f.FieldTypeKind == FieldType.Calculated ? f.OutputType : null,
                Indexed = f.Indexed,
            })
            .ToList())
        {
            ItemCount = list.ItemCount,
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

    public async Task<IReadOnlyList<int?>> EnsureUsersAsync(Uri site, IReadOnlyList<string> names, CancellationToken cancellationToken)
    {
        var open = await Connected(site).ReadyAsync(cancellationToken).ConfigureAwait(false);
        return await PnPCoreUsers.EnsureAsync(open.Context, names, cancellationToken).ConfigureAwait(false);
    }

    public async Task<SiteTimeZone> GetTimeZoneAsync(Uri site, CancellationToken cancellationToken) =>
        new(site, await Connected(site).FindTimeZoneAsync(cancellationToken).ConfigureAwait(false));

    public async Task<CamlQueryPage> ExecuteCamlQueryAsync(CamlQueryRequest request, CancellationToken cancellationToken)
    {
        var connection = Connected(request.Site);
        if (connection.Site.LoadedAt(request.ListId) < request.ColumnsSince)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await connection.LetGoOfAsync(request.ListId, cancellationToken).ConfigureAwait(false);
        }

        var open = await connection.ReadyAsync(cancellationToken).ConfigureAwait(false);
        var list = await open.FindListAsync(request.ListId, cancellationToken).ConfigureAwait(false)
            ?? throw new SharePointListNotFoundException(request.ListId, request.Site);
        cancellationToken.ThrowIfCancellationRequested();

        // PnP.Core merges every page into the list's Items and never removes values from an item, so each page starts
        // from an empty collection and the collection is emptied again once read: only one page is ever kept alive.
        list.Items.Clear();
        ICamlQueryCsomResult result;

        // Without it PnP.Core loses the terms of a multi-value managed metadata column, and takes some texts for dates.
        var texts = list.Fields.AsRequested().Where(TypedTexts.IsIn).Select(column => column.InternalName).ToHashSet(StringComparer.Ordinal);
        using var own = OwnRequestScope.Begin(OwnRequests.ToQuery(request), cancellationToken);
        using var answer = QueryAnswerScope.Begin(list.Fields.AsRequested().Any(f => f.TypeAsString == ColumnSchema.MultiTaxonomyType), texts);
        try
        {
            var query = new CamlQueryOptions
            {
                ViewXml = request.ViewXml,
                PagingInfo = request.PagingInfo,
                AllowIncrementalResults = request.AllowIncrementalResults ? true : null,
                DatesInUtc = true,
            };
            result = await own.AskAsync(open.Context, () => list.LoadItemsByCamlQueryViaCsomAsync(query), cancellationToken).ConfigureAwait(false);
        }
        catch (PnPException error) when (PnPCoreQueryRefusals.Of(error) is { } refusal)
        {
            list.Items.Clear();
            throw refusal;
        }
        catch (Exception error) when (answer.HasResult is false && error is not PnPException)
        {
            // Such as a proxy's page. PnP.Core throws one of its own for what SharePoint refuses, which has no items either.
            throw new SharePointAnswerMissingException(error);
        }

        // Also if none was seen: the answer has then been read without what this library changes in it, and might be wrong.
        if (answer.HasResult is not true)
        {
            throw new SharePointAnswerMissingException();
        }

        var rows = result.Items.Select(item => new SharePointRow(item.Id, Snapshot(item.Values, texts)) { IsFolder = IsFolder(item) }).ToList();
        list.Items.Clear();
        await open.LetGoOfAnswersAsync().ConfigureAwait(false);
        return new CamlQueryPage(rows, result.PagingInfo);
    }

    public async Task<IReadOnlyList<WriteResponse>> SendWriteBatchAsync(Uri site, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        PnPCoreSite open;
        try
        {
            open = await Connected(site).ReadyAsync(cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (!cancellationToken.Caused(error))
        {
            throw new WriteBatchNotSentException(error);
        }

        return await PnPCoreWriteBatch.SendAsync(() => open.Context, requests, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Whether SharePoint's answer says that an item is a folder. PnP.Core throws on reading what an answer does not have.</summary>
    private static bool IsFolder(IListItem item) => item.IsPropertyAvailable(FileOrFolder) && item.FileSystemObjectType is FileSystemObjectType.Folder;

    /// <summary>
    /// A copy of an item's values, keyed by internal name and, like PnP.Core's, case-insensitive. Sized up front: every
    /// item carries about a dozen columns SharePoint adds to those the view asks for, so a growing copy would be
    /// reallocated several times per item.
    /// </summary>
    /// <param name="values">The item's values.</param>
    /// <param name="texts">The columns that hold one text.</param>
    private static Dictionary<string, object?> Snapshot(Dictionary<string, object> values, HashSet<string> texts)
    {
        var snapshot = new Dictionary<string, object?>(values.Count, StringComparer.OrdinalIgnoreCase);
        foreach (var (key, value) in values)
        {
            snapshot[key] = OfCsom(value) ?? (texts.Contains(key) ? TypedTexts.In(value) : null) ?? value;
        }

        return snapshot;
    }

    /// <summary>
    /// What an object is that CSOM answers with, and PnP.Core leaves as it is since it does not know the type (verified on a tenant): the text of a content type id, or a
    /// <see cref="FailedFormula"/>. <c>null</c> for any other value.
    /// </summary>
    private static object? OfCsom(object? value) =>
        value is System.Dynamic.ExpandoObject and IDictionary<string, object?> csom && csom.TryGetValue("_ObjectType_", out var type)
            ? type?.ToString() switch
            {
                "SP.ContentTypeId" => csom.TryGetValue("StringValue", out var id) ? id?.ToString() : null,
                "SP.FieldCalculatedErrorValue" => new FailedFormula(),
                _ => null,
            }
            : null;

    private int TimesForgotten(Uri site) => metadataScope.TimesForgotten(site);

    private SiteConnection Connected(Uri site) =>
        _sites.TryGetValue(site, out var connection)
            ? connection
            : throw new InvalidOperationException($"The SharePoint gateway is not connected to Site {site}.");

    /// <summary>A Site for as long as the List Context has it open. Then it is idle.</summary>
    private sealed class SiteConnection(
        PnPCoreSharePointGateway gateway, IdleConnections<PnPCoreSite> idle, Func<CancellationToken, Task<PnPCoreSite>> open, Opened<PnPCoreSite> opened, int timesForgotten)
        : IDisposable
    {
        private Opened<PnPCoreSite> _opened = opened;

        /// <summary>How many times the Site had been forgotten when it was opened.</summary>
        private int _timesForgotten = timesForgotten;

        public PnPCoreSite Site => _opened.Connection;

        /// <summary>Whether the Site may have been set up again since it was opened.</summary>
        public bool IsForgotten => gateway.TimesForgotten(_opened.Site) != _timesForgotten;

        /// <summary>The Site, open for the next request.</summary>
        public async Task<PnPCoreSite> ReadyAsync(CancellationToken cancellationToken)
        {
            if (IsForgotten || Site.IsLeftBehind)
            {
                await ReplaceAsync(idle.TakeAsync, cancellationToken).ConfigureAwait(false);
            }

            return Site;
        }

        /// <summary>
        /// SharePoint's id of the Site's time zone. It may be asked for while a request is under way, so if the Site has been forgotten, it is another connection that tells, and not a new one in
        /// place of this.
        /// </summary>
        public async Task<int> FindTimeZoneAsync(CancellationToken cancellationToken)
        {
            if (!IsForgotten)
            {
                return Site.TimeZone;
            }

            var other = await idle.TakeAsync(_opened.Site, _opened.Provider, () => open(cancellationToken)).ConfigureAwait(false);
            idle.GiveBack(other);
            return other.Connection.TimeZone;
        }

        /// <summary>Has no other List Context be handed a connection to the Site that was opened before then, whether it is idle by now or not.</summary>
        public void ForgetBefore(DateTimeOffset then) => idle.Forget(_opened.Site, then);

        /// <summary>
        /// Has this List Context load the List as it is now when it next uses it. If it has loaded it already, it takes a new context, which is a clone of the Site's template.
        /// </summary>
        public async Task LetGoOfAsync(Guid list, CancellationToken cancellationToken)
        {
            if (Site.LoadedAt(list) is not null)
            {
                await ReplaceAsync(idle.OpenAsync, cancellationToken).ConfigureAwait(false);
            }
        }

        /// <summary>Goes on over another connection.</summary>
        /// <param name="take">Whether that may be one that is idle.</param>
        /// <param name="cancellationToken">Cancelled when nobody wants it any more.</param>
        private async Task ReplaceAsync(
            Func<Uri, IAuthenticationProvider?, Func<Task<PnPCoreSite>>, Task<Opened<PnPCoreSite>>> take, CancellationToken cancellationToken)
        {
            var old = _opened;
            var timesForgotten = gateway.TimesForgotten(old.Site);
            _opened = await take(old.Site, old.Provider, () => open(cancellationToken)).ConfigureAwait(false);
            _timesForgotten = timesForgotten;
            LetGoOf(old);
        }

        public void Dispose()
        {
            // Given back twice, it would go to two List Contexts at the same time.
            if (gateway._sites.TryRemove(new KeyValuePair<Uri, SiteConnection>(_opened.Site, this)))
            {
                LetGoOf(_opened);
            }
        }

        private void LetGoOf(Opened<PnPCoreSite> old)
        {
            if (old.Connection.IsLeftBehind)
            {
                old.Connection.Dispose();
                return;
            }

            idle.GiveBack(old);
        }
    }
}
