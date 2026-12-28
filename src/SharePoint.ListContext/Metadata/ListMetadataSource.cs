using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Metadata;

/// <summary>
/// The List schemas and list ids as one List Context reads them: from the process-wide <see cref="ListMetadataCache"/>,
/// through its own gateway, each List on the Site bound to its Site Role (ADR 0004), a schema read again, and an id looked up again, once it is older than
/// <paramref name="lifetime"/>.
/// </summary>
/// <param name="gateway">The List Context's gateway.</param>
/// <param name="model">The List Context's model.</param>
/// <param name="siteFor">The Site the List Context binds a Site Role to.</param>
/// <param name="lifetime">How long a cached schema or id serves this List Context.</param>
/// <param name="clock">Tells how old they are.</param>
internal sealed class ListMetadataSource(
    ISharePointGateway gateway, ListModel model, Func<string, Uri> siteFor, TimeSpan lifetime, TimeProvider clock)
{
    private readonly ListMetadataCache _cache = ListMetadataCache.For(gateway);

    /// <summary>What the application's List Contexts share all they know of its Lists by.</summary>
    public object Scope => gateway.MetadataScope;

    /// <summary>
    /// Returns the id of an Entity's List on its Site, and the List's schema there. The schema may be from before a column that the
    /// Entity maps was added, so one without it is read again before the Site is said to lack it.
    /// </summary>
    /// <exception cref="InvalidOperationException">The Site does not have the List. If it had when its id was looked up, a <see cref="ListGoneException"/> is inside.</exception>
    public async Task<ListMetadata> GetAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        var list = await ResolveAsync(entity, site, cancellationToken).ConfigureAwait(false) ?? throw Missing(entity);
        return await ReadAsync(entity, site, list, cancellationToken).ConfigureAwait(false) ??
               throw new InvalidOperationException(entity.NoList(site), new ListGoneException(entity, list.Id, site));
    }

    /// <summary>As <see cref="GetAsync"/>, but <c>null</c> if the Site does not have the List: whatever this throws comes from the Site or the way there.</summary>
    public async Task<ListMetadata?> FindAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        return await ResolveAsync(entity, site, cancellationToken).ConfigureAwait(false) is { } list
            ? await ReadAsync(entity, site, list, cancellationToken).ConfigureAwait(false)
            : null;
    }

    /// <summary>The List of an Entity with its schema; <c>null</c> if the Site gives none with that id any more.</summary>
    private async Task<ListMetadata?> ReadAsync(EntityModel entity, Uri site, ResolvedList list, CancellationToken cancellationToken)
    {
        var schema = await _cache.GetSchemaAsync(gateway, site, list, lifetime, clock.GetUtcNow(), cancellationToken).ConfigureAwait(false);
        if (schema is null)
        {
            _cache.Doubt(site, list.Id);
        }
        else if (!entity.IsCompleteIn(schema))
        {
            schema = await ReloadSchemaAsync(site, list, cancellationToken).ConfigureAwait(false);
        }

        return schema is null ? null : new ListMetadata(site, list, schema);
    }

    /// <summary>
    /// Returns the schema of an Entity's List as it is on its Site now, read from SharePoint: what the cached one says may have
    /// changed since.
    /// </summary>
    /// <exception cref="InvalidOperationException">The Site does not have the List.</exception>
    public async Task<ListSchema> ReloadSchemaAsync(EntityModel entity, CancellationToken cancellationToken) =>
        await FindSchemaAgainAsync(entity, cancellationToken).ConfigureAwait(false) ?? throw Missing(entity);

    /// <summary>As <see cref="ReloadSchemaAsync(EntityModel, CancellationToken)"/>, but <c>null</c> if the Site does not have the List.</summary>
    public async Task<ListSchema?> FindSchemaAgainAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        return await ResolveAsync(entity, site, cancellationToken).ConfigureAwait(false) is { } list
            ? await ReloadSchemaAsync(site, list, cancellationToken).ConfigureAwait(false)
            : null;
    }

    /// <summary>
    /// Returns the schema of a List as it is on its Site now, which is the kept one from then on; <c>null</c> if the Site gives no List with that id any more. Then the List is looked up
    /// again before it is next used.
    /// </summary>
    public async Task<ListSchema?> ReloadSchemaAsync(Uri site, ResolvedList list, CancellationToken cancellationToken)
    {
        var schema = await _cache.ReloadSchemaAsync(gateway, site, list, lifetime, clock.GetUtcNow(), cancellationToken).UnlessCancelled(cancellationToken).ConfigureAwait(false);
        if (schema is null)
        {
            _cache.Doubt(site, list.Id);
        }

        return schema;
    }

    /// <summary>The id of an Entity's List on its Site; <c>null</c> if the Site does not have the List.</summary>
    public async Task<Guid?> FindIdAsync(EntityModel entity, CancellationToken cancellationToken) =>
        (await ResolveAsync(entity, siteFor(entity.SiteRole), cancellationToken).ConfigureAwait(false))?.Id;

    /// <summary>The id that an Entity's List is known by, without a request; <c>null</c> if it has to be looked up first.</summary>
    public Guid? KnownIdOf(EntityModel entity) => _cache.KnownIdOf(siteFor(entity.SiteRole), entity.List, lifetime, clock.GetUtcNow());

    /// <summary>Has an Entity's List looked up again before it is next used: SharePoint has refused something by its id, and the List may have been made again since.</summary>
    public void Doubt(EntityModel entity, Guid id) => _cache.Doubt(siteFor(entity.SiteRole), id);

    /// <summary>
    /// Looks up the Lists of some Entities, whatever is kept, along with the others of their Site Roles, which were mostly made again with them: that is one request for each Site Role. The
    /// ids found are the kept ones from then on.
    /// </summary>
    /// <returns>The ids of those that are there.</returns>
    public async Task<IReadOnlyDictionary<EntityModel, Guid>> LookAgainAsync(IEnumerable<EntityModel> entities, CancellationToken cancellationToken)
    {
        var ids = new Dictionary<EntityModel, Guid>();
        foreach (var role in entities.GroupBy(entity => entity.SiteRole, StringComparer.Ordinal))
        {
            var found = await LookAgainAsync(siteFor(role.Key), model.ListsIn(role.Key), cancellationToken).ConfigureAwait(false);
            foreach (var entity in role)
            {
                if (found.FirstOrDefault(list => list.Identity == entity.List) is { } list)
                {
                    ids.Add(entity, list.Id);
                }
            }
        }

        return ids;
    }

    /// <summary>Looks up Lists on a Site, whatever is kept. The ids found are the kept ones from then on.</summary>
    public Task<IReadOnlyList<ResolvedList>> LookAgainAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken) =>
        _cache.ResolveAgainAsync(gateway, site, lists, lifetime, clock.GetUtcNow(), cancellationToken).UnlessCancelled(cancellationToken);

    private Task<ResolvedList?> ResolveAsync(EntityModel entity, Uri site, CancellationToken cancellationToken) =>
        _cache.ResolveAsync(gateway, model, entity, site, lifetime, clock.GetUtcNow(), cancellationToken);

    /// <summary>The error for an Entity whose List its Site does not have.</summary>
    public InvalidOperationException Missing(EntityModel entity) =>
        new(entity.NoList(siteFor(entity.SiteRole)));
}

/// <summary>
/// Why a List that was looked up is said not to exist: its Site gave an id for it, and then no List with that id. It may have been deleted in between, and made again.
/// </summary>
internal sealed class ListGoneException(EntityModel entity, Guid id, Uri site) : Exception($"Site {site} gives no List with id {id}.")
{
    /// <summary>The Entity whose List it is.</summary>
    public EntityModel Entity { get; } = entity;

    /// <summary>The id that the List had.</summary>
    public Guid Id { get; } = id;
}
